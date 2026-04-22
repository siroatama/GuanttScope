import { Injectable } from '@angular/core';

import { type ImportedExcelRoundTripContext, type ImportedExcelRoundTripField } from '../models/task-import.models';

/**
 * Excel ラウンドトリップ保存時に 1 行分として書き戻す値一覧です。
 */
export interface ExcelRoundTripTaskRow {
  /** 各列種別ごとの書き戻し値です。 */
  readonly fieldValues: Readonly<Partial<Record<ImportedExcelRoundTripField, string | number | boolean | null>>>;
}

/**
 * ラウンドトリップ時に行同一性を判定するためのキー種別です。
 */
type ExcelRoundTripRowKeyMode = 'id' | 'levels';

/**
 * 元シート上の 1 行について、未読込列も含めて復元するためのスナップショットです。
 */
interface ExcelOriginalRowSnapshot {
  /** 元行の高さです。 */
  readonly height: number | undefined;

  /** 元行の非表示状態です。 */
  readonly hidden: boolean;

  /** 元行のアウトラインレベルです。 */
  readonly outlineLevel: number;

  /** 元行に含まれていたセル一覧です。 */
  readonly cells: readonly ExcelOriginalCellSnapshot[];
}

/**
 * 元シート上の 1 セルについて、値や書式を復元するためのスナップショットです。
 */
interface ExcelOriginalCellSnapshot {
  /** 列番号です。 */
  readonly columnNumber: number;

  /** 元セル値です。 */
  readonly value: import('exceljs').CellValue;

  /** 数値書式です。 */
  readonly numFmt: string | undefined;

  /** スタイルです。 */
  readonly style: unknown;

  /** 配置です。 */
  readonly alignment: unknown;

  /** 罫線です。 */
  readonly border: unknown;

  /** 塗りつぶしです。 */
  readonly fill: unknown;

  /** フォントです。 */
  readonly font: unknown;

  /** 保護設定です。 */
  readonly protection: unknown;

  /** 入力規則です。 */
  readonly dataValidation: unknown;
}

/**
 * 元の Excel ブックをベースに、タスク一覧シートだけを書き戻すサービスです。
 *
 * 単一 Excel 読み込み時だけこのサービスを使用し、
 * それ以外のケースでは従来どおり新規ブックをエクスポートします。
 */
@Injectable({ providedIn: 'root' })
export class TaskExcelRoundTripService {
  /**
   * 元ブックを読み込み、対象シートへ最新タスクを反映した xlsx バッファを返します。
   *
   * @param context 読み込み時に保持したラウンドトリップ情報
   * @param rows 書き戻すタスク行一覧
   * @returns 書き戻し後の xlsx バッファ
   */
  public async buildWorkbookBuffer(
    context: ImportedExcelRoundTripContext,
    rows: readonly ExcelRoundTripTaskRow[],
  ): Promise<ArrayBuffer> {
    const workbook = this.createExcelWorkbook(await import('exceljs'));
    await workbook.xlsx.load(context.originalWorkbookBuffer);

    const worksheet = workbook.getWorksheet(context.taskSheetName);

    if (!worksheet) {
      throw new Error(`書き戻し対象のシート「${context.taskSheetName}」が見つかりません。`);
    }

    const rowKeyMode = this.resolveRowKeyMode(context.columns);

    if (!rowKeyMode) {
      throw new Error('ラウンドトリップ保存に必要な ID 列、または Lv 列を判定できませんでした。');
    }

    const dataStartRowNumber = context.headerRowIndex + 2;
    const preservedColumnCount = Math.max(worksheet.actualColumnCount, context.endColumnIndex + 1);
    const originalRowSnapshotsByRowKey = this.collectOriginalRowSnapshotsByRowKey(
      worksheet,
      dataStartRowNumber,
      context.columns,
      preservedColumnCount,
      rowKeyMode,
    );
    const rowNumberByRowKey = new Map(
      [...originalRowSnapshotsByRowKey.entries()].map(([rowKey, snapshot]) => [rowKey, snapshot.rowNumber]),
    );
    const incomingRowKeys = rows
      .map((row) => this.buildRowKeyFromFieldValues(row.fieldValues, rowKeyMode))
      .filter((rowKey): rowKey is string => rowKey.length > 0);

    // 元シート上に存在するが現在は削除されたタスク行を、下から順に削除します。
    this.removeDeletedTaskRows(worksheet, rowNumberByRowKey, incomingRowKeys);

    // 行削除後は行番号がずれるため、最新状態で再度行キー -> 行番号の対応を組み直します。
    const refreshedRowNumberByRowKey = this.collectExistingRowNumbersByRowKey(
      worksheet,
      dataStartRowNumber,
      context.columns,
      rowKeyMode,
    );
    const templateRowNumber = this.resolveTemplateRowNumber(worksheet, dataStartRowNumber);
    let appendRowNumber = Math.max(...refreshedRowNumberByRowKey.values(), dataStartRowNumber - 1) + 1;

    rows.forEach((row) => {
      const rowKey = this.buildRowKeyFromFieldValues(row.fieldValues, rowKeyMode);
      const originalSnapshot = rowKey ? originalRowSnapshotsByRowKey.get(rowKey) ?? null : null;
      let targetRowNumber = rowKey ? refreshedRowNumberByRowKey.get(rowKey) ?? null : null;

      // 新規タスクは表の末尾へ追記し、既存行の書式を複製してから値を入れます。
      if (targetRowNumber == null) {
        targetRowNumber = appendRowNumber;
        worksheet.spliceRows(targetRowNumber, 0, []);

        if (originalSnapshot) {
          this.restoreOriginalRowSnapshot(worksheet, targetRowNumber, originalSnapshot);
        } else {
          this.copyRowStyle(worksheet, templateRowNumber, targetRowNumber, 1, preservedColumnCount);
        }

        appendRowNumber += 1;
      } else if (originalSnapshot) {
        // 既存タスク行は、未読込列や元のセル書式が消えないよう、まず元行全体を復元してから更新対象列だけ上書きします。
        this.restoreOriginalRowSnapshot(worksheet, targetRowNumber, originalSnapshot);
      }

      this.applyTaskRowToWorksheet(worksheet, targetRowNumber, context.columns, row);
    });

    const workbookBinary: unknown = await workbook.xlsx.writeBuffer();
    return this.normalizeWorkbookBuffer(workbookBinary);
  }

  /**
   * 書き戻し時の行同一性判定に使用するキー種別を返します。
   *
   * @param columns 更新対象列一覧
   * @returns 行キー種別。判定できない場合は null
   */
  private resolveRowKeyMode(columns: ImportedExcelRoundTripContext['columns']): ExcelRoundTripRowKeyMode | null {
    if (columns.some((column) => column.field === 'id')) {
      return 'id';
    }

    if (columns.some((column) => this.isLevelField(column.field))) {
      return 'levels';
    }

    return null;
  }

  /**
   * 既存シート上の行キーと行番号の対応表を構築します。
   *
   * @param worksheet 対象シート
   * @param dataStartRowNumber データ開始行番号
   * @param columns 更新対象列一覧
   * @param rowKeyMode 行キー種別
   * @returns 行キーと行番号の対応表
   */
  private collectExistingRowNumbersByRowKey(
    worksheet: import('exceljs').Worksheet,
    dataStartRowNumber: number,
    columns: ImportedExcelRoundTripContext['columns'],
    rowKeyMode: ExcelRoundTripRowKeyMode,
  ): Map<string, number> {
    const rowNumberByRowKey = new Map<string, number>();
    let hasDetectedTaskRows = false;

    for (let rowNumber = dataStartRowNumber; rowNumber <= worksheet.actualRowCount; rowNumber += 1) {
      const row = worksheet.getRow(rowNumber);
      const hasAnyMappedValue = columns.some((column) => this.normalizeCellText(row.getCell(column.columnIndex + 1).value) !== '');

      if (!hasAnyMappedValue) {
        if (hasDetectedTaskRows) {
          break;
        }

        continue;
      }

      hasDetectedTaskRows = true;
      const rowKey = this.buildRowKeyFromWorksheetRow(row, columns, rowKeyMode);

      if (!rowKey || rowNumberByRowKey.has(rowKey)) {
        continue;
      }

      rowNumberByRowKey.set(rowKey, rowNumber);
    }

    return rowNumberByRowKey;
  }

  /**
   * 元シート上の各タスク行について、未読込列も含めた行スナップショットを収集します。
   *
   * @param worksheet 対象シート
   * @param dataStartRowNumber データ開始行番号
   * @param columns 更新対象列一覧
   * @param preservedColumnCount 復元対象に含める列数
   * @param rowKeyMode 行キー種別
   * @returns 行キーと行スナップショットの対応表
   */
  private collectOriginalRowSnapshotsByRowKey(
    worksheet: import('exceljs').Worksheet,
    dataStartRowNumber: number,
    columns: ImportedExcelRoundTripContext['columns'],
    preservedColumnCount: number,
    rowKeyMode: ExcelRoundTripRowKeyMode,
  ): Map<string, ExcelOriginalRowSnapshot & { readonly rowNumber: number }> {
    const rowSnapshotByRowKey = new Map<string, ExcelOriginalRowSnapshot & { readonly rowNumber: number }>();
    let hasDetectedTaskRows = false;

    for (let rowNumber = dataStartRowNumber; rowNumber <= worksheet.actualRowCount; rowNumber += 1) {
      const row = worksheet.getRow(rowNumber);
      const hasAnyMappedValue = columns.some((column) => this.normalizeCellText(row.getCell(column.columnIndex + 1).value) !== '');

      if (!hasAnyMappedValue) {
        if (hasDetectedTaskRows) {
          break;
        }

        continue;
      }

      hasDetectedTaskRows = true;
      const rowKey = this.buildRowKeyFromWorksheetRow(row, columns, rowKeyMode);

      if (!rowKey || rowSnapshotByRowKey.has(rowKey)) {
        continue;
      }

      rowSnapshotByRowKey.set(rowKey, {
        rowNumber,
        height: row.height,
        hidden: row.hidden,
        outlineLevel: row.outlineLevel ?? 0,
        cells: this.captureOriginalRowCells(row, preservedColumnCount),
      });
    }

    return rowSnapshotByRowKey;
  }

  /**
   * ワークシート行からラウンドトリップ用の行キーを構築します。
   *
   * @param row 対象行
   * @param columns 更新対象列一覧
   * @param rowKeyMode 行キー種別
   * @returns 行キー
   */
  private buildRowKeyFromWorksheetRow(
    row: import('exceljs').Row,
    columns: ImportedExcelRoundTripContext['columns'],
    rowKeyMode: ExcelRoundTripRowKeyMode,
  ): string {
    if (rowKeyMode === 'id') {
      const idColumn = columns.find((column) => column.field === 'id');
      return idColumn ? this.normalizeCellText(row.getCell(idColumn.columnIndex + 1).value) : '';
    }

    const levelValues = columns
      .filter((column) => this.isLevelField(column.field))
      .sort((left, right) => this.toLevelFieldNumber(left.field) - this.toLevelFieldNumber(right.field))
      .map((column) => this.normalizeCellText(row.getCell(column.columnIndex + 1).value))
      .filter((value) => value.length > 0);

    return levelValues.join(' / ');
  }

  /**
   * 書き戻し対象行の値一覧からラウンドトリップ用の行キーを構築します。
   *
   * @param fieldValues 書き戻し値一覧
   * @param rowKeyMode 行キー種別
   * @returns 行キー
   */
  private buildRowKeyFromFieldValues(
    fieldValues: Readonly<Partial<Record<ImportedExcelRoundTripField, string | number | boolean | null>>>,
    rowKeyMode: ExcelRoundTripRowKeyMode,
  ): string {
    if (rowKeyMode === 'id') {
      return this.toTaskId(fieldValues.id);
    }

    const levelValues = Array.from({ length: 10 }, (_, index) => this.toTaskId(fieldValues[`level${index + 1}` as ImportedExcelRoundTripField]))
      .filter((value) => value.length > 0);

    return levelValues.join(' / ');
  }

  /**
   * 元行のセル内容を復元用スナップショットとして取得します。
   *
   * @param row 元行
   * @param preservedColumnCount 復元対象に含める列数
   * @returns セルスナップショット一覧
   */
  private captureOriginalRowCells(
    row: import('exceljs').Row,
    preservedColumnCount: number,
  ): readonly ExcelOriginalCellSnapshot[] {
    const cellSnapshots: ExcelOriginalCellSnapshot[] = [];

    for (let columnNumber = 1; columnNumber <= preservedColumnCount; columnNumber += 1) {
      const cell = row.getCell(columnNumber);
      cellSnapshots.push({
        columnNumber,
        value: this.cloneStructuredValue(cell.value),
        numFmt: cell.numFmt,
        style: this.cloneStructuredValue(cell.style),
        alignment: this.cloneStructuredValue(cell.alignment),
        border: this.cloneStructuredValue(cell.border),
        fill: this.cloneStructuredValue(cell.fill),
        font: this.cloneStructuredValue(cell.font),
        protection: this.cloneStructuredValue(cell.protection),
        dataValidation: this.cloneStructuredValue(cell.dataValidation),
      });
    }

    return cellSnapshots;
  }

  /**
   * 取得済みの元行スナップショットを現在の行へ復元します。
   *
   * @param worksheet 対象シート
   * @param targetRowNumber 復元先行番号
   * @param snapshot 元行スナップショット
   */
  private restoreOriginalRowSnapshot(
    worksheet: import('exceljs').Worksheet,
    targetRowNumber: number,
    snapshot: ExcelOriginalRowSnapshot,
  ): void {
    const targetRow = worksheet.getRow(targetRowNumber);
    (targetRow as { height: number | undefined }).height = snapshot.height;
    targetRow.hidden = snapshot.hidden;
    targetRow.outlineLevel = snapshot.outlineLevel;

    snapshot.cells.forEach((snapshotCell) => {
      const targetCell = targetRow.getCell(snapshotCell.columnNumber);
      targetCell.value = this.cloneStructuredValue(snapshotCell.value);
      targetCell.style = this.cloneStructuredValue(snapshotCell.style) as typeof targetCell.style;
      (targetCell as { numFmt: string | undefined }).numFmt = snapshotCell.numFmt;
      targetCell.alignment = this.cloneStructuredValue(snapshotCell.alignment) as typeof targetCell.alignment;
      targetCell.border = this.cloneStructuredValue(snapshotCell.border) as typeof targetCell.border;
      targetCell.fill = this.cloneStructuredValue(snapshotCell.fill) as typeof targetCell.fill;
      targetCell.font = this.cloneStructuredValue(snapshotCell.font) as typeof targetCell.font;
      targetCell.protection = this.cloneStructuredValue(snapshotCell.protection) as typeof targetCell.protection;
      targetCell.dataValidation = this.cloneStructuredValue(snapshotCell.dataValidation) as typeof targetCell.dataValidation;
    });
  }

  /**
   * 現在のタスク一覧に存在しない行を削除します。
   *
   * @param worksheet 対象シート
   * @param rowNumberByRowKey 既存行対応表
   * @param incomingRowKeys 保存対象行キー一覧
   */
  private removeDeletedTaskRows(
    worksheet: import('exceljs').Worksheet,
    rowNumberByRowKey: ReadonlyMap<string, number>,
    incomingRowKeys: readonly string[],
  ): void {
    const incomingRowKeySet = new Set(incomingRowKeys);
    const deletedRowNumbers = [...rowNumberByRowKey.entries()]
      .filter(([rowKey]) => !incomingRowKeySet.has(rowKey))
      .map(([, rowNumber]) => rowNumber)
      .sort((left, right) => right - left);

    deletedRowNumbers.forEach((rowNumber) => {
      worksheet.spliceRows(rowNumber, 1);
    });
  }

  /**
   * 書式複製元として使用する行番号を解決します。
   *
   * @param worksheet 対象シート
   * @param dataStartRowNumber データ開始行番号
   * @returns 複製元行番号
   */
  private resolveTemplateRowNumber(
    worksheet: import('exceljs').Worksheet,
    dataStartRowNumber: number,
  ): number {
    if (worksheet.actualRowCount >= dataStartRowNumber) {
      return dataStartRowNumber;
    }

    return Math.max(1, dataStartRowNumber - 1);
  }

  /**
   * テンプレート行の見た目を新規行へ複製します。
   *
   * @param worksheet 対象シート
   * @param sourceRowNumber 複製元行番号
   * @param targetRowNumber 複製先行番号
   * @param startColumnNumber 開始列番号
   * @param endColumnNumber 終了列番号
   */
  private copyRowStyle(
    worksheet: import('exceljs').Worksheet,
    sourceRowNumber: number,
    targetRowNumber: number,
    startColumnNumber: number,
    endColumnNumber: number,
  ): void {
    const sourceRow = worksheet.getRow(sourceRowNumber);
    const targetRow = worksheet.getRow(targetRowNumber);

    targetRow.height = sourceRow.height;
    targetRow.hidden = sourceRow.hidden;
    targetRow.outlineLevel = sourceRow.outlineLevel;

    for (let columnNumber = startColumnNumber; columnNumber <= endColumnNumber; columnNumber += 1) {
      const sourceCell = sourceRow.getCell(columnNumber);
      const targetCell = targetRow.getCell(columnNumber);
      targetCell.style = this.cloneStructuredValue(sourceCell.style);
      targetCell.numFmt = sourceCell.numFmt;
      targetCell.alignment = this.cloneStructuredValue(sourceCell.alignment);
      targetCell.border = this.cloneStructuredValue(sourceCell.border);
      targetCell.fill = this.cloneStructuredValue(sourceCell.fill);
      targetCell.font = this.cloneStructuredValue(sourceCell.font);
      targetCell.protection = this.cloneStructuredValue(sourceCell.protection);
      targetCell.dataValidation = this.cloneStructuredValue(sourceCell.dataValidation);
    }
  }

  /**
   * 1 行分のタスク値をワークシートへ反映します。
   *
   * @param worksheet 対象シート
   * @param rowNumber 反映先行番号
   * @param columns 更新対象列一覧
   * @param row 書き戻す値一覧
   */
  private applyTaskRowToWorksheet(
    worksheet: import('exceljs').Worksheet,
    rowNumber: number,
    columns: ImportedExcelRoundTripContext['columns'],
    row: ExcelRoundTripTaskRow,
  ): void {
    columns.forEach((column) => {
      const cell = worksheet.getRow(rowNumber).getCell(column.columnIndex + 1);
      const fieldValue = row.fieldValues[column.field];
      this.setCellValue(cell, column.field, fieldValue ?? null);
    });
  }

  /**
   * セル種別を考慮しながら値を設定します。
   *
   * @param cell 書き込み先セル
   * @param field 列種別
   * @param value 設定する値
   */
  private setCellValue(
    cell: import('exceljs').Cell,
    field: ImportedExcelRoundTripField,
    value: string | number | boolean | null,
  ): void {
    if (value == null || value === '') {
      cell.value = null;
      return;
    }

    if (field === 'start' || field === 'end') {
      const dateValue = this.toExcelDateValue(cell, value);
      cell.value = dateValue;
      return;
    }

    if (field === 'progress' || field === 'effort' || field === 'sortOrder') {
      cell.value = typeof value === 'number' ? value : Number(value);
      return;
    }

    if (field === 'isExpanded') {
      cell.value = typeof value === 'boolean' ? value : `${value}`.trim().toLowerCase() !== 'false';
      return;
    }

    cell.value = value;
  }

  /**
   * 日付列へ設定する値を、元セルの書式に応じて Date または文字列へ変換します。
   *
   * @param cell 対象セル
   * @param value 元値
   * @returns Excel へ設定する値
   */
  private toExcelDateValue(cell: import('exceljs').Cell, value: string | number | boolean): Date | string {
    const normalizedValue = `${value}`.trim();

    if (!/^\d{4}-\d{2}-\d{2}$/.test(normalizedValue)) {
      return normalizedValue;
    }

    const numberFormat = `${cell.numFmt ?? ''}`.trim();
    const currentValue = cell.value;
    const shouldKeepAsText = numberFormat === '@' || typeof currentValue === 'string';

    if (shouldKeepAsText) {
      return normalizedValue;
    }

    return new Date(`${normalizedValue}T00:00:00`);
  }

  /**
   * 実行環境差異を吸収しながら ExcelJS の Workbook インスタンスを生成します。
   *
   * 本番ビルド後の Tauri 実行時は dynamic import の解決結果が default 配下へ入る場合があるため、
   * default / namespace の両方を許容します。
   *
   * @param exceljsModule dynamic import で読み込んだ ExcelJS モジュール
   * @returns Workbook インスタンス
   */
  private createExcelWorkbook(exceljsModule: typeof import('exceljs') | { readonly default?: typeof import('exceljs') }): import('exceljs').Workbook {
    const normalizedExceljs = ('default' in exceljsModule && exceljsModule.default
      ? exceljsModule.default
      : exceljsModule) as typeof import('exceljs');
    const WorkbookConstructor = normalizedExceljs.Workbook as unknown as new () => import('exceljs').Workbook;
    return new WorkbookConstructor();
  }

  /**
   * ExcelJS が返したバッファを ArrayBuffer へ正規化します。
   *
   * @param workbookBinary ExcelJS が返したバッファ
   * @returns 正規化済み ArrayBuffer
   */
  private normalizeWorkbookBuffer(workbookBinary: unknown): ArrayBuffer {
    if (workbookBinary instanceof ArrayBuffer) {
      return workbookBinary;
    }

    if (ArrayBuffer.isView(workbookBinary)) {
      const workbookBytes = new Uint8Array(
        workbookBinary.buffer,
        workbookBinary.byteOffset,
        workbookBinary.byteLength,
      );
      return workbookBytes.slice().buffer;
    }

    throw new Error('Excel ファイルのバッファ生成に失敗しました。');
  }

  /**
   * タスク ID として扱える文字列へ正規化します。
   *
   * @param value 元値
   * @returns 正規化済みタスク ID
   */
  private toTaskId(value: string | number | boolean | null | undefined): string {
    return value == null ? '' : `${value}`.trim();
  }

  /**
   * Excel セル値を比較用文字列へ正規化します。
   *
   * @param value 元セル値
   * @returns 正規化済み文字列
   */
  private normalizeCellText(value: import('exceljs').CellValue): string {
    if (value == null) {
      return '';
    }

    if (value instanceof Date) {
      return this.formatDate(value);
    }

    if (typeof value === 'object') {
      if ('text' in value && typeof value.text === 'string') {
        return value.text.trim();
      }

      if ('richText' in value && Array.isArray(value.richText)) {
        return value.richText
          .map((item: { text?: string } | undefined) => typeof item?.text === 'string' ? item.text : '')
          .join('')
          .trim();
      }

      if ('formula' in value && typeof value.formula === 'string') {
        if ('result' in value && value.result != null) {
          return `${value.result}`.trim();
        }

        return value.formula.trim();
      }

      if ('hyperlink' in value && typeof value.hyperlink === 'string') {
        return ('text' in value && typeof value.text === 'string' ? value.text : value.hyperlink).trim();
      }
    }

    return `${value}`.trim();
  }

  /**
   * Date を YYYY-MM-DD 形式へ変換します。
   *
   * @param value 日付
   * @returns YYYY-MM-DD 形式文字列
   */
  private formatDate(value: Date): string {
    const year = value.getFullYear();
    const month = `${value.getMonth() + 1}`.padStart(2, '0');
    const day = `${value.getDate()}`.padStart(2, '0');
    return `${year}-${month}-${day}`;
  }

  /**
   * 構造化データをディープコピーします。
   *
   * @param value コピー元
   * @returns コピー後の値
   */
  private cloneStructuredValue<T>(value: T): T {
    if (value == null) {
      return value;
    }

    return JSON.parse(JSON.stringify(value)) as T;
  }

  /**
   * 列種別が Lv 列かどうかを判定します。
   *
   * @param field 列種別
   * @returns Lv 列の場合は true
   */
  private isLevelField(field: ImportedExcelRoundTripField): boolean {
    return /^level(?:10|[1-9])$/.test(field);
  }

  /**
   * Lv 列種別からレベル番号を返します。
   *
   * @param field 列種別
   * @returns レベル番号
   */
  private toLevelFieldNumber(field: ImportedExcelRoundTripField): number {
    if (!this.isLevelField(field)) {
      return 0;
    }

    return Number(field.replace('level', ''));
  }
}
