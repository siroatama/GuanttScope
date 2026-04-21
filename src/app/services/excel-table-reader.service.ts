import { Injectable } from '@angular/core';
import readExcelFile from 'read-excel-file/browser';

import {
  type ImportedExcelRoundTripColumn,
  type ImportedExcelRoundTripContext,
  type ImportedExcelRoundTripField,
  type ImportedTaskSource,
  type ImportedTaskSourceFormatProfile,
} from '../models/task-import.models';

/**
 * 認識対象の CSV ヘッダー種別です。
 */
type SupportedHeaderField =
  | 'id'
  | 'name'
  | 'start'
  | 'end'
  | 'progress'
  | 'dependencies'
  | 'customClass'
  | 'effort'
  | 'note'
  | 'assignee'
  | 'parentId'
  | 'sortOrder'
  | 'isExpanded'
  | 'type'
  | 'section'
  | 'level1'
  | 'level2'
  | 'level3'
  | 'level4'
  | 'level5'
  | 'level6'
  | 'level7'
  | 'level8'
  | 'level9'
  | 'level10';

/**
 * Excel シート内の表範囲です。
 */
interface ExcelTableRange {
  /** ヘッダー行の行番号です。 */
  readonly headerRowIndex: number;

  /** 表の開始列番号です。 */
  readonly startColumnIndex: number;

  /** 表の終了列番号です。 */
  readonly endColumnIndex: number;
}

/**
 * Excel シート内から検出した表候補です。
 */
interface ExcelTableCandidate {
  /** 推定した表範囲です。 */
  readonly range: ExcelTableRange;

  /** 候補スコアです。 */
  readonly score: number;

  /** 必須ヘッダーを含むかどうかです。 */
  readonly hasRequiredHeaders: boolean;
}

/**
 * 正規化済みヘッダー名と取り込み項目の対応表です。
 */
const SUPPORTED_HEADER_FIELD_MAP: Readonly<Record<string, SupportedHeaderField>> = {
  id: 'id',
  name: 'name',
  '名前': 'name',
  'タスク名': 'name',
  'タスク': 'name',
  start: 'start',
  startdate: 'start',
  '開始': 'start',
  '開始日': 'start',
  end: 'end',
  enddate: 'end',
  '終了': 'end',
  '終了日': 'end',
  progress: 'progress',
  '進捗': 'progress',
  '進捗率': 'progress',
  dependencies: 'dependencies',
  dependency: 'dependencies',
  '依存': 'dependencies',
  '依存タスク': 'dependencies',
  '先行': 'dependencies',
  '先行タスク': 'dependencies',
  customclass: 'customClass',
  class: 'customClass',
  '背景色': 'customClass',
  '色': 'customClass',
  effort: 'effort',
  estimate: 'effort',
  hours: 'effort',
  '工数': 'effort',
  note: 'note',
  notes: 'note',
  memo: 'note',
  remark: 'note',
  remarks: 'note',
  '備考': 'note',
  'メモ': 'note',
  'コメント': 'note',
  assignee: 'assignee',
  owner: 'assignee',
  person: 'assignee',
  '担当': 'assignee',
  '担当者': 'assignee',
  parentid: 'parentId',
  parent: 'parentId',
  parenttaskid: 'parentId',
  parenttask: 'parentId',
  '親': 'parentId',
  '親タスク': 'parentId',
  sortorder: 'sortOrder',
  order: 'sortOrder',
  sequence: 'sortOrder',
  '表示順': 'sortOrder',
  '順序': 'sortOrder',
  isexpanded: 'isExpanded',
  expanded: 'isExpanded',
  open: 'isExpanded',
  '展開': 'isExpanded',
  '展開状態': 'isExpanded',
  type: 'type',
  tasktype: 'type',
  kind: 'type',
  category: 'type',
  '種別': 'type',
  '分類': 'type',
  section: 'section',
  'セクション': 'section',
};

/**
 * 標準形式で必須にするヘッダー種別です。
 */
const STANDARD_REQUIRED_HEADER_FIELDS: ReadonlyArray<SupportedHeaderField> = ['id', 'name', 'start', 'end'];

/**
 * Lv 形式で必須にするヘッダー種別です。
 */
const LEVEL_REQUIRED_HEADER_FIELDS: ReadonlyArray<SupportedHeaderField> = ['id', 'start', 'end'];

/**
 * 認識する Lv 列の最大数です。
 */
const MAX_LEVEL_HEADER_COUNT = 10;

/**
 * Excel ブック内の 1 シート分のデータです。
 */
interface ExcelWorkbookSheet {
  /** シート名です。 */
  readonly sheet: string;

  /** シート行一覧です。 */
  readonly data: ReadonlyArray<ReadonlyArray<unknown>>;
}

/**
 * Excel 読み込み時のオプションです。
 */
interface ExcelReadOptions {
  /** 読み込むシート名です。未指定時は先頭シートを使用します。 */
  readonly sheetName?: string;
}

/**
 * Excel ファイルを、既存の CSV 解析で扱える文字列へ変換するサービスです。
 */
@Injectable({ providedIn: 'root' })
export class ExcelTableReaderService {
  /**
   * Excel ファイルを読み込み、CSV 解析向けの文字列へ変換します。
   *
   * @param file 読み込み対象ファイル
   * @param options 読み込みオプション
   * @returns CSV 解析向けソース情報
   */
  public async readFile(file: File, options?: ExcelReadOptions): Promise<ImportedTaskSource> {
    return this.readSource(file, file.name, options);
  }

  /**
   * Excel ファイルからシート名一覧を取得します。
   *
   * @param file 読み込み対象ファイル
   * @returns シート名一覧
   */
  public async listSheetNames(file: File): Promise<readonly string[]> {
    const workbookSheets = await this.readWorkbookSheetsSafely(file);
    return workbookSheets.map((sheet, index) => this.normalizeSheetName(sheet.sheet, index));
  }

  /**
   * Excel ファイルから指定シートの表行一覧を取得します。
   * 表示プリセットなど、CSV 解析以外の用途でも再利用できるようにしています。
   *
   * @param file 読み込み対象ファイル
   * @param options 読み込みオプション
   * @returns 切り出した表行一覧
   */
  public async readSheetTableRows(file: File, options?: ExcelReadOptions): Promise<ReadonlyArray<ReadonlyArray<unknown>>> {
    const workbookSheets = await this.readWorkbookSheetsSafely(file);

    if (workbookSheets.length === 0) {
      throw new Error('Excel ファイルに読み込み可能なシートがありません。');
    }

    const selectedSheetName = options?.sheetName?.trim() ?? '';
    const resolvedSheet = selectedSheetName
      ? workbookSheets.find((sheet, index) => this.normalizeSheetName(sheet.sheet, index) === selectedSheetName) ?? null
      : workbookSheets[0] ?? null;

    if (!resolvedSheet) {
      throw new Error(`指定されたシート「${selectedSheetName}」が見つかりません。`);
    }

    return this.extractTableRows(resolvedSheet.data);
  }

  /**
   * Excel バイナリを読み込み、CSV 解析向けの文字列へ変換します。
   * テストからも利用しやすいように分離しています。
   *
   * @param buffer Excel バイナリ
   * @param sourceName 元ファイル名
   * @param options 読み込みオプション
   * @returns CSV 解析向けソース情報
   */
  public async readArrayBuffer(buffer: ArrayBuffer, sourceName: string, options?: ExcelReadOptions): Promise<ImportedTaskSource> {
    return this.readSource(buffer, sourceName, options);
  }

  /**
   * File または ArrayBuffer を読み込み、CSV 解析向け文字列へ変換します。
   *
   * @param source 読み込み元
   * @param sourceName 元ファイル名
   * @param options 読み込みオプション
   * @returns CSV 解析向けソース情報
   */
  private async readSource(source: File | ArrayBuffer, sourceName: string, options?: ExcelReadOptions): Promise<ImportedTaskSource> {
    const workbookBuffer = source instanceof File ? await source.arrayBuffer() : source.slice(0);
    const workbookSheets = await this.readWorkbookSheetsSafely(workbookBuffer);

    if (workbookSheets.length === 0) {
      throw new Error('Excel ファイルに読み込み可能なシートがありません。');
    }

    const selectedSheetName = options?.sheetName?.trim() ?? '';
    const resolvedSheet = selectedSheetName
      ? workbookSheets.find((sheet, index) => this.normalizeSheetName(sheet.sheet, index) === selectedSheetName) ?? null
      : workbookSheets[0] ?? null;

    if (!resolvedSheet) {
      throw new Error(`指定されたシート「${selectedSheetName}」が見つかりません。`);
    }

    const resolvedSheetIndex = workbookSheets.indexOf(resolvedSheet);
    const resolvedSheetName = this.normalizeSheetName(resolvedSheet.sheet, resolvedSheetIndex);
    const detectedRange = this.detectTableRange(resolvedSheet.data);

    // ヘッダー開始行と開始列を自動検出し、表部分だけを CSV へ変換します。
    const tableRows = detectedRange
      ? this.sliceRowsByRange(resolvedSheet.data, detectedRange)
      : resolvedSheet.data;
    const csvText = this.convertRowsToCsvText(tableRows);
    const excelRoundTripContext = detectedRange
      ? this.buildExcelRoundTripContext(workbookBuffer, sourceName, resolvedSheetName, resolvedSheet.data, detectedRange)
      : undefined;
    const formatProfile = this.buildFormatProfile(tableRows);

    return {
      sourceName: `${sourceName} / ${resolvedSheetName}`,
      csvText,
      sourceType: 'excel',
      formatProfile,
      excelRoundTripContext,
    };
  }

  /**
   * Excel 読み込みライブラリを呼び出して全シート一覧を取得します。
   * 単体テストではこのメソッドをスパイして、外部ライブラリ依存を切り離します。
   *
   * @param source 読み込み元
   * @returns シート一覧
   */
  protected async readWorkbookSheets(source: File | ArrayBuffer): Promise<ReadonlyArray<ExcelWorkbookSheet>> {
    const workbookData = await readExcelFile(source as Blob | ArrayBuffer, { trim: false } as { trim: false });

    if (!Array.isArray(workbookData)) {
      return [];
    }

    if (this.isWorkbookSheetsResult(workbookData)) {
      return workbookData;
    }

    return [{
      sheet: 'Sheet1',
      data: workbookData as ReadonlyArray<ReadonlyArray<unknown>>,
    }];
  }

  /**
   * 全シート読み込みを安全に実行し、例外メッセージを整形します。
   *
   * @param source 読み込み元
   * @returns シート一覧
   */
  private async readWorkbookSheetsSafely(source: File | ArrayBuffer): Promise<ReadonlyArray<ExcelWorkbookSheet>> {
    try {
      return await this.readWorkbookSheets(source);
    } catch (error: unknown) {
      const detailMessage = this.extractErrorMessage(error);
      const message = detailMessage
        ? `Excel ファイルを解析できませんでした。詳細: ${detailMessage}`
        : 'Excel ファイルを解析できませんでした。';

      throw new Error(message);
    }
  }

  /**
   * 全シート読み込み結果かどうかを判定します。
   *
   * @param value 判定対象
   * @returns 判定結果
   */
  private isWorkbookSheetsResult(
    value: ReadonlyArray<unknown>,
  ): value is ReadonlyArray<ExcelWorkbookSheet> {
    const firstItem = value[0];

    if (!firstItem || typeof firstItem !== 'object') {
      return false;
    }

    return 'data' in firstItem && Array.isArray((firstItem as { data?: unknown }).data);
  }

  /**
   * シート名を表示用に正規化します。
   *
   * @param sheetName 元シート名
   * @param index シート番号
   * @returns 正規化済みシート名
   */
  private normalizeSheetName(sheetName: string, index: number): string {
    const normalizedSheetName = sheetName.trim();
    return normalizedSheetName || `Sheet${index + 1}`;
  }

  /**
   * 例外オブジェクトから利用者へ見せられるメッセージを抽出します。
   *
   * @param error 発生した例外
   * @returns 抽出したメッセージ
   */
  private extractErrorMessage(error: unknown): string {
    if (error instanceof Error) {
      return typeof error.message === 'string' ? error.message.trim() : '';
    }

    if (typeof error === 'string') {
      return error.trim();
    }

    if (error && typeof error === 'object' && 'message' in error) {
      const message = (error as { message?: unknown }).message;
      return typeof message === 'string' ? message.trim() : '';
    }

    return '';
  }

  /**
   * シート内から表部分だけを切り出します。
   * ヘッダー候補が見つからない場合は、元の行一覧をそのまま返します。
   *
   * @param rows 元の行一覧
   * @returns 表部分の行一覧
   */
  private extractTableRows(rows: ReadonlyArray<ReadonlyArray<unknown>>): ReadonlyArray<ReadonlyArray<unknown>> {
    const detectedRange = this.detectTableRange(rows);

    if (!detectedRange) {
      return rows;
    }

    return this.sliceRowsByRange(rows, detectedRange);
  }

  /**
   * 検出した表範囲で 2 次元配列を切り出します。
   *
   * @param rows 元の行一覧
   * @param detectedRange 切り出し対象の表範囲
   * @returns 切り出した表行一覧
   */
  private sliceRowsByRange(
    rows: ReadonlyArray<ReadonlyArray<unknown>>,
    detectedRange: ExcelTableRange,
  ): ReadonlyArray<ReadonlyArray<unknown>> {
    return rows
      .slice(detectedRange.headerRowIndex)
      .map((row) => row.slice(detectedRange.startColumnIndex, detectedRange.endColumnIndex + 1));
  }

  /**
   * ラウンドトリップ保存に必要な表メタデータを構築します。
   *
   * @param workbookBuffer 元ブック全体のバイト列
   * @param sourceFileName 読み込み元のファイル名
   * @param taskSheetName 書き戻し対象のシート名
   * @param rows シート行一覧
   * @param detectedRange 検出した表範囲
   * @returns ラウンドトリップ保存情報
   */
  private buildExcelRoundTripContext(
    workbookBuffer: ArrayBuffer,
    sourceFileName: string,
    taskSheetName: string,
    rows: ReadonlyArray<ReadonlyArray<unknown>>,
    detectedRange: ExcelTableRange,
  ): ImportedExcelRoundTripContext {
    const headerRow = rows[detectedRange.headerRowIndex] ?? [];

    return {
      sourceFileName,
      originalWorkbookBuffer: workbookBuffer.slice(0),
      taskSheetName,
      headerRowIndex: detectedRange.headerRowIndex,
      startColumnIndex: detectedRange.startColumnIndex,
      endColumnIndex: detectedRange.endColumnIndex,
      columns: this.buildRoundTripColumns(headerRow, detectedRange),
    };
  }

  /**
   * 見出し行から、書き戻し対象として認識できた列一覧を構築します。
   *
   * @param headerRow 見出し行
   * @param detectedRange 検出済み表範囲
   * @returns 認識できた列一覧
   */
  private buildRoundTripColumns(
    headerRow: ReadonlyArray<unknown>,
    detectedRange: ExcelTableRange,
  ): readonly ImportedExcelRoundTripColumn[] {
    const columns: ImportedExcelRoundTripColumn[] = [];
    const resolvedFieldSet = new Set<ImportedExcelRoundTripField>();

    for (let columnIndex = detectedRange.startColumnIndex; columnIndex <= detectedRange.endColumnIndex; columnIndex += 1) {
      const field = this.resolveHeaderField(headerRow[columnIndex]);

      if (!field || resolvedFieldSet.has(field)) {
        continue;
      }

      columns.push({
        field,
        columnIndex,
        headerText: this.normalizeCellValue(headerRow[columnIndex]),
      });
      resolvedFieldSet.add(field);
    }

    return columns;
  }

  /**
   * シート内からヘッダー行と表の開始列を検出します。
   *
   * 標準形式(id/name/start/end)に加えて、Lv1〜LvN + start/end 形式も検出します。
   *
   * @param rows 元の行一覧
   * @returns 検出結果。見つからない場合は null
   */
  private detectTableRange(rows: ReadonlyArray<ReadonlyArray<unknown>>): ExcelTableRange | null {
    const candidates: ExcelTableCandidate[] = [];

    rows.forEach((row, rowIndex) => {
      const detectedFields = new Set<SupportedHeaderField>();
      const detectedColumnIndexes: number[] = [];
      const levelFields = this.listLevelFieldsFromRow(row);

      row.forEach((cell, columnIndex) => {
        const field = this.resolveHeaderField(cell);

        if (!field) {
          return;
        }

        detectedFields.add(field);
        detectedColumnIndexes.push(columnIndex);
      });

      if (detectedColumnIndexes.length === 0) {
        return;
      }

      const hasLevelHeaders = levelFields.length > 0;
      const requiredFields = hasLevelHeaders ? LEVEL_REQUIRED_HEADER_FIELDS : STANDARD_REQUIRED_HEADER_FIELDS;
      const requiredColumnIndexes = requiredFields
        .map((field) => this.findHeaderColumnIndex(row, field))
        .filter((columnIndex): columnIndex is number => columnIndex !== null);
      const levelColumnIndexes = levelFields
        .map((field) => this.findHeaderColumnIndex(row, field))
        .filter((columnIndex): columnIndex is number => columnIndex !== null);
      const hasRequiredHeaders = hasLevelHeaders
        ? requiredColumnIndexes.length === LEVEL_REQUIRED_HEADER_FIELDS.length && levelColumnIndexes.length > 0
        : requiredColumnIndexes.length === STANDARD_REQUIRED_HEADER_FIELDS.length;

      const preferredStartIndexes = hasRequiredHeaders
        ? [...requiredColumnIndexes, ...levelColumnIndexes]
        : detectedColumnIndexes;

      // 表の開始位置は、認識できた先頭列ではなく、必須列の先頭位置を優先します。
      // これにより、左側に説明用の列や補助列があっても、実際の表開始列を検出しやすくします。
      const startColumnIndex = Math.min(...preferredStartIndexes);
      const lastNonEmptyColumnIndex = this.findLastNonEmptyColumnIndex(row);
      const endColumnIndex = Math.max(
        ...detectedColumnIndexes.filter((columnIndex) => columnIndex >= startColumnIndex),
        lastNonEmptyColumnIndex,
      );
      const score = (hasRequiredHeaders ? 1000 : 0)
        + (hasLevelHeaders ? 200 : 0)
        + (detectedFields.size * 100)
        - startColumnIndex;
      const currentCandidate: ExcelTableCandidate = {
        range: {
          headerRowIndex: rowIndex,
          startColumnIndex,
          endColumnIndex,
        },
        score,
        hasRequiredHeaders,
      };

      candidates.push(currentCandidate);
    });

    if (candidates.length === 0) {
      return null;
    }

    const selectedCandidate: ExcelTableCandidate = candidates.reduce((bestCandidate, currentCandidate) => {
      return currentCandidate.score > bestCandidate.score ? currentCandidate : bestCandidate;
    });

    if (!selectedCandidate.hasRequiredHeaders) {
      return null;
    }

    return selectedCandidate.range;
  }

  /**
   * ヘッダー候補行から Lv 列種別一覧を取得します。
   *
   * @param row ヘッダー候補行
   * @returns 検出した Lv 列種別一覧
   */
  private listLevelFieldsFromRow(row: ReadonlyArray<unknown>): readonly ImportedExcelRoundTripField[] {
    const levelFields: ImportedExcelRoundTripField[] = [];

    row.forEach((cell) => {
      const field = this.resolveHeaderField(cell);

      if (field && /^level(?:10|[1-9])$/.test(field)) {
        levelFields.push(field as ImportedExcelRoundTripField);
      }
    });

    return levelFields;
  }

  /**
   * 指定したヘッダー種別が現れる列番号を取得します。
   *
   * @param row ヘッダー候補行
   * @param targetField 探索対象のヘッダー種別
   * @returns 列番号。見つからない場合は null
   */
  private findHeaderColumnIndex(row: ReadonlyArray<unknown>, targetField: SupportedHeaderField): number | null {
    for (let columnIndex = 0; columnIndex < row.length; columnIndex += 1) {
      if (this.resolveHeaderField(row[columnIndex]) === targetField) {
        return columnIndex;
      }
    }

    return null;
  }

  /**
   * 行内の最終入力列番号を取得します。
   *
   * @param row 行データ
   * @returns 最終入力列番号。空行の場合は 0
   */
  private findLastNonEmptyColumnIndex(row: ReadonlyArray<unknown>): number {
    for (let columnIndex = row.length - 1; columnIndex >= 0; columnIndex -= 1) {
      const cellText = this.normalizeCellValue(row[columnIndex]);

      if (cellText.trim() !== '') {
        return columnIndex;
      }
    }

    return 0;
  }

  /**
   * 表の見出し行から、保存時に使う形式プロファイルを構築します。
   *
   * @param rows 表行一覧
   * @returns 形式プロファイル。見出し行が無い場合は undefined
   */
  private buildFormatProfile(rows: ReadonlyArray<ReadonlyArray<unknown>>): ImportedTaskSourceFormatProfile | undefined {
    const headerRow = rows[0] ?? [];

    if (headerRow.length === 0) {
      return undefined;
    }

    const headers = headerRow.map((cell) => this.normalizeCellValue(cell));
    const levelHeaders = headers.filter((header) => this.resolveLevelHeaderField(header) !== null);

    return levelHeaders.length > 0
      ? {
          style: 'levelHierarchy',
          headers,
          levelHeaders,
        }
      : {
          style: 'standard',
          headers,
        };
  }

  /**
   * セル値からヘッダー種別を解決します。
   *
   * @param value セル値
   * @returns 認識できたヘッダー種別。未対応時は null
   */
  private resolveHeaderField(value: unknown): SupportedHeaderField | null {
    const normalizedHeader = this.normalizeHeaderName(this.normalizeCellValue(value));
    const levelField = this.resolveLevelHeaderField(normalizedHeader);

    if (levelField) {
      return levelField;
    }

    return SUPPORTED_HEADER_FIELD_MAP[normalizedHeader] ?? null;
  }

  /**
   * Lv 列見出しかどうかを判定します。
   *
   * @param value 見出し文字列
   * @returns 認識できた Lv 列種別。未対応時は null
   */
  private resolveLevelHeaderField(value: string): SupportedHeaderField | null {
    const normalizedHeader = this.normalizeHeaderName(value);
    const matched = normalizedHeader.match(/^(?:lv|level|l|階層)(10|[1-9])$/u);

    if (!matched) {
      return null;
    }

    const levelNumber = Number(matched[1]);

    if (!Number.isInteger(levelNumber) || levelNumber < 1 || levelNumber > MAX_LEVEL_HEADER_COUNT) {
      return null;
    }

    return `level${levelNumber}` as SupportedHeaderField;
  }

  /**
   * ヘッダー名比較用に文字列を正規化します。
   *
   * @param value ヘッダー文字列
   * @returns 正規化済みヘッダー文字列
   */
  private normalizeHeaderName(value: string): string {
    return value.trim().toLowerCase().replace(/[\s_-]+/g, '');
  }

  /**
   * 2 次元配列を CSV 文字列へ変換します。
   *
   * @param rows 行一覧
   * @returns CSV 文字列
   */
  private convertRowsToCsvText(rows: ReadonlyArray<ReadonlyArray<unknown>>): string {
    // 既存 CSV パーサへそのまま渡せるよう、RFC 4180 互換の最小限のエスケープを行います。
    return rows
      .map((row) => row.map((cell) => this.escapeCsvCell(this.normalizeCellValue(cell))).join(','))
      .join('\n');
  }

  /**
   * Excel セル値を文字列へ正規化します。
   *
   * @param value 元セル値
   * @returns 正規化済み文字列
   */
  private normalizeCellValue(value: unknown): string {
    // read-excel-file は Date / number / boolean / string を返すため、表示用文字列へ正規化します。
    if (value == null) {
      return '';
    }

    if (value instanceof Date) {
      return this.formatDate(value);
    }

    return String(value)
      .replace(/\r\n/g, '\n')
      .replace(/\r/g, '\n');
  }

  /**
   * CSV セル文字列としてエスケープします。
   *
   * @param value セル文字列
   * @returns エスケープ後文字列
   */
  private escapeCsvCell(value: string): string {
    // ダブルクォート、カンマ、改行を含むセルはダブルクォートで囲みます。
    if (!/[",\n]/.test(value)) {
      return value;
    }

    return `"${value.replace(/"/g, '""')}"`;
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
}
