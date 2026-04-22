import { Injectable, inject } from '@angular/core';
import { DesktopIntegrationService } from './desktop-integration.service';

/**
 * Excel 出力で扱うセル値の型です。
 */
export type TaskExcelCellValueType = 'text' | 'number' | 'boolean' | 'date';

/**
 * Excel 出力用の 1 セル情報です。
 */
export interface TaskExcelCellDefinition {
  /** セル値です。 */
  readonly value: string | number | boolean | Date | null;

  /** セルの値型です。 */
  readonly valueType: TaskExcelCellValueType;

  /** 折り返し表示するかどうかです。 */
  readonly wrap?: boolean;
}

/**
 * Excel 出力用の列情報です。
 */
export interface TaskExcelColumnDefinition {
  /** 列見出しです。 */
  readonly header: string;

  /** Excel 上の列幅です。 */
  readonly width: number;

  /** Excel のプルダウン候補一覧です。未指定時はプルダウンを付与しません。 */
  readonly validationOptions?: readonly string[];
}

/**
 * Excel 出力用ワークシート定義です。
 */
export interface TaskExcelWorksheetDefinition {
  /** シート名です。 */
  readonly sheetName: string;

  /** 出力対象の列定義一覧です。 */
  readonly columns: readonly TaskExcelColumnDefinition[];

  /** 見出し行です。 */
  readonly headerCells: readonly TaskExcelCellDefinition[];

  /** データ行一覧です。 */
  readonly dataRows: readonly (readonly TaskExcelCellDefinition[])[];
}

/**
 * Excel 出力用ワークブック定義です。
 */
export interface TaskExcelWorkbookDefinition extends TaskExcelWorksheetDefinition {
  /** 複数シート出力時のシート一覧です。 */
  readonly sheets?: readonly TaskExcelWorksheetDefinition[];
}

/**
 * プルダウン候補シートへ配置する定義です。
 */
interface ValidationListDefinition {
  /** 一意な識別子です。 */
  readonly key: string;

  /** 候補一覧です。 */
  readonly options: readonly string[];

  /** 候補シート上の列番号です。 */
  readonly columnIndex: number;
}

/**
 * タスク一覧を Excel ファイルとしてダウンロードするサービスです。
 */
@Injectable({ providedIn: 'root' })
export class TaskExcelExportService {
  /** Web 版 / Tauri 版の保存差分を吸収するサービスです。 */
  private readonly desktopIntegrationService = inject(DesktopIntegrationService);

  /**
   * タスク一覧ワークブックを Excel ファイルとしてダウンロードします。
   *
   * @param fileName ダウンロード時のファイル名
   * @param workbookDefinition 出力対象ワークブック定義
   */
  public async downloadWorkbook(fileName: string, workbookDefinition: TaskExcelWorkbookDefinition): Promise<void> {
    const workbookBuffer = await this.buildWorkbookBuffer(workbookDefinition);
    await this.downloadBufferAsFile(fileName, workbookBuffer);
  }

  /**
   * ワークブック定義から xlsx バッファを構築します。
   * 単体テストではこのメソッドを直接呼び出して内容を検証します。
   *
   * @param workbookDefinition 出力対象ワークブック定義
   * @returns xlsx バッファ
   */
  public async buildWorkbookBuffer(workbookDefinition: TaskExcelWorkbookDefinition): Promise<ArrayBuffer> {
    const workbook = this.createExcelWorkbook(await import('exceljs'));
    const worksheets = workbookDefinition.sheets && workbookDefinition.sheets.length > 0
      ? workbookDefinition.sheets
      : [workbookDefinition];

    const validationLists = this.collectValidationLists(worksheets);
    const validationSheetName = validationLists.length > 0 ? '_選択肢' : null;

    worksheets.forEach((worksheetDefinition, index) => {
      const worksheet = workbook.addWorksheet(worksheetDefinition.sheetName);
      this.populateWorksheet(
        worksheet,
        worksheetDefinition,
        validationLists,
        validationSheetName,
        index === 0,
      );
    });

    if (validationSheetName) {
      const validationWorksheet = workbook.addWorksheet(validationSheetName);
      this.populateValidationWorksheet(validationWorksheet, validationLists);
      validationWorksheet.state = 'veryHidden';
    }

    workbook.views = [{
      x: 0,
      y: 0,
      width: 16000,
      height: 9000,
      firstSheet: 0,
      activeTab: 0,
      visibility: 'visible',
    }];

    const workbookBinary: unknown = await workbook.xlsx.writeBuffer();
    return this.normalizeWorkbookBuffer(workbookBinary);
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
   * ブラウザ上で xlsx バッファをダウンロードします。
   *
   * @param fileName ダウンロード時のファイル名
   * @param workbookBuffer xlsx バッファ
   */
  protected async downloadBufferAsFile(fileName: string, workbookBuffer: ArrayBuffer): Promise<void> {
    await this.desktopIntegrationService.saveBinaryFile(fileName, workbookBuffer, {
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      filters: [
        {
          name: 'Excel',
          extensions: ['xlsx'],
        },
      ],
    });
  }

  /**
   * ワークブック全体で使用するプルダウン候補一覧を集約します。
   *
   * @param worksheets 出力対象ワークシート一覧
   * @returns 一意化済みの候補一覧
   */
  private collectValidationLists(worksheets: readonly TaskExcelWorksheetDefinition[]): ValidationListDefinition[] {
    const keyToDefinitionMap = new Map<string, ValidationListDefinition>();

    worksheets.forEach((worksheet) => {
      worksheet.columns.forEach((column) => {
        if (!column.validationOptions || column.validationOptions.length === 0) {
          return;
        }

        const key = column.validationOptions.join('\u0001');

        if (keyToDefinitionMap.has(key)) {
          return;
        }

        keyToDefinitionMap.set(key, {
          key,
          options: [...column.validationOptions],
          columnIndex: keyToDefinitionMap.size + 1,
        });
      });
    });

    return [...keyToDefinitionMap.values()];
  }

  /**
   * プルダウン候補用の隠しシートを構築します。
   *
   * @param worksheet 候補シート
   * @param validationLists 候補一覧
   */
  private populateValidationWorksheet(worksheet: import('exceljs').Worksheet, validationLists: readonly ValidationListDefinition[]): void {
    validationLists.forEach((validationList) => {
      const columnLetter = this.toExcelColumnLetter(validationList.columnIndex);
      worksheet.getColumn(validationList.columnIndex).width = 16;

      validationList.options.forEach((option, index) => {
        const cell = worksheet.getCell(`${columnLetter}${index + 1}`);
        cell.value = option;
        cell.numFmt = '@';
      });
    });
  }

  /**
   * 1 シート分の内容を ExcelJS ワークシートへ反映します。
   *
   * @param worksheet 出力先ワークシート
   * @param worksheetDefinition 出力元シート定義
   * @param validationLists 一意化済みプルダウン候補一覧
   * @param validationSheetName プルダウン候補シート名
   */
  private populateWorksheet(
    worksheet: import('exceljs').Worksheet,
    worksheetDefinition: TaskExcelWorksheetDefinition,
    validationLists: readonly ValidationListDefinition[],
    validationSheetName: string | null,
    isInitiallySelected: boolean,
  ): void {
    worksheet.views = [{
      state: 'frozen',
      ySplit: 1,
      activeCell: 'A2',
      topLeftCell: 'A2',
    }];
    worksheet.properties.defaultRowHeight = 20;

    worksheetDefinition.columns.forEach((column, index) => {
      worksheet.getColumn(index + 1).width = column.width;
    });

    const headerRow = worksheet.addRow(worksheetDefinition.headerCells.map((cell) => cell.value ?? ''));
    headerRow.height = 22;

    worksheetDefinition.headerCells.forEach((cellDefinition, index) => {
      const cell = headerRow.getCell(index + 1);
      this.applyCellDefinition(cell, cellDefinition, true);
    });

    worksheetDefinition.dataRows.forEach((rowDefinition) => {
      const row = worksheet.addRow(rowDefinition.map((cell) => cell.value));
      rowDefinition.forEach((cellDefinition, index) => {
        const cell = row.getCell(index + 1);
        this.applyCellDefinition(cell, cellDefinition, false);
      });
    });

    this.applyColumnValidations(worksheet, worksheetDefinition, validationLists, validationSheetName);
  }

  /**
   * Excel セルへ値型・書式・折り返しなどを反映します。
   *
   * @param cell 出力先セル
   * @param cellDefinition 元セル定義
   * @param isHeaderRow 見出し行かどうか
   */
  private applyCellDefinition(
    cell: import('exceljs').Cell,
    cellDefinition: TaskExcelCellDefinition,
    isHeaderRow: boolean,
  ): void {
    cell.value = cellDefinition.value as never;
    cell.alignment = {
      horizontal: this.resolveCellAlignment(cellDefinition.valueType),
      vertical: 'middle',
      wrapText: !!cellDefinition.wrap,
    };

    if (cellDefinition.valueType === 'text') {
      cell.numFmt = '@';
    }

    if (cellDefinition.valueType === 'date') {
      cell.numFmt = 'yyyy-mm-dd';
    }

    if (isHeaderRow) {
      cell.font = { bold: true };
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FFE5E7EB' },
      };
      cell.alignment = {
        horizontal: 'center',
        vertical: 'middle',
        wrapText: !!cellDefinition.wrap,
      };
    }
  }

  /**
   * プルダウン対象列へデータ検証を付与します。
   *
   * @param worksheet 出力先ワークシート
   * @param worksheetDefinition 元シート定義
   * @param validationLists 一意化済みプルダウン候補一覧
   * @param validationSheetName プルダウン候補シート名
   */
  private applyColumnValidations(
    worksheet: import('exceljs').Worksheet,
    worksheetDefinition: TaskExcelWorksheetDefinition,
    validationLists: readonly ValidationListDefinition[],
    validationSheetName: string | null,
  ): void {
    if (!validationSheetName) {
      return;
    }

    const validationLastRow = Math.max(1000, worksheetDefinition.dataRows.length + 200);

    worksheetDefinition.columns.forEach((column, index) => {
      if (!column.validationOptions || column.validationOptions.length === 0) {
        return;
      }

      const validationList = validationLists.find((candidate) => candidate.key === column.validationOptions?.join('\u0001'));

      if (!validationList) {
        return;
      }

      const dataColumnLetter = this.toExcelColumnLetter(index + 1);
      const validationColumnLetter = this.toExcelColumnLetter(validationList.columnIndex);
      const formulaReference = `${this.quoteWorksheetNameForFormula(validationSheetName)}!$${validationColumnLetter}$1:$${validationColumnLetter}$${validationList.options.length}`;

      for (let rowIndex = 2; rowIndex <= validationLastRow; rowIndex += 1) {
        worksheet.getCell(`${dataColumnLetter}${rowIndex}`).dataValidation = {
          type: 'list',
          allowBlank: true,
          showInputMessage: true,
          promptTitle: `${column.header}の候補`,
          prompt: '候補一覧から選択できます。',
          showErrorMessage: true,
          errorTitle: '入力値が不正です',
          error: '候補一覧から値を選択してください。',
          formulae: [formulaReference],
        };
      }
    });
  }

  /**
   * 値型に応じた横位置を返します。
   *
   * @param valueType 値型
   * @returns Excel 上の横位置
   */
  private resolveCellAlignment(valueType: TaskExcelCellValueType): 'left' | 'center' | 'right' {
    switch (valueType) {
      case 'number':
        return 'right';
      case 'boolean':
      case 'date':
        return 'center';
      default:
        return 'left';
    }
  }

  /**
   * Excel の列番号を列記号へ変換します。
   *
   * @param columnIndex 1 始まりの列番号
   * @returns Excel の列記号
   */
  private toExcelColumnLetter(columnIndex: number): string {
    let currentIndex = Math.max(1, Math.floor(columnIndex));
    let result = '';

    while (currentIndex > 0) {
      const remainder = (currentIndex - 1) % 26;
      result = String.fromCharCode(65 + remainder) + result;
      currentIndex = Math.floor((currentIndex - 1) / 26);
    }

    return result;
  }

  /**
   * シート名を Excel 数式参照向けにクォートします。
   *
   * @param worksheetName シート名
   * @returns 数式参照向けシート名
   */
  private quoteWorksheetNameForFormula(worksheetName: string): string {
    return `'${worksheetName.replace(/'/g, "''")}'`;
  }
}
