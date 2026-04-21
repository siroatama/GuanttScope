/**
 * 取り込み対象ファイルの種類です。
 */
export type SupportedTaskImportFileType = 'csv' | 'excel';


/**
 * Excel 取り込み時のシート選択内容です。
 */
export interface ExcelImportSheetSelection {
  /** タスク一覧として読み込むシート名です。 */
  readonly taskSheetName: string;

  /** 表示プリセットとして読み込むシート名です。未指定時は読み込みません。 */
  readonly viewPresetSheetName?: string;
}

/**
 * Excel ファイルから読み込んだ表示プリセットシートです。
 */
export interface ImportedViewPresetSheetSource {
  /** 元ファイル名とシート名です。 */
  readonly sourceName: string;

  /** 表示プリセットシートの行一覧です。 */
  readonly rows: ReadonlyArray<ReadonlyArray<unknown>>;
}


/**
 * Excel ラウンドトリップ保存で扱う列種別です。
 */
export type ImportedExcelRoundTripField =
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
 * Excel ラウンドトリップ保存で更新対象にする列情報です。
 */
export interface ImportedExcelRoundTripColumn {
  /** 列種別です。 */
  readonly field: ImportedExcelRoundTripField;

  /** シート内の 0 始まり列番号です。 */
  readonly columnIndex: number;

  /** 元ブック上の見出し文字列です。 */
  readonly headerText: string;
}

/**
 * Excel を元ブックへ書き戻すために保持する情報です。
 */
export interface ImportedExcelRoundTripContext {
  /** 読み込み元のファイル名です。 */
  readonly sourceFileName: string;

  /** 元ブック全体のバイト列です。 */
  readonly originalWorkbookBuffer: ArrayBuffer;

  /** 書き戻し対象のタスクシート名です。 */
  readonly taskSheetName: string;

  /** 見出し行の 0 始まり行番号です。 */
  readonly headerRowIndex: number;

  /** 表の開始列番号です。 */
  readonly startColumnIndex: number;

  /** 表の終了列番号です。 */
  readonly endColumnIndex: number;

  /** 更新対象として認識できた列一覧です。 */
  readonly columns: readonly ImportedExcelRoundTripColumn[];
}

/**
 * 解析用の CSV テキストへ正規化した読み込み元情報です。
 */
/**
 * 読み込み元の見出し構成を表すプロファイルです。
 */
export interface ImportedTaskSourceFormatProfile {
  /** 取り込み元の保存形式種別です。 */
  readonly style: 'standard' | 'levelHierarchy';

  /** 元データで使用していた見出し一覧です。 */
  readonly headers: readonly string[];

  /** Lv 形式で認識した階層列見出し一覧です。 */
  readonly levelHeaders?: readonly string[];
}

/**
 * 解析用の CSV テキストへ正規化した読み込み元情報です。
 */
export interface ImportedTaskSource {
  /** 元ファイル名です。 */
  readonly sourceName: string;

  /** CSV 解析へ引き渡す文字列です。 */
  readonly csvText: string;

  /** 元ファイルの種類です。 */
  readonly sourceType: SupportedTaskImportFileType;

  /** 読み込み元で使用していた見出し構成です。 */
  readonly formatProfile?: ImportedTaskSourceFormatProfile;

  /** 単一 Excel 読み込み時に利用するラウンドトリップ保存情報です。 */
  readonly excelRoundTripContext?: ImportedExcelRoundTripContext;
}

/**
 * ファイル取り込み成功時の結果です。
 */
export interface TaskFileImportSuccessResult {
  /** 成功フラグです。 */
  readonly success: true;

  /** 読み込み済みソース一覧です。 */
  readonly sources: ImportedTaskSource[];

  /** 補足メッセージ一覧です。 */
  readonly warnings: string[];

  /** Excel から追加で読み込んだ表示プリセットシート一覧です。 */
  readonly viewPresetSheetSources?: ImportedViewPresetSheetSource[];
}

/**
 * ファイル取り込み失敗時の結果です。
 */
export interface TaskFileImportFailureResult {
  /** 成功フラグです。 */
  readonly success: false;

  /** 画面へ表示するエラーメッセージ一覧です。 */
  readonly errorMessages: string[];

  /** 補足メッセージ一覧です。 */
  readonly warnings: string[];

  /** Excel から追加で読み込んだ表示プリセットシート一覧です。 */
  readonly viewPresetSheetSources?: ImportedViewPresetSheetSource[];
}

/**
 * ファイル取り込み処理の結果です。
 */
export type TaskFileImportResult = TaskFileImportSuccessResult | TaskFileImportFailureResult;
