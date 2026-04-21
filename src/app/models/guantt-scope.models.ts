/**
 * ガントチャートの表示粒度を表す型です。
 */
export type GanttViewMode = 'Day' | 'Week' | 'TwoWeek' | 'Month' | 'Quarter' | 'Year';

/**
 * タスク種別を表す型です。
 */
export type GuanttScopeTaskType = 'task' | 'milestone';

/**
 * CSV から読み込んだ 1 タスク分の情報を表すインタフェースです。
 */
export interface GuanttScopeTask {
  /** タスクの一意キーです。 */
  readonly id: string;

  /** ガントチャート上に表示するタスク名です。 */
  readonly name: string;

  /** 開始日です。YYYY-MM-DD 形式を前提とします。 */
  readonly start: string;

  /** 終了日です。YYYY-MM-DD 形式を前提とします。 */
  readonly end: string;

  /** 進捗率です。0〜100 を想定します。 */
  readonly progress: number;

  /** 依存タスク ID の一覧をカンマ区切り文字列として保持します。 */
  readonly dependencies?: string;

  /** Frappe Gantt へ引き渡す任意の CSS クラスです。 */
  readonly custom_class?: string;

  /** タスクに見積もる工数です。小数も許容します。 */
  readonly effort?: number;

  /** タスクに対する補足メモです。 */
  readonly note?: string;

  /** タスクの担当者名です。 */
  readonly assignee?: string;

  /** 親タスクの ID です。 */
  readonly parentId?: string;

  /** 同一階層内での表示順です。 */
  readonly sortOrder?: number;

  /** 将来の折り畳み制御に備えた展開状態です。 */
  readonly isExpanded?: boolean;

  /** 複数案件を 1 つのガントチャートへまとめるための案件名です。 */
  readonly project?: string;

  /** タスク種別です。未指定時は通常タスクとして扱います。 */
  readonly type?: GuanttScopeTaskType;

  /** 後方互換のため残している任意のセクション名です。 */
  readonly section?: string;
}

/**
 * CSV 解析時のエラー情報を表すインタフェースです。
 */
export interface CsvParseError {
  /** エラーが発生した行番号です。 */
  readonly rowNumber: number;

  /** 画面表示用のエラーメッセージです。 */
  readonly message: string;
}

/**
 * CSV 解析結果を表すインタフェースです。
 */
export interface CsvParseResult {
  /** 正常に取り込めたタスク一覧です。 */
  readonly tasks: GuanttScopeTask[];

  /** 解析中に検出したエラー一覧です。 */
  readonly errors: CsvParseError[];

  /** 補足メッセージ一覧です。 */
  readonly warnings: string[];
}
