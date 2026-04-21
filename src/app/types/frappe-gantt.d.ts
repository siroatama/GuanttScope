declare module 'frappe-gantt' {
  /**
   * Frappe Gantt の表示粒度です。
   */
  export type ViewMode = 'Day' | 'Week' | 'Month' | 'Quarter' | 'Year' | string;

  /**
   * ヘッダー表示関数の型です。
   */
  export type GanttHeaderTextFormatter = (
    currentDate: Date,
    previousDate?: Date,
    lang?: string,
  ) => string;

  /**
   * 1 つの表示粒度定義です。
   */
  export interface GanttViewModeOption {
    name: string;
    padding?: string | [string, string];
    step: string;
    date_format?: string;
    column_width?: number;
    lower_text?: string | GanttHeaderTextFormatter;
    upper_text?: string | GanttHeaderTextFormatter;
    upper_text_frequency?: number;
    thick_line?: (currentDate: Date) => boolean;
    snap_at?: string;
  }

  /**
   * Frappe Gantt に渡すタスク情報です。
   */
  export interface Task {
    id: string;
    name: string;
    start: string;
    end: string;
    progress?: number;
    dependencies?: string;
    custom_class?: string;
  }

  /**
   * Frappe Gantt の設定情報です。
   */
  export interface GanttOptions {
    view_mode?: ViewMode;
    view_modes?: GanttViewModeOption[];
    language?: string;
    readonly?: boolean;
    readonly_dates?: boolean;
    readonly_progress?: boolean;
    view_mode_select?: boolean;
    today_button?: boolean;
    scroll_to?: 'today' | 'start' | 'end' | string;
    date_format?: string;
    column_width?: number;
    bar_height?: number;
    padding?: number;
    lines?: 'none' | 'vertical' | 'horizontal' | 'both';
    container_height?: 'auto' | number;
    infinite_padding?: boolean;
    lower_header_height?: number;
    upper_header_height?: number;
  }

  /**
   * Frappe Gantt のメインクラスです。
   */
  export default class Gantt {
    constructor(wrapper: string | Element, tasks: Task[], options?: GanttOptions);
    change_view_mode(viewMode: ViewMode | GanttViewModeOption, maintainPos?: boolean): void;
    update_options(options: GanttOptions): void;
    scroll_current(): void;
  }
}
