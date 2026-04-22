import { ChangeDetectionStrategy, Component, ElementRef, HostListener, OnDestroy, OnInit, ViewChild, computed, effect, inject, signal } from '@angular/core';
import { CommonModule } from '@angular/common';
import { FormsModule } from '@angular/forms';
import Gantt, { type GanttOptions, type GanttViewModeOption, type ViewMode } from 'frappe-gantt';

import { type GuanttScopeTask, type GuanttScopeTaskType, type GanttViewMode } from './models/guantt-scope.models';
import {
  type ExcelImportSheetSelection,
  type ImportedExcelRoundTripContext,
  type ImportedExcelRoundTripField,
  type ImportedTaskSource,
  type ImportedTaskSourceFormatProfile,
  type ImportedViewPresetSheetSource,
} from './models/task-import.models';
import { GuanttScopeService } from './services/guantt-scope.service';
import { TaskFileImportService } from './services/task-file-import.service';
import { DesktopIntegrationService } from './services/desktop-integration.service';
import {
  TaskExcelExportService,
  type TaskExcelCellDefinition,
  type TaskExcelWorkbookDefinition,
  type TaskExcelWorksheetDefinition,
  type TaskExcelColumnDefinition,
} from './services/task-excel-export.service';
import { formatCsvExportCell, type CsvExportCellOptions } from './utils/csv-export-security.util';
import {
  TaskExcelRoundTripService,
  type ExcelRoundTripTaskRow,
} from './services/task-excel-roundtrip.service';
import { CheckMenuItem, Menu, MenuItem, PredefinedMenuItem, Submenu } from '@tauri-apps/api/menu';
import { invoke } from '@tauri-apps/api/core';
import { getCurrentWindow } from '@tauri-apps/api/window';
import {
  hasOtherViewPresetWithSameName as hasOtherViewPresetWithSameNameUtil,
  normalizeViewPresetName as normalizeViewPresetNameUtil,
} from './utils/view-preset-name.util';

/**
 * Frappe Gantt の内部 API を一部補完するための拡張型です。
 */
interface ExtendedGanttInstance extends Gantt {
  /** 現在描画中のガントチャート開始日です。 */
  gantt_start?: Date;

  /** 現在描画中のガントチャート終了日です。 */
  gantt_end?: Date;

  /** 内部の日付列を再計算します。 */
  setup_date_values?: () => void;

  /** SVG 全体を再描画します。 */
  render?: () => void;

  /** 指定日付付近までスクロールします。 */
  set_scroll_position?: (value: string) => void;

  /** ライブラリ内部で使用している描画設定です。 */
  config?: {
    /** 日付差分計算の単位です。 */
    unit?: string;

    /** 1 列あたりのステップ数です。 */
    step?: number;

    /** 列幅です。 */
    column_width?: number;

    /** ヘッダー全体の高さです。 */
    header_height?: number;
  };
}

/**
 * 画面上で指定された表示期間を表す内部インタフェースです。
 */


/**
 * Frappe Gantt の型定義に不足しているコールバックを補う拡張オプションです。
 */
interface AppGanttOptions extends GanttOptions {
  /**
   * タスクの日付変更時に呼び出されるコールバックです。
   *
   * @param task 変更対象タスク
   * @param startDate 変更後の開始日
   * @param endDate 変更後の終了日
   */
  on_date_change?: (task: { id?: string } | undefined, startDate: Date, endDate: Date) => void;

  /**
   * タスク進捗変更時に呼び出されるコールバックです。
   *
   * @param task 変更対象タスク
   * @param progress 変更後の進捗率
   */
  on_progress_change?: (task: { id?: string } | undefined, progress: number) => void;
}
/**
 * CSV 出力時のセル単位オプションです。
 */
interface CsvExportColumnDefinition {
  /** セル値です。 */
  readonly value: string;

  /** 数式インジェクション対策を適用するかどうかです。 */
  readonly options?: CsvExportCellOptions;
}

/**
 * CSV / Excel 出力で共通利用する列定義です。
 */
interface TaskExportColumnDefinition {
  /** CSV 出力時の見出し名です。 */
  readonly csvHeader: string;

  /** Excel 出力時の見出し名です。 */
  readonly excelHeader: string;

  /** Excel 出力時の列幅です。 */
  readonly excelWidth: number;

  /** Excel 上でプルダウン選択させる候補一覧です。 */
  readonly validationOptions?: readonly string[];

  /** CSV 用のセル情報を組み立てます。 */
  readonly buildCsvColumn: (task: GuanttScopeTask) => CsvExportColumnDefinition;

  /** Excel 用のセル情報を組み立てます。 */
  readonly buildExcelCell: (task: GuanttScopeTask) => TaskExcelCellDefinition;
}

interface VisibleDateRange {
  /** 表示開始日です。 */
  readonly start: Date;

  /** 表示終了日です。 */
  readonly end: Date;
}

/**
 * 選択中タスクの詳細表示用情報です。
 */
interface SelectedTaskDetail {
  /** 表示用の最上位タスク名です。 */
  readonly project: string;

  /** 表示用のタスク ID です。 */
  readonly taskId: string;

  /** 表示用の種別文字列です。 */
  readonly taskTypeLabel: string;

  /** 表示用の期間文字列です。 */
  readonly period: string;

  /** 表示用の進捗率文字列です。 */
  readonly progress: string;

  /** 表示用の工数文字列です。 */
  readonly effort: string;

  /** 表示用の担当者文字列です。 */
  readonly assignee: string;

  /** 表示用の先行タスク文字列です。 */
  readonly predecessors: string;

  /** 表示用の後続タスク文字列です。 */
  readonly successors: string;

  /** 表示用の表示クラス文字列です。 */
  readonly displayClass: string;

  /** 備考です。 */
  readonly note: string;
}


/**
 * 左側セクションパネルへ表示する 1 行分の情報です。
 */
interface SectionTaskRowDisplay {
  /** 行識別用キーです。 */
  readonly key: string;

  /** 行の上端位置です。 */
  readonly topPx: number;

  /** 行の高さです。 */
  readonly heightPx: number;

  /** セクション先頭行かどうかです。 */
  readonly isFirstRowInSection: boolean;

  /** プレースホルダー行かどうかです。 */
  readonly isPlaceholder: boolean;

  /** 対応するタスク ID です。 */
  readonly taskId: string | null;

  /** 表示用のタスク ID です。 */
  readonly taskDisplayId: string;

  /** 表示用タスク名です。 */
  readonly taskName: string;

  /** 所属最上位タスク名です。 */
  readonly projectName: string;

  /** 親タスク ID です。 */
  readonly parentTaskId: string | null;

  /** 階層深さです。 */
  readonly hierarchyDepth: number;

  /** 子タスクを持つかどうかです。 */
  readonly hasChildren: boolean;

  /** 展開状態です。 */
  readonly isExpanded: boolean;

  /** 選択中行かどうかです。 */
  readonly isSelected: boolean;

  /** 行のタスク種別です。 */
  readonly taskType: GuanttScopeTaskType | null;
}

/**
 * 左側へ表示するセクション情報です。
 */
interface ProjectSectionDisplay {
  /** セクション識別用キーです。 */
  readonly key: string;

  /** セクションに表示する最上位タスク名です。 */
  readonly projectName: string;

  /** 配下タスク件数です。 */
  readonly taskCount: number;

  /** セクション領域の高さです。 */
  readonly heightPx: number;

  /** 左側セクションパネルへ表示する行一覧です。 */
  readonly rows: readonly SectionTaskRowDisplay[];
}

/**
 * 実際に描画されたセクション領域の配置情報です。
 */
interface SectionRenderMetric {
  /** セクション領域の上端位置です。 */
  readonly topPx: number;

  /** セクション領域の高さです。 */
  readonly heightPx: number;
}

/**
 * 行編集ドロワーで扱うフォーム値です。
 */
interface TaskEditFormValue {
  /** 表示用の最上位タスク名です。 */
  readonly project: string;

  /** 表示用のタスク ID です。 */
  readonly taskId: string;

  /** 表示用の依存タスク ID 群です。
   *
   * この画面では、選択中タスクに依存している後続タスク ID を扱います。
   */
  readonly dependencies: string;

  /** 編集対象のタスク種別です。 */
  readonly taskType: GuanttScopeTaskType;

  /** 編集対象のタスク名です。 */
  readonly name: string;

  /** 編集対象の開始日です。 */
  readonly start: string;

  /** 編集対象の終了日です。 */
  readonly end: string;

  /** 編集対象の進捗率です。 */
  readonly progress: number;

  /** 編集対象の工数です。空欄も許容します。 */
  readonly effort: string;

  /** 編集対象の担当者です。 */
  readonly assignee: string;

  /** 編集対象の親タスク ID です。 */
  readonly parentTaskId: string;

  /** 編集対象の表示順です。 */
  readonly sortOrder: string;

  /** 編集対象の備考です。 */
  readonly note: string;

  /** 編集対象の CSS クラスです。 */
  readonly customClass: string;
}

/**
 * セクション追加ドロワーで扱うフォーム値です。
 */
interface SectionAddFormValue {
  /** 追加するセクション名です。 */
  readonly name: string;
}

/**
 * セクション編集ドロワーで扱うフォーム値です。
 */
interface SectionEditFormValue {
  /** 編集前の最上位タスク名です。 */
  readonly originalName: string;

  /** 編集後の最上位タスク名です。 */
  readonly name: string;
}

/**
 * タスク追加ドロワーで扱うフォーム値です。
 */
interface TaskAddFormValue {
  /** 追加先のセクション名です。 */
  readonly project: string;

  /** 追加するタスク ID です。 */
  readonly taskId: string;

  /** 追加するタスク種別です。 */
  readonly taskType: GuanttScopeTaskType;

  /** 追加するタスク名です。 */
  readonly name: string;

  /** 追加するタスクの開始日です。 */
  readonly start: string;

  /** 追加するタスクの終了日です。 */
  readonly end: string;

  /** 追加するタスクの進捗率です。 */
  readonly progress: number;

  /** 追加するタスクの工数です。空欄も許容します。 */
  readonly effort: string;

  /** 追加するタスクの担当者です。 */
  readonly assignee: string;

  /** 追加するタスクの親タスク ID です。 */
  readonly parentTaskId: string;

  /** 追加するタスクの表示順です。 */
  readonly sortOrder: string;

  /** 追加するタスクの備考です。 */
  readonly note: string;

  /** 追加するタスクが依存する先行タスク ID 群です。 */
  readonly dependencies: string;

  /** 追加する表示クラスです。 */
  readonly customClass: string;
}

/**
 * 表示クラスから算出したバー配色を表すインタフェースです。
 */
interface TaskClassAppearance {
  /** バー本体の塗り色です。 */
  readonly barFill: string;

  /** バー本体の枠線色です。 */
  readonly barStroke: string;

  /** 進捗バーの塗り色です。 */
  readonly progressFill: string;

  /** 進捗バーの枠線色です。 */
  readonly progressStroke: string;

  /** ラベル文字色です。 */
  readonly labelFill: string;

  /** ラベル文字の縁取り色です。 */
  readonly labelStroke: string;
}

/**
 * 表示クラス選択肢を表すインタフェースです。
 */
interface TaskDisplayClassOption {
  /** 内部保持する表示クラス値です。 */
  readonly value: string;

  /** 画面へ表示するラベルです。 */
  readonly label: string;

  /** プルダウン内で見せる代表色です。 */
  readonly previewColor: string;

  /** プルダウン内で見せる文字色です。 */
  readonly previewTextColor: string;
}

/**
 * タスク表示モードを表す型です。
 */
type TaskPresentationMode = 'management' | 'customer';

/** 既定で用意する表示プリセット ID です。 */
const BUILT_IN_VIEW_PRESET_IDS = {
  management: 'builtin-management',
  customer: 'builtin-customer',
} as const;

/**
 * 表示プリセットに保存する設定値を表すインタフェースです。
 */
interface ViewPresetSettings {
  /** タスク表示モードです。 */
  readonly mode: TaskPresentationMode;

  /** ガントチャートの表示粒度です。 */
  readonly viewMode: GanttViewMode;

  /** 詳細情報バーを表示するかどうかです。 */
  readonly showDetailPanel: boolean;

  /** 階層を絞って表示する際に使用するタスクレベルです。 */
  readonly customerTaskLevel: number;

  /** 四半期表示の起点月です。 */
  readonly quarterStartMonth: number;

  /** 基準日です。 */
  readonly baseDate: string;
}

/**
 * 1 件分の表示プリセットを表すインタフェースです。
 */
interface ViewPresetDefinition {
  /** プリセット識別子です。 */
  readonly id: string;

  /** 画面へ表示するプリセット名です。 */
  readonly name: string;

  /** プリセットに含める設定値です。 */
  readonly settings: ViewPresetSettings;
}

/**
 * 表示プリセット JSON 全体を表すインタフェースです。
 */
interface ViewPresetFileDefinition {
  /** スキーマバージョンです。 */
  readonly schemaVersion: number;

  /** 初期適用するプリセット ID です。 */
  readonly defaultPresetId?: string;

  /** 画面へ表示するプリセット一覧です。 */
  readonly presets: readonly ViewPresetDefinition[];
}

/**
 * デスクトップ版で利用するネイティブメニュー参照です。
 */
interface DesktopMenuBindings {
  /** アプリ全体へ適用したメニュー本体です。 */
  readonly menu: Menu;

  /** ファイルメニュー: 上書き保存です。 */
  readonly fileSaveItem: MenuItem;

  /** ファイルメニュー: 名前を付けて保存です。 */
  readonly fileSaveAsItem: MenuItem;

  /** ファイルメニュー: SVG エクスポートです。 */
  readonly fileExportSvgItem: MenuItem;

  /** 編集メニュー: タスク追加です。 */
  readonly editTaskAddItem: MenuItem;

  /** 編集メニュー: タスク編集です。 */
  readonly editTaskEditItem: MenuItem;

  /** 編集メニュー: タスク削除です。 */
  readonly editTaskDeleteItem: MenuItem;

  /** 編集メニュー: クリップボードから読み込みです。 */
  readonly editClipboardImportItem: MenuItem;

  /** 編集メニュー: クリップボードへコピーです。 */
  readonly editClipboardCopyItem: MenuItem;

  /** タスクメニュー: 上へ移動です。 */
  readonly taskMoveUpItem: MenuItem;

  /** タスクメニュー: 下へ移動です。 */
  readonly taskMoveDownItem: MenuItem;

  /** タスクメニュー: 右へ移動です。 */
  readonly taskIndentItem: MenuItem;

  /** タスクメニュー: 左へ移動です。 */
  readonly taskOutdentItem: MenuItem;

  /** 表示メニュー: 詳細バー表示です。 */
  readonly viewDetailBarItem: CheckMenuItem;

  /** 表示メニュー: 読み取り専用です。 */
  readonly viewReadonlyItem: CheckMenuItem;

  /** 表示メニュー: イナズマ線表示です。 */
  readonly viewProgressLineItem: CheckMenuItem;

  /** 表示メニュー: 基準日表示です。 */
  readonly viewReferenceDateItem: CheckMenuItem;

  /** 表示メニュー: 基準日へ移動です。 */
  readonly viewScrollToReferenceDateItem: MenuItem;
}


/**
 * Excel 読み込み時に、1 ファイル分として確定したシート選択結果です。
 */
interface SelectedExcelImportSheets extends ExcelImportSheetSelection {
  /** 表示プリセットを読み込まない選択肢も含めて扱いやすくするため、空文字列を許容します。 */
  readonly viewPresetSheetName?: string;
}

/**
 * CSV からガントチャートを生成するメイン画面コンポーネントです。
 */
@Component({
  selector: 'app-root',
  standalone: true,
  imports: [CommonModule, FormsModule],
  templateUrl: './app.component.html',
  styleUrls: ['./app.component.css'],
  changeDetection: ChangeDetectionStrategy.OnPush,
})
export class AppComponent implements OnInit, OnDestroy {
  /** CSV 解析サービスです。 */
  private readonly guanttScopeService = inject(GuanttScopeService);

  /** ファイル種別を吸収する取り込みサービスです。 */
  private readonly taskFileImportService = inject(TaskFileImportService);

  /** デスクトップ版との橋渡しを行う統合サービスです。 */
  private readonly desktopIntegrationService = inject(DesktopIntegrationService);

  /** Excel 出力を生成するサービスです。 */
  private readonly taskExcelExportService = inject(TaskExcelExportService);

  /** 単一 Excel 読み込み時に元ブックへ書き戻すサービスです。 */
  private readonly taskExcelRoundTripService = inject(TaskExcelRoundTripService);

  /** 現在の実行環境がデスクトップアプリかどうかです。 */
  protected readonly isDesktopApp = this.desktopIntegrationService.isTauriRuntime();

  /** ガントチャート描画領域です。 */
  @ViewChild('ganttHost')
  private ganttHost?: ElementRef<HTMLElement>;

  /** セクション・タスク操作メニューのルート要素です。 */
  @ViewChild('taskSectionActionMenuRoot')
  private taskSectionActionMenuRoot?: ElementRef<HTMLElement>;

  /** コンポーネントのホスト要素参照です。 */
  private readonly hostElement = inject(ElementRef<HTMLElement>);

  /** タスク名インライン編集用の入力要素です。 */
  @ViewChild('inlineTaskNameInput')
  private inlineTaskNameInput?: ElementRef<HTMLInputElement>;

  /** セクション名インライン編集用の入力要素です。 */
  @ViewChild('inlineSectionNameInput')
  private inlineSectionNameInput?: ElementRef<HTMLInputElement>;

  /** Frappe Gantt のインスタンスです。 */
  private ganttInstance: Gantt | null = null;

  /** マイルストーン見た目を追従させる属性監視です。 */
  private readonly milestoneMutationObservers = new Map<SVGGElement, MutationObserver>();

  /** 週表示の開始曜日です。0:日曜, 1:月曜。 */
  private readonly weekStartsOn = 1;

  /** 日表示時の列幅です。 */
  private readonly dayColumnWidth = 48;

  /** 週表示時の列幅です。 */
  private readonly weekColumnWidth = 140;

  /** 2 週間表示時の列幅です。 */
  private readonly twoWeekColumnWidth = 168;

  /** 月表示時の列幅です。 */
  private readonly monthColumnWidth = 120;

  /** 四半期表示時の列幅です。 */
  private readonly quarterColumnWidth = 180;

  /** 年表示時の列幅です。 */
  private readonly yearColumnWidth = 120;

  /** タスクバーの高さです。 */
  private readonly taskBarHeight = 20;

  /** タスク行の上下余白です。 */
  private readonly taskRowPadding = 8;

  /** 開始日・終了日調整用ハンドルの横幅です。 */
  private readonly resizeHandleWidth = 14;

  /** 開始日・終了日調整用ハンドルの最小高さです。 */
  private readonly resizeHandleMinHeight = 14;

  /** 上段ヘッダーの高さです。 */
  private readonly upperHeaderHeight = 45;

  /** 下段ヘッダーの高さです。 */
  private readonly lowerHeaderHeight = 30;

  /** 1 行あたりの高さです。 */
  private readonly taskRowHeight = this.taskBarHeight + this.taskRowPadding;

  /** 左側セクション列のヘッダー高さです。 */
  protected readonly syncedSectionHeaderHeight = signal(this.upperHeaderHeight + this.lowerHeaderHeight);
  protected readonly horizontalScrollbarReservePx = signal(0);

  /** 左側セクション列の 1 行あたり高さです。 */
  protected readonly syncedSectionRowHeight = signal(this.taskRowHeight);

  /** 左側タスクペインの既定幅です。 */
  private readonly defaultSectionColumnWidth = 320;

  /** 左側タスクペインの最小幅です。 */
  private readonly minSectionColumnWidth = 220;

  /** 左側タスクペインの最大幅です。 */
  private readonly maxSectionColumnWidth = 720;

  /** 左側タスクペインの幅です。 */
  protected readonly sectionColumnWidth = signal(this.defaultSectionColumnWidth);

  /** 画面タイトルです。 */
  protected readonly title = 'GuanttScope';

  /** サポートする表示粒度一覧です。 */
  protected readonly viewModes: readonly GanttViewMode[] = ['Day', 'Week', 'TwoWeek', 'Month', 'Quarter', 'Year'];

  /** 表示粒度の日本語ラベルです。 */
  protected readonly viewModeLabels: Record<GanttViewMode, string> = {
    Day: '日',
    Week: '週',
    TwoWeek: '2週間',
    Month: '月',
    Quarter: '四半期',
    Year: '年',
  };

  /** サンプル CSV のプレビュー文字列です。 */
  protected readonly sampleCsvPreview = [
    'ID,Lv1,Lv2,Lv3,開始日,終了日,種別,進捗率,工数,担当者,備考,依存タスク,背景色',
    'P1,基幹刷新PJ,,,2026-04-01,2026-09-25,task,35,0,PM,親タスクは子タスクから期間を自動計算します,,灰',
    'T1,基幹刷新PJ,キックオフ,,2026-04-01,2026-04-02,task,100,2,PM,体制確定,,青',
    'T2,基幹刷新PJ,要件定義,,2026-04-03,2026-04-18,task,100,12,業務チーム,現行業務整理,T1,緑',
    'M1,基幹刷新PJ,要件確定,,2026-04-21,2026-04-21,milestone,100,0,PM,要件確定,T2,灰',
    'T3,基幹刷新PJ,基本設計,,2026-04-22,2026-05-16,task,80,18,設計チーム,外部IF設計,M1,紫',
    'M2,基幹刷新PJ,基本設計,設計レビュー,2026-05-12,2026-05-12,milestone,0,0,PM,レビュー実施,T3,すみれ',
    'T4,基幹刷新PJ,詳細設計,,2026-05-20,2026-06-13,task,45,20,設計チーム,画面・バッチ設計,M2,すみれ',
    'T5,基幹刷新PJ,開発,,2026-06-16,2026-08-14,task,20,45,開発チーム,API・画面開発,T4,青緑',
    'M3,基幹刷新PJ,リリース,,2026-09-25,2026-09-25,milestone,0,0,PM,本番リリース,T5,赤',
  ].join('\n');

  /** 表示クラスの基本選択肢一覧です。 */
  protected readonly baseTaskDisplayClassOptions: readonly TaskDisplayClassOption[] = [
    { value: '', label: '未設定', previewColor: '#ffffff', previewTextColor: '#0f172a' },
    { value: 'color-slate', label: '灰', previewColor: '#64748b', previewTextColor: '#f8fafc' },
    { value: 'color-blue', label: '青', previewColor: '#2563eb', previewTextColor: '#f8fafc' },
    { value: 'color-sky', label: '水色', previewColor: '#0ea5e9', previewTextColor: '#f8fafc' },
    { value: 'color-teal', label: '青緑', previewColor: '#0f766e', previewTextColor: '#f8fafc' },
    { value: 'color-green', label: '緑', previewColor: '#16a34a', previewTextColor: '#f8fafc' },
    { value: 'color-lime', label: '黄緑', previewColor: '#65a30d', previewTextColor: '#f8fafc' },
    { value: 'color-yellow', label: '黄', previewColor: '#facc15', previewTextColor: '#0f172a' },
    { value: 'color-amber', label: '黄土', previewColor: '#fbbf24', previewTextColor: '#0f172a' },
    { value: 'color-orange', label: '橙', previewColor: '#ea580c', previewTextColor: '#f8fafc' },
    { value: 'color-red', label: '赤', previewColor: '#dc2626', previewTextColor: '#f8fafc' },
    { value: 'color-rose', label: '紅', previewColor: '#e11d48', previewTextColor: '#f8fafc' },
    { value: 'color-purple', label: '紫', previewColor: '#7c3aed', previewTextColor: '#f8fafc' },
    { value: 'color-violet', label: 'すみれ', previewColor: '#6d28d9', previewTextColor: '#f8fafc' },
  ];

  /** 旧表示クラス値を色選択値へ寄せるための対応表です。 */
  private readonly legacyDisplayClassAliasMap: Readonly<Record<string, string>> = {
    '灰': 'color-slate',
    '青': 'color-blue',
    '水色': 'color-sky',
    '青緑': 'color-teal',
    '緑': 'color-green',
    '黄緑': 'color-lime',
    '黄': 'color-yellow',
    '黄土': 'color-amber',
    '橙': 'color-orange',
    '赤': 'color-red',
    '紅': 'color-rose',
    '紫': 'color-purple',
    'すみれ': 'color-violet',
    'phase-planning': 'color-blue',
    'phase-requirements': 'color-green',
    'phase-design': 'color-purple',
    'phase-build': 'color-teal',
    'phase-environment': 'color-sky',
    'phase-test': 'color-orange',
    'phase-deploy': 'color-red',
  };

  /** 読み込んだファイル名です。 */
  protected readonly selectedFileName = signal('');

  /** 現在のタスク CSV / Excel 保存先パスです。 */
  protected readonly currentTaskDocumentPath = signal('');

  /** 単一 Excel 読み込み時のラウンドトリップ保存情報です。 */
  private readonly currentExcelRoundTripContext = signal<ImportedExcelRoundTripContext | null>(null);

  /** 単一ファイル読み込み時の元形式プロファイルです。 */
  private readonly currentImportedTaskSourceFormat = signal<ImportedTaskSourceFormatProfile | null>(null);

  /** 最後に保存またはファイル読込した時点の CSV スナップショットです。 */
  private readonly savedTaskDocumentSnapshot = signal('');

  /** アプリの表示用バージョン文字列です。 */
  protected readonly appVersion = '0.1.0';

  /** 読み込んだタスク一覧です。 */
  protected readonly tasks = signal<GuanttScopeTask[]>([]);

  /** 画面表示用のエラーメッセージ一覧です。 */
  protected readonly errorMessages = signal<string[]>([]);

  /** 画面表示用の警告メッセージ一覧です。 */
  protected readonly warningMessages = signal<string[]>([]);

  /** Excel シート選択ダイアログの開閉状態です。 */
  protected readonly excelSheetSelectionDialogOpen = signal(false);

  /** シート選択対象の Excel ファイル名です。 */
  protected readonly excelSheetSelectionFileName = signal('');

  /** 選択可能な Excel シート名一覧です。 */
  protected readonly excelSheetSelectionOptions = signal<readonly string[]>([]);

  /** ダイアログで現在選択中の Excel タスクシート名です。 */
  protected readonly selectedExcelSheetName = signal('');

  /** ダイアログで現在選択中の表示プリセットシート名です。空文字列時は読み込みません。 */
  protected readonly selectedExcelViewPresetSheetName = signal('');

  /** 現在の表示粒度です。 */
  protected readonly currentViewMode = signal<GanttViewMode>('Day');

  /** タスクの表示モードです。 */
  protected readonly taskPresentationMode = signal<TaskPresentationMode>('management');

  /** タスク表示モードの選択肢一覧です。 */
  protected readonly taskPresentationModeOptions: readonly { readonly value: TaskPresentationMode; readonly label: string }[] = [
    { value: 'management', label: 'すべて表示' },
    { value: 'customer', label: '階層で絞り込み' },
  ] as const;

  /** 階層を絞って表示する際のタスクレベルです。 */
  protected readonly customerVisibleTaskLevel = signal(0);

  /** 四半期表示で Q1 を開始する起点月です。1=1月, 12=12月。 */
  protected readonly quarterStartMonth = signal(1);

  /** 四半期起点月の選択肢一覧です。 */
  protected readonly quarterStartMonthOptions = [
    { value: 1, label: '1月' },
    { value: 2, label: '2月' },
    { value: 3, label: '3月' },
    { value: 4, label: '4月' },
    { value: 5, label: '5月' },
    { value: 6, label: '6月' },
    { value: 7, label: '7月' },
    { value: 8, label: '8月' },
    { value: 9, label: '9月' },
    { value: 10, label: '10月' },
    { value: 11, label: '11月' },
    { value: 12, label: '12月' },
  ] as const;

  /** 読み取り専用フラグです。 */
  protected readonly readonlyMode = signal(false);

  /** 画面上で指定する表示開始日です。 */
  protected readonly displayStartDate = signal('');

  /** 画面上で指定する表示終了日です。 */
  protected readonly displayEndDate = signal('');

  /** 青線で表現する基準日です。 */
  protected readonly referenceDate = signal(this.getCurrentJstDateString());

  /** 基準日マーカーを表示するかどうかです。 */
  protected readonly showReferenceDateMarker = signal(true);

  /** イナズマ線を表示するかどうかです。 */
  protected readonly showProgressLine = signal(false);

  /** タスク詳細バーを表示するかどうかです。 */
  protected readonly showTaskDetailBar = signal(false);

  /** セクション・タスク操作メニューを表示するかどうかです。 */
  protected readonly taskSectionActionMenuOpen = signal(false);

  /** 日付入力欄の妥当性エラーメッセージです。 */
  protected readonly dateControlErrorMessage = signal('');

  /** 直近の読込時刻です。 */
  protected readonly loadedAt = signal<Date | null>(null);

  /** 説明ドロワーの開閉状態です。 */
  protected readonly settingsDrawerOpen = signal(false);

  /** 設定ドロワーの開閉状態です。 */
  protected readonly configurationDrawerOpen = signal(false);

  /** バージョン情報ダイアログの開閉状態です。 */
  protected readonly aboutDialogOpen = signal(false);

  /** 読み込んだ表示プリセット JSON のファイル名です。 */
  protected readonly viewPresetFileName = signal('');

  /** 読み込んだ表示プリセット一覧です。 */
  protected readonly viewPresetDefinitions = signal<ViewPresetDefinition[]>(this.createBuiltInViewPresetDefinitions());

  /** 現在選択中の表示プリセット ID です。 */
  protected readonly selectedViewPresetId = signal<string>(BUILT_IN_VIEW_PRESET_IDS.management);

  /** 新規保存時に使用する表示プリセット名です。 */
  protected readonly viewPresetDraftName = signal('すべて表示');

  /** 表示プリセット操作に関する補足メッセージ一覧です。 */
  protected readonly viewPresetMessages = signal<string[]>([]);

  /** 選択中の表示プリセットです。 */
  protected readonly selectedViewPreset = computed(() => {
    const selectedPresetId = this.selectedViewPresetId();
    return this.viewPresetDefinitions().find((preset: ViewPresetDefinition) => preset.id === selectedPresetId) ?? null;
  });

  /** 表示プリセットが 1 件以上存在するかどうかです。 */
  protected readonly hasViewPresets = computed(() => this.viewPresetDefinitions().length > 0);

  /** 選択中の表示プリセットを削除できるかどうかです。 */
  protected readonly canDeleteSelectedViewPreset = computed(() => {
    const selectedPresetId = this.selectedViewPresetId().trim();

    return this.viewPresetDefinitions().length > 1
      && !!selectedPresetId
      && this.viewPresetDefinitions().some((preset: ViewPresetDefinition) => preset.id === selectedPresetId);
  });

  /** Excel シート選択ダイアログの応答待ちを解決するためのコールバックです。 */
  private excelSheetSelectionResolver: ((selection: SelectedExcelImportSheets | null) => void) | null = null;

  /** 選択中タスクの内部 ID です。 */
  protected readonly selectedTaskId = signal<string | null>(null);

  /** 選択中タスク名のインライン編集状態です。 */
  protected readonly inlineTaskNameEditMode = signal(false);

  /** 選択中タスク名のインライン編集中ドラフト値です。 */
  protected readonly inlineTaskNameDraft = signal('');

  /** 選択中タスク名のインライン編集エラーメッセージです。 */
  protected readonly inlineTaskNameErrorMessage = signal('');

  /** 行編集ドロワーの開閉状態です。 */
  protected readonly taskEditDrawerOpen = signal(false);

  /** 行編集ドロワーの入力値です。 */
  protected readonly taskEditFormValue = signal<TaskEditFormValue>(this.createEmptyTaskEditFormValue());

  /** 行編集ドロワーのバリデーションメッセージ一覧です。 */
  protected readonly taskEditErrorMessages = signal<string[]>([]);

  /** セクション追加ドロワーの開閉状態です。 */
  protected readonly sectionAddDrawerOpen = signal(false);

  /** セクション追加ドロワーの入力値です。 */
  protected readonly sectionAddFormValue = signal<SectionAddFormValue>(this.createEmptySectionAddFormValue());

  /** セクション追加ドロワーのバリデーションメッセージ一覧です。 */
  protected readonly sectionAddErrorMessages = signal<string[]>([]);

  /** 選択中のセクション名です。 */
  protected readonly selectedSectionName = signal<string | null>(null);

  /** インライン編集中のセクション名です。 */
  protected readonly inlineSectionNameEditTarget = signal<string | null>(null);

  /** セクション名のインライン編集中ドラフト値です。 */
  protected readonly inlineSectionNameDraft = signal('');

  /** セクション名のインライン編集エラーメッセージです。 */
  protected readonly inlineSectionNameErrorMessage = signal('');

  /** セクション名インライン編集ポップオーバーの表示上端座標です。 */
  protected readonly inlineSectionEditorViewportTop = signal(0);

  /** セクション名インライン編集ポップオーバーの表示左端座標です。 */
  protected readonly inlineSectionEditorViewportLeft = signal(0);

  /** セクション名インライン編集ポップオーバーの表示幅です。 */
  protected readonly inlineSectionEditorViewportWidth = signal(240);

  /** セクション編集ドロワーの開閉状態です。 */
  protected readonly sectionEditDrawerOpen = signal(false);

  /** セクション編集ドロワーの入力値です。 */
  protected readonly sectionEditFormValue = signal<SectionEditFormValue>(this.createEmptySectionEditFormValue());

  /** セクション編集ドロワーのバリデーションメッセージ一覧です。 */
  protected readonly sectionEditErrorMessages = signal<string[]>([]);

  /** ガント描画結果に追従したセクション配置情報です。 */
  protected readonly renderedSectionMetrics = signal<Record<string, SectionRenderMetric>>({});

  /** 左側セクション列本体の高さです。 */
  protected readonly renderedSectionBodyHeight = signal(0);

  /** タスク追加ドロワーの開閉状態です。 */
  protected readonly taskAddDrawerOpen = signal(false);

  /** 最上位タスク追加モードで開いているかどうかです。 */
  protected readonly taskAddProjectMode = signal(false);

  /** タスク追加ドロワーの入力値です。 */
  protected readonly taskAddFormValue = signal<TaskAddFormValue>(this.createEmptyTaskAddFormValue());

  /** タスク追加ドロワーのバリデーションメッセージ一覧です。 */
  protected readonly taskAddErrorMessages = signal<string[]>([]);

  /** 左ペインでドラッグ中のタスク ID です。 */
  protected readonly leftTreeDraggingTaskId = signal<string | null>(null);

  /** 左ペインでドロップ候補になっているタスク ID です。 */
  protected readonly leftTreeDropTargetTaskId = signal<string | null>(null);

  /** 左側タスクペインのリサイズ中かどうかです。 */
  protected readonly sectionPaneResizing = signal(false);

  /** 左側タスクペインのリサイズ開始時のマウス X 座標です。 */
  private sectionPaneResizeStartX = 0;

  /** 左側タスクペインのリサイズ開始時の幅です。 */
  private sectionPaneResizeStartWidth = this.defaultSectionColumnWidth;

  /** セクション追加で採番する連番です。 */
  private sectionPlaceholderSequence = 0;

  /** 行編集ドロワーで選択可能な表示クラス一覧です。 */
  protected readonly taskEditDisplayClassOptions = computed<readonly TaskDisplayClassOption[]>(() => (
    this.buildTaskDisplayClassOptions(this.taskEditFormValue().customClass)
  ));

  /** タスク追加ドロワーで選択可能な表示クラス一覧です。 */
  protected readonly taskAddDisplayClassOptions = computed<readonly TaskDisplayClassOption[]>(() => (
    this.buildTaskDisplayClassOptions(this.taskAddFormValue().customClass)
  ));

  /** タスク種別の選択肢一覧です。 */
  protected readonly taskTypeOptions: readonly { readonly value: GuanttScopeTaskType; readonly label: string }[] = [
    { value: 'task', label: '通常タスク' },
    { value: 'milestone', label: 'マイルストーン' },
  ] as const;

  /**
   * タスク追加フォームで指定できる種別かどうかを返します。
   *
   * 最上位タスクは通常タスクのみ許可し、マイルストーン化できないようにします。
   *
   * @param taskType 判定対象の種別
   * @returns 選択可能な場合は true
   */
  protected canSelectTaskAddType(taskType: GuanttScopeTaskType): boolean {
    return taskType === 'task' || taskType === 'milestone';
  }

  /**
   * 行編集フォームで指定できる種別かどうかを返します。
   *
   * 最上位タスクは通常タスクのみ許可し、マイルストーン化できないようにします。
   *
   * @param taskType 判定対象の種別
   * @returns 選択可能な場合は true
   */
  protected canSelectTaskEditType(taskType: GuanttScopeTaskType): boolean {
    return taskType === 'task' || !this.selectedTaskHasChildren();
  }

  /** タスク追加フォームで選択できる親タスク候補一覧です。 */
  protected readonly taskAddParentOptions = computed(() => this.buildParentTaskOptions(
    '',
  ));

  /** タスク編集フォームで選択できる親タスク候補一覧です。 */
  protected readonly taskEditParentOptions = computed<readonly { readonly value: string; readonly label: string }[]>(() => {
    const selectedTask = this.selectedTask();

    if (!selectedTask) {
      return [];
    }

    return this.buildParentTaskOptions(
      '',
      selectedTask.id,
      this.collectDescendantTaskIds(selectedTask.id),
    );
  });

  
  /** 現在の表示条件でガントへ描画するタスク一覧です。 */
  protected readonly visibleChartTasks = computed<GuanttScopeTask[]>(() => {
    const currentTasks = this.tasks();
    const editableTaskMap = new Map<string, GuanttScopeTask>(
      currentTasks
        .filter((task) => this.isEditableTask(task))
        .map((task) => [task.id, task] as const),
    );
    const emptySectionNames = new Set(
      currentTasks
        .map((task) => task.project?.trim() || '最上位タスク未設定')
        .filter((projectName, index, projectNames) => projectNames.indexOf(projectName) == index)
        .filter((projectName) => !currentTasks.some((task) => this.isEditableTask(task) && ((task.project?.trim() || '最上位タスク未設定') === projectName))),
    );
    const layoutTasks = currentTasks.filter((task) => {
      if (this.isSectionPlaceholderTask(task)) {
        return emptySectionNames.has(task.project?.trim() || '最上位タスク未設定');
      }

      return this.isEditableTask(task)
        && this.isTaskVisibleInCurrentMode(task, editableTaskMap)
        && this.isTaskVisibleInExpandedState(task, editableTaskMap);
    });
    const visibleEditableTasks = layoutTasks.filter((task) => this.isEditableTask(task));

    return this.normalizeVisibleTaskDependencies(visibleEditableTasks);
  });

  /** 現在の表示条件に一致する実タスクが存在するかどうかです。 */
  protected readonly hasVisibleChartTasks = computed<boolean>(() => (
    this.visibleChartTasks().some((task) => this.isEditableTask(task))
  ));

  /** 選択中タスクが現在の表示条件で表示対象かどうかです。 */
  protected readonly selectedTaskVisible = computed<boolean>(() => {
    const selectedTask = this.selectedTask();

    if (!selectedTask) {
      return false;
    }

    return this.visibleChartTasks().some((task) => task.id === selectedTask.id);
  });

  /** 選択中タスクが子タスクを持つかどうかです。 */
  protected readonly selectedTaskHasChildren = computed(() => {
    const selectedTask = this.selectedTask();
    return selectedTask ? this.hasChildTasks(selectedTask.id) : false;
  });

  /** 選択中タスクが最上位レベルかどうかです。 */
  protected readonly selectedTaskIsRootTask = computed(() => {
    const selectedTask = this.selectedTask();
    return selectedTask ? this.isRootTask(selectedTask) : false;
  });

  /** タスク追加フォームで親タスク未指定かどうかです。 */
  protected readonly taskAddCreatesRootTask = computed(() => (
    !this.taskAddFormValue().parentTaskId.trim()
  ));

  /**
   * 現在値を含めた表示クラス選択肢一覧を組み立てます。
   *
   * @param currentCustomClass 現在の表示クラス値
   * @returns プルダウンへ表示する選択肢一覧
   */
  private buildTaskDisplayClassOptions(currentCustomClass: string): readonly TaskDisplayClassOption[] {
    const normalizedCurrentClass = this.normalizeDisplayClassSelectionValue(currentCustomClass);

    if (!normalizedCurrentClass || this.baseTaskDisplayClassOptions.some((option) => option.value === normalizedCurrentClass)) {
      return this.baseTaskDisplayClassOptions;
    }

    const fallbackAppearance = this.resolveTaskClassAppearance(normalizedCurrentClass);

    return [
      ...this.baseTaskDisplayClassOptions,
      {
        value: normalizedCurrentClass,
        label: `現在の値 (${normalizedCurrentClass})`,
        previewColor: fallbackAppearance?.barFill ?? '#334155',
        previewTextColor: fallbackAppearance?.labelFill ?? '#f8fafc',
      },
    ];
  }

  /**
   * 表示クラス選択値へ使う代表色を返します。
   *
   * @param rawValue 現在の表示クラス値
   * @returns プルダウンへ反映する背景色
   */
  protected getDisplayClassPreviewColor(rawValue: string): string {
    const normalizedValue = this.normalizeDisplayClassSelectionValue(rawValue);
    const matchedOption = this.baseTaskDisplayClassOptions.find((option) => option.value === normalizedValue);
    return matchedOption?.previewColor ?? this.resolveTaskClassAppearance(normalizedValue)?.barFill ?? '#ffffff';
  }

  /**
   * 表示クラス選択値へ使う文字色を返します。
   *
   * @param rawValue 現在の表示クラス値
   * @returns プルダウンへ反映する文字色
   */
  protected getDisplayClassPreviewTextColor(rawValue: string): string {
    const normalizedValue = this.normalizeDisplayClassSelectionValue(rawValue);
    const matchedOption = this.baseTaskDisplayClassOptions.find((option) => option.value === normalizedValue);
    return matchedOption?.previewTextColor ?? this.resolveTaskClassAppearance(normalizedValue)?.labelFill ?? '#0f172a';
  }


  /** タスク追加時に選択できる最上位タスク一覧です。 */
  protected readonly availableProjects = computed<readonly string[]>(() => {
    const rootTaskNames: string[] = [];

    // 画面上へ並んでいる順序を保ったまま、重複しない最上位タスク名一覧を返します。
    this.tasks().forEach((task) => {
      if (!this.isEditableTask(task) || !this.isRootTask(task)) {
        return;
      }

      const rootTaskName = this.getRootTaskName(task);

      if (!rootTaskName || rootTaskNames.includes(rootTaskName)) {
        return;
      }

      rootTaskNames.push(rootTaskName);
    });

    return rootTaskNames;
  });

  /** 選択中のタスクです。 */
  protected readonly selectedTask = computed(() => {
    const selectedTaskId = this.selectedTaskId();

    if (!selectedTaskId) {
      return null;
    }

    return this.tasks().find((task) => task.id === selectedTaskId) ?? null;
  });


  /** 選択中タスクの詳細表示用情報です。 */
  protected readonly selectedTaskDetail = computed<SelectedTaskDetail | null>(() => {
    const task = this.selectedTask();

    if (!task) {
      return null;
    }

    const projectName = this.getRootTaskName(task);
    const predecessorIds = this.toOriginalDependencies(task.dependencies);
    const successorIds = this.getDependentTaskDisplayIds(task).join(', ');
    const displayClassLabel = this.getTaskDisplayClassLabel(task.custom_class);

    const periodText = this.isMilestoneTask(task)
      ? this.formatTaskDateText(task.start)
      : `${this.formatTaskDateText(task.start)} ～ ${this.formatTaskDateText(task.end)}`;

    return {
      project: projectName,
      taskId: this.resolveUserVisibleTaskId(task),
      taskTypeLabel: this.getTaskTypeLabel(task.type),
      period: periodText,
      progress: `${Math.max(0, Math.min(100, Math.round(task.progress)))}%`,
      effort: task.effort == null || !Number.isFinite(task.effort) ? '未設定' : `${task.effort} 人日`,
      assignee: (task.assignee ?? '').trim() || '未設定',
      predecessors: predecessorIds || 'なし',
      successors: successorIds || 'なし',
      displayClass: displayClassLabel,
      note: (task.note ?? '').trim(),
    };
  });

  /** 詳細バーへ表示する選択中タスクの詳細情報です。 */
  protected readonly visibleSelectedTaskDetail = computed<SelectedTaskDetail | null>(() => {
    // 詳細バー非表示時は、選択中タスクがあっても表示データを返しません。
    if (!this.showTaskDetailBar()) {
      return null;
    }

    // 現在の表示条件で見えていないタスクは、詳細バーにも表示しません。
    if (!this.selectedTaskVisible()) {
      return null;
    }

    return this.selectedTaskDetail();
  });

  /** タスクが選択されているかどうかです。 */
  protected readonly hasSelectedTask = computed(() => this.selectedTask() !== null && this.selectedTaskVisible());

  /** セクションが選択されているかどうかです。 */
  protected readonly hasSelectedSection = computed(() => (this.selectedSectionName()?.trim().length ?? 0) > 0);

  /** タスク追加時に優先して選択する最上位タスク名です。 */
  protected readonly preferredProjectForTaskAdd = computed(() => (
    (this.selectedTask() ? this.getRootTaskName(this.selectedTask()) : '')
    || this.selectedSectionName()?.trim()
    || this.availableProjects()[0]
    || ''
  ));

  /** マウスホイールで縦スクロールした際に、ガントチャートが横移動しないよう制御するハンドラーです。 */
  protected readonly onGanttWheel = (event: WheelEvent): void => {
    // タスク未表示時は制御不要のため何もしません。
    if (!this.hasTasks()) {
      return;
    }

    // 縦方向のホイール操作のみを補正対象とします。
    if (Math.abs(event.deltaY) <= Math.abs(event.deltaX)) {
      return;
    }

    // Frappe Gantt 側へホイールイベントを渡さず、通常の縦スクロールとして扱います。
    event.preventDefault();
    window.scrollBy({
      top: event.deltaY,
      left: 0,
      behavior: 'auto',
    });
  };

  /** タスクが存在するかどうかです。 */
  protected readonly hasTasks = computed(() => this.tasks().some((task) => this.isEditableTask(task)));

  /** 現在の保存先パスが存在するかどうかです。 */
  protected readonly hasCurrentTaskDocumentPath = computed(() => this.currentTaskDocumentPath().trim().length > 0);

  /** 現在のドキュメント表示名です。 */
  protected readonly currentDocumentDisplayName = computed(() => {
    const currentPath = this.currentTaskDocumentPath().trim();

    if (currentPath) {
      return this.extractFileNameFromPath(currentPath);
    }

    return this.selectedFileName().trim();
  });

  /** 現在のタスク CSV に未保存変更があるかどうかです。 */
  protected readonly hasUnsavedTaskDocumentChanges = computed(() => {
    const currentTasks = this.tasks();
    const snapshot = this.savedTaskDocumentSnapshot();

    if (currentTasks.length <= 0) {
      return snapshot.length > 0;
    }

    return this.buildCurrentTasksCsvText() !== snapshot;
  });

  /** 現在のウィンドウタイトルです。 */
  protected readonly windowTitleText = computed(() => {
    const baseTitle = 'GuanttScope';
    const documentDisplayName = this.currentDocumentDisplayName();
    const dirtySuffix = this.hasUnsavedTaskDocumentChanges() ? ' - *' : '';

    if (!documentDisplayName) {
      return `${baseTitle}${dirtySuffix}`;
    }

    return `${baseTitle} - ${documentDisplayName}${dirtySuffix}`;
  });

  /**
   * デスクトップ版のメニュー状態を信号変更に追従させます。
   */
  private readonly desktopMenuStateSyncEffectRef = effect(() => {
    if (!this.isDesktopApp) {
      return;
    }

    const nextState = {
      hasTasks: this.hasTasks(),
      hasSelectedTask: this.hasSelectedTask(),
      hasCurrentTaskDocumentPath: this.hasCurrentTaskDocumentPath(),
      showDetailBar: this.showTaskDetailBar(),
      readonlyMode: this.readonlyMode(),
      showProgressLine: this.showProgressLine(),
      showReferenceDate: this.showReferenceDateMarker(),
    } as const;

    queueMicrotask(() => {
      void this.syncDesktopMenuState(nextState);
    });
  });

  /** ウィンドウタイトルを信号変更に追従させます。 */
  private readonly windowTitleSyncEffectRef = effect(() => {
    const nextWindowTitle = this.windowTitleText();

    queueMicrotask(() => {
      void this.applyWindowTitle(nextWindowTitle);
    });
  });

  /** 最後に反映したウィンドウタイトルです。 */
  private lastAppliedWindowTitle = '';

  /** デスクトップ版で生成したネイティブメニュー参照です。 */
  private desktopMenuBindings: DesktopMenuBindings | null = null;

  /**
   * コンポーネント初期化時にデスクトップ版メニューを構築します。
   */
  public ngOnInit(): void {
    if (!this.isDesktopApp) {
      return;
    }

    void this.initializeDesktopMenu();
  }

  /**
   * コンポーネント破棄時にネイティブメニュー参照を解放します。
   */
  public ngOnDestroy(): void {
    this.desktopMenuStateSyncEffectRef.destroy();
    this.windowTitleSyncEffectRef.destroy();
    this.desktopMenuBindings = null;
  }

  /**
   * 説明ドロワーを開閉します。
   */
  protected toggleSettingsDrawer(): void {
    this.configurationDrawerOpen.set(false);
    this.settingsDrawerOpen.update((isOpen) => !isOpen);
  }

  /**
   * 説明ドロワーを閉じます。
   */
  protected closeSettingsDrawer(): void {
    this.settingsDrawerOpen.set(false);
  }

  /**
   * 設定ドロワーを開閉します。
   */
  protected toggleConfigurationDrawer(): void {
    this.settingsDrawerOpen.set(false);
    this.configurationDrawerOpen.update((isOpen) => !isOpen);
  }

  /**
   * 設定ドロワーを閉じます。
   */
  protected closeConfigurationDrawer(): void {
    this.configurationDrawerOpen.set(false);
  }

  /**
   * 使い方ドロワーを明示的に開きます。
   */
  protected openSettingsDrawer(): void {
    this.configurationDrawerOpen.set(false);
    this.settingsDrawerOpen.set(true);
  }

  /**
   * 表示設定ドロワーを明示的に開きます。
   */
  protected openConfigurationDrawer(): void {
    this.settingsDrawerOpen.set(false);
    this.configurationDrawerOpen.set(true);
  }

  /**
   * バージョン情報ダイアログを開きます。
   *
   * デスクトップ版ではネイティブダイアログを優先し、
   * ブラウザ版ではアプリ内ダイアログを表示します。
   */
  protected async openAboutDialog(): Promise<void> {
    if (this.isDesktopApp) {
      await this.desktopIntegrationService.showInfoDialog('バージョン情報', this.buildAboutDialogMessage());
      return;
    }

    this.aboutDialogOpen.set(true);
  }

  /**
   * バージョン情報ダイアログ用の表示文言を組み立てます。
   *
   * @returns ダイアログへ表示する本文
   */
  private buildAboutDialogMessage(): string {
    return [
      'アプリ名: GuanttScope',
      `バージョン: ${this.appVersion}`,
    ].join('\n');
  }

  /**
   * バージョン情報ダイアログを閉じます。
   */
  protected closeAboutDialog(): void {
    this.aboutDialogOpen.set(false);
  }


  /**
   * 右側に表示する各種ドロワーとダイアログをまとめて閉じます。
   */
  private closeRightSidePanels(): void {
    this.closeConfigurationDrawer();
    this.closeSettingsDrawer();
    this.closeAboutDialog();
    this.closeTaskEditDrawer();
    this.closeTaskAddDrawer();
    this.closeSectionAddDrawer();
    this.closeSectionEditDrawer();
  }

  /**
   * デスクトップ版のネイティブメニューを構築します。
   */
  private async initializeDesktopMenu(): Promise<void> {
    if (!this.isDesktopApp) {
      return;
    }

    const separator = async () => PredefinedMenuItem.new({
      item: 'Separator',
      text: 'separator',
    });

    const fileNewItem = await MenuItem.new({
      id: 'file-new',
      text: '新規作成(&N)',
      accelerator: 'Ctrl+N',
      action: () => {
        void this.createNewDocument();
      },
    });
    const fileOpenItem = await MenuItem.new({
      id: 'file-open',
      text: 'ファイルを開く(&O)...',
      accelerator: 'Ctrl+O',
      action: () => {
        void this.openTaskFilesFromDesktop();
      },
    });
    const fileSaveItem = await MenuItem.new({
      id: 'file-save',
      text: '上書き保存(&S)',
      accelerator: 'Ctrl+S',
      action: () => {
        void this.saveCurrentTasksAsDocument();
      },
    });
    const fileSaveAsItem = await MenuItem.new({
      id: 'file-save-as',
      text: '名前を付けて保存(&A)...',
      accelerator: 'Ctrl+Shift+S',
      action: () => {
        void this.saveCurrentTasksAsDocumentAs();
      },
    });
    const fileExportSvgItem = await MenuItem.new({
      id: 'file-export-svg',
      text: 'SVG(&V)...',
      action: () => {
        void this.downloadGanttAsSvg();
      },
    });
    const fileExportSubmenu = await Submenu.new({
      id: 'file-export',
      text: 'エクスポート(&E)',
      items: [
        fileExportSvgItem,
      ],
    });
    const fileExitItem = await MenuItem.new({
      id: 'file-exit',
      text: '終了(&X)',
      accelerator: 'Alt+F4',
      action: () => {
        void this.closeDesktopWindow();
      },
    });
    const fileMenu = await Submenu.new({
      id: 'menu-file',
      text: 'ファイル(&F)',
      items: [
        fileNewItem,
        fileOpenItem,
        fileSaveItem,
        fileSaveAsItem,
        fileExportSubmenu,
        await separator(),
        fileExitItem,
      ],
    });

    const editTaskAddItem = await MenuItem.new({
      id: 'edit-task-add',
      text: 'タスク追加(&T)',
      accelerator: 'Ctrl+I',
      action: () => {
        this.onTaskAddMenuItemClick();
      },
    });
    const editTaskEditItem = await MenuItem.new({
      id: 'edit-task-edit',
      text: 'タスク編集(&E)',
      accelerator: 'Ctrl+E',
      action: () => {
        this.onTaskEditMenuItemClick();
      },
    });
    const editTaskDeleteItem = await MenuItem.new({
      id: 'edit-task-delete',
      text: 'タスク削除(&D)',
      accelerator: 'Ctrl+D',
      action: () => {
        this.onTaskDeleteMenuItemClick();
      },
    });
    const editClipboardImportItem = await MenuItem.new({
      id: 'edit-clipboard-import',
      text: 'クリップボードから読み込み(&P)',
      accelerator: 'Ctrl+Shift+V',
      action: () => {
        void this.importTasksFromClipboard();
      },
    });
    const editClipboardCopyItem = await MenuItem.new({
      id: 'edit-clipboard-copy',
      text: 'クリップボードへコピー(&Y)',
      accelerator: 'Ctrl+Shift+C',
      action: () => {
        void this.copyTasksToClipboard();
      },
    });
    const editMenu = await Submenu.new({
      id: 'menu-edit',
      text: '編集(&E)',
      items: [
        editClipboardImportItem,
        editClipboardCopyItem,
      ],
    });

    const taskMoveUpItem = await MenuItem.new({
      id: 'task-move-up',
      text: '上へ移動(&U)',
      accelerator: 'Alt+Up',
      action: () => {
        this.onTaskMoveUpMenuItemClick();
      },
    });
    const taskMoveDownItem = await MenuItem.new({
      id: 'task-move-down',
      text: '下へ移動(&D)',
      accelerator: 'Alt+Down',
      action: () => {
        this.onTaskMoveDownMenuItemClick();
      },
    });
    const taskIndentItem = await MenuItem.new({
      id: 'task-indent',
      text: '右へ移動（子にする）(&R)',
      accelerator: 'Alt+Right',
      action: () => {
        this.onTaskIndentMenuItemClick();
      },
    });
    const taskOutdentItem = await MenuItem.new({
      id: 'task-outdent',
      text: '左へ移動（親階層へ戻す）(&L)',
      accelerator: 'Alt+Left',
      action: () => {
        this.onTaskOutdentMenuItemClick();
      },
    });
    const taskMenu = await Submenu.new({
      id: 'menu-task',
      text: 'タスク(&T)',
      items: [
        editTaskAddItem,
        editTaskEditItem,
        editTaskDeleteItem,
        await separator(),
        taskMoveUpItem,
        taskMoveDownItem,
        taskIndentItem,
        taskOutdentItem,
      ],
    });

    const viewDetailBarItem = await CheckMenuItem.new({
      id: 'view-detail-bar',
      text: '詳細バー表示(&D)',
      checked: this.showTaskDetailBar(),
      action: () => {
        this.onShowTaskDetailBarChanged(!this.showTaskDetailBar());
      },
    });
    const viewReadonlyItem = await CheckMenuItem.new({
      id: 'view-readonly',
      text: '読み取り専用(&R)',
      checked: this.readonlyMode(),
      action: () => {
        this.onReadonlyChanged(!this.readonlyMode());
      },
    });
    const viewProgressLineItem = await CheckMenuItem.new({
      id: 'view-progress-line',
      text: 'イナズマ線表示(&L)',
      checked: this.showProgressLine(),
      action: () => {
        this.onShowProgressLineChanged(!this.showProgressLine());
      },
    });
    const viewReferenceDateItem = await CheckMenuItem.new({
      id: 'view-reference-date',
      text: '基準日表示(&B)',
      checked: this.showReferenceDateMarker(),
      action: () => {
        this.onShowReferenceDateMarkerChanged(!this.showReferenceDateMarker());
      },
    });
    const viewScrollToReferenceDateItem = await MenuItem.new({
      id: 'view-scroll-reference-date',
      text: '基準日へ移動(&G)',
      accelerator: 'F6',
      action: () => {
        this.scrollToReferenceDate();
      },
    });
    const viewPresetOpenItem = await MenuItem.new({
      id: 'view-preset-open',
      text: 'ファイルを開く(&O)...',
      action: () => {
        void this.openViewPresetFileFromDesktop();
      },
    });
    const viewPresetSaveItem = await MenuItem.new({
      id: 'view-preset-save',
      text: 'ファイルへ保存(&S)...',
      action: () => {
        void this.downloadViewPresetsAsJson();
      },
    });
    const viewPresetSubmenu = await Submenu.new({
      id: 'view-preset-submenu',
      text: '表示プリセット(&P)',
      items: [viewPresetOpenItem, viewPresetSaveItem],
    });
    const viewDisplaySettingsSubmenu = await Submenu.new({
      id: 'view-display-settings-submenu',
      text: '表示設定(&C)',
      items: [
        viewPresetSubmenu,
        await separator(),
        await MenuItem.new({
          id: 'view-display-settings-open',
          text: '設定パネルを開く(&O)',
          accelerator: 'Ctrl+,',
          action: () => {
            this.openConfigurationDrawer();
          },
        }),
      ],
    });
    const viewMenu = await Submenu.new({
      id: 'menu-view',
      text: '表示(&V)',
      items: [
        viewDetailBarItem,
        viewReadonlyItem,
        viewProgressLineItem,
        viewReferenceDateItem,
        viewScrollToReferenceDateItem,
        viewDisplaySettingsSubmenu,
      ],
    });

    const helpUsageItem = await MenuItem.new({
      id: 'help-usage',
      text: '使い方(&U)',
      accelerator: 'F1',
      action: () => {
        this.openSettingsDrawer();
      },
    });
    const helpSampleItem = await MenuItem.new({
      id: 'help-sample',
      text: 'サンプルを読み込む(&S)',
      action: () => {
        void this.loadSample();
      },
    });
    const helpAboutItem = await MenuItem.new({
      id: 'help-about',
      text: 'バージョン情報(&A)',
      action: () => {
        void this.openAboutDialog();
      },
    });
    const helpMenu = await Submenu.new({
      id: 'menu-help',
      text: 'ヘルプ(&H)',
      items: [
        helpUsageItem,
        helpSampleItem,
        await separator(),
        helpAboutItem,
      ],
    });

    const menu = await Menu.new({
      items: [fileMenu, editMenu, taskMenu, viewMenu, helpMenu],
    });
    await menu.setAsAppMenu();

    this.desktopMenuBindings = {
      menu,
      fileSaveItem,
      fileSaveAsItem,
      fileExportSvgItem,
      editTaskAddItem,
      editTaskEditItem,
      editTaskDeleteItem,
      editClipboardImportItem,
      editClipboardCopyItem,
      taskMoveUpItem,
      taskMoveDownItem,
      taskIndentItem,
      taskOutdentItem,
      viewDetailBarItem,
      viewReadonlyItem,
      viewProgressLineItem,
      viewReferenceDateItem,
      viewScrollToReferenceDateItem,
    };

    await this.syncDesktopMenuState();
  }

  /**
   * 画面状態に合わせてデスクトップ版メニューの有効状態とチェック状態を同期します。
   *
   * @param state 任意の状態スナップショット
   */
  private async syncDesktopMenuState(
    state: {
      readonly hasTasks: boolean;
      readonly hasSelectedTask: boolean;
      readonly hasCurrentTaskDocumentPath: boolean;
      readonly showDetailBar: boolean;
      readonly readonlyMode: boolean;
      readonly showProgressLine: boolean;
      readonly showReferenceDate: boolean;
    } | null = null,
  ): Promise<void> {
    if (!this.desktopMenuBindings) {
      return;
    }

    const nextState = state ?? {
      hasTasks: this.hasTasks(),
      hasSelectedTask: this.hasSelectedTask(),
      hasCurrentTaskDocumentPath: this.hasCurrentTaskDocumentPath(),
      showDetailBar: this.showTaskDetailBar(),
      readonlyMode: this.readonlyMode(),
      showProgressLine: this.showProgressLine(),
      showReferenceDate: this.showReferenceDateMarker(),
    };

    await Promise.all([
      this.desktopMenuBindings.fileSaveItem.setEnabled(nextState.hasTasks),
      this.desktopMenuBindings.fileSaveAsItem.setEnabled(nextState.hasTasks),
      this.desktopMenuBindings.fileExportSvgItem.setEnabled(nextState.hasTasks),
      this.desktopMenuBindings.editTaskAddItem.setEnabled(true),
      this.desktopMenuBindings.editTaskEditItem.setEnabled(nextState.hasSelectedTask),
      this.desktopMenuBindings.editTaskDeleteItem.setEnabled(nextState.hasSelectedTask),
      this.desktopMenuBindings.editClipboardImportItem.setEnabled(true),
      this.desktopMenuBindings.editClipboardCopyItem.setEnabled(nextState.hasTasks),
      this.desktopMenuBindings.taskMoveUpItem.setEnabled(nextState.hasSelectedTask),
      this.desktopMenuBindings.taskMoveDownItem.setEnabled(nextState.hasSelectedTask),
      this.desktopMenuBindings.taskIndentItem.setEnabled(nextState.hasSelectedTask),
      this.desktopMenuBindings.taskOutdentItem.setEnabled(nextState.hasSelectedTask),
      this.desktopMenuBindings.viewScrollToReferenceDateItem.setEnabled(nextState.hasTasks),
      this.desktopMenuBindings.viewDetailBarItem.setChecked(nextState.showDetailBar),
      this.desktopMenuBindings.viewReadonlyItem.setChecked(nextState.readonlyMode),
      this.desktopMenuBindings.viewProgressLineItem.setChecked(nextState.showProgressLine),
      this.desktopMenuBindings.viewReferenceDateItem.setChecked(nextState.showReferenceDate),
    ]);
  }

  /**
   * デスクトップ版のメインウィンドウを閉じます。
   */
  private async closeDesktopWindow(): Promise<void> {
    if (!this.isDesktopApp) {
      return;
    }

    await getCurrentWindow().close();
  }

/**
 * 表示プリセット ファイルを選択した際の処理です。
 *
 * @param event ファイル選択イベント
 */
protected async onViewPresetFileSelected(event: Event): Promise<void> {
  const inputElement = event.target as HTMLInputElement | null;
  const file = inputElement?.files?.item(0) ?? null;

  // ファイル未選択なら何もしません。
  if (!file) {
    return;
  }

  try {
    await this.importViewPresetFile(file);
  } finally {
    // 同じファイルを再選択できるよう、input の値を毎回クリアします。
    if (inputElement) {
      inputElement.value = '';
    }
  }
}

/**
 * Tauri 版で表示プリセット ファイル選択ボタンを押下した際の処理です。
 */
protected async openViewPresetFileFromDesktop(): Promise<void> {
  const file = await this.desktopIntegrationService.openViewPresetFile();

  // キャンセル時は何もしません。
  if (!file) {
    return;
  }

  await this.importViewPresetFile(file);
}

/**
 * 指定された表示プリセット ファイルを読み込みます。
 *
 * @param file 読み込む表示プリセット ファイル
 */
private async importViewPresetFile(file: File): Promise<void> {
  try {
    // ファイルのテキストを読み込み、表示プリセット定義として正規化します。
    const fileText = await file.text();
    const normalizedResult = this.normalizeViewPresetFileDefinition(fileText);
    const selectedPresetId = this.resolveDefaultViewPresetId(normalizedResult.file.defaultPresetId, normalizedResult.file.presets);
    const loadedPresets = [...normalizedResult.file.presets];
    const selectedPreset = loadedPresets.find((preset: ViewPresetDefinition) => preset.id === selectedPresetId) ?? (loadedPresets[0] ?? null);

    // 外部ファイルを読み込んだ後は、組み込みプリセットを残さず、読み込んだ一覧へ置き換えます。
    this.viewPresetDefinitions.set(loadedPresets);
    this.selectedViewPresetId.set(selectedPreset?.id ?? '');
    this.viewPresetFileName.set(file.name);
    this.viewPresetDraftName.set(selectedPreset?.name ?? '');
    this.viewPresetMessages.set(normalizedResult.messages);

    // 既定プリセットが存在する場合は、その設定を即時反映します。
    if (selectedPreset) {
      this.applyViewPresetDefinition(selectedPreset);
    }
  } catch (error) {
    const message = error instanceof Error ? error.message : '表示プリセット ファイルの読み込みに失敗しました。';
    this.viewPresetMessages.set([message]);
  }
}


  /**
   * Excel から読み込んだ表示プリセットシートを画面へ適用します。
   *
   * @param sources 表示プリセットシート一覧
   */
  private applyImportedViewPresetSheets(sources: readonly ImportedViewPresetSheetSource[]): void {
    if (sources.length === 0) {
      return;
    }

    const selectedSource = sources[sources.length - 1] ?? null;

    if (!selectedSource) {
      return;
    }

    try {
      const normalizedResult = this.normalizeViewPresetSheetDefinition(selectedSource.rows);
      const selectedPresetId = this.resolveDefaultViewPresetId(normalizedResult.file.defaultPresetId, normalizedResult.file.presets);
      const loadedPresets = [...normalizedResult.file.presets];
      const selectedPreset = loadedPresets.find((preset: ViewPresetDefinition) => preset.id === selectedPresetId) ?? (loadedPresets[0] ?? null);
      const messages = [...normalizedResult.messages];

      if (sources.length > 1) {
        messages.unshift('複数の表示プリセットシートが指定されたため、最後に選択したシートを適用しました。');
      }

      this.viewPresetDefinitions.set(loadedPresets);
      this.selectedViewPresetId.set(selectedPreset?.id ?? '');
      this.viewPresetFileName.set(selectedSource.sourceName);
      this.viewPresetDraftName.set(selectedPreset?.name ?? '');
      this.viewPresetMessages.set(messages);

      if (selectedPreset) {
        this.applyViewPresetDefinition(selectedPreset);
      }
    } catch (error) {
      const message = error instanceof Error ? error.message : '表示プリセットシートの読み込みに失敗しました。';
      this.viewPresetMessages.set([message]);
    }
  }

  /**
   * 表示プリセット選択時の処理です。
   *
   * @param presetId 適用するプリセット ID
   */
  protected onSelectedViewPresetIdChanged(presetId: string): void {
    const normalizedPresetId = presetId?.trim() ?? '';
    const selectedPreset = this.viewPresetDefinitions().find((preset: ViewPresetDefinition) => preset.id === normalizedPresetId) ?? null;

    this.selectedViewPresetId.set(normalizedPresetId);

    // 対象プリセットが見つからない場合は、そのまま終了します。
    if (!selectedPreset) {
      return;
    }

    // 選択した表示プリセットを画面へ反映します。
    this.viewPresetDraftName.set(selectedPreset.name);
    this.applyViewPresetDefinition(selectedPreset);
  }

  /**
   * 新規保存時に使用する表示プリセット名を更新します。
   *
   * @param value 入力値
   */
  protected onViewPresetDraftNameChanged(value: string): void {
    this.viewPresetDraftName.set(value?.toString().trimStart() ?? '');
  }

  /**
   * 現在の画面設定を新しい表示プリセットとして保存します。
   */
  protected saveCurrentSettingsAsNewViewPreset(): void {
    const presetName = this.viewPresetDraftName().trim();

    // 表示名未入力では保存できません。
    if (!presetName) {
      this.viewPresetMessages.set(['新しいプリセット名を入力してください。']);
      return;
    }

    // 同名プリセットが存在する場合は追加できません。
    if (this.hasOtherViewPresetWithSameName(presetName)) {
      this.viewPresetMessages.set([`プリセット名「${presetName}」は既に使われているため追加できません。`]);
      return;
    }

    const currentPresets = this.viewPresetDefinitions();
    const usedPresetIds = new Set<string>(currentPresets.map((preset: ViewPresetDefinition) => preset.id));
    const basePresetId = this.toViewPresetId(presetName);
    const uniquePresetId = this.ensureUniqueViewPresetId(basePresetId, usedPresetIds);
    const nextPreset: ViewPresetDefinition = {
      id: uniquePresetId,
      name: presetName,
      settings: this.createCurrentViewPresetSettings(),
    };

    // 新しいプリセットを末尾へ追加し、選択状態も更新します。
    this.viewPresetDefinitions.set([...currentPresets, nextPreset]);
    this.selectedViewPresetId.set(nextPreset.id);
    this.viewPresetMessages.set([`表示プリセット「${nextPreset.name}」を追加しました。`]);
  }

  /**
   * 選択中の表示プリセットを現在の画面設定で上書きします。
   */
  protected overwriteSelectedViewPresetWithCurrentSettings(): void {
    const selectedPresetId = this.selectedViewPresetId().trim();

    // 選択中プリセットがない場合は上書きできません。
    if (!selectedPresetId) {
      this.viewPresetMessages.set(['更新するプリセットを選択してください。']);
      return;
    }

    const currentPresets = this.viewPresetDefinitions();
    const selectedPreset = currentPresets.find((preset: ViewPresetDefinition) => preset.id === selectedPresetId) ?? null;

    // 対象プリセットが存在しない場合は処理を中断します。
    if (!selectedPreset) {
      this.viewPresetMessages.set(['更新するプリセットが見つかりません。']);
      return;
    }

    const nextPresetName = this.viewPresetDraftName().trim() || selectedPreset.name;

    // 他プリセットと同名になる名前変更は受け付けません。
    if (this.hasOtherViewPresetWithSameName(nextPresetName, selectedPresetId)) {
      this.viewPresetMessages.set([`プリセット名「${nextPresetName}」は既に使われているため更新できません。`]);
      return;
    }

    const overwrittenPresets = currentPresets.map((preset: ViewPresetDefinition) => {
      // 選択中プリセットだけ現在設定へ差し替えます。
      if (preset.id !== selectedPresetId) {
        return preset;
      }

      return {
        ...preset,
        name: nextPresetName,
        settings: this.createCurrentViewPresetSettings(),
      };
    });

    this.viewPresetDefinitions.set(overwrittenPresets);
    this.viewPresetMessages.set([`表示プリセット「${nextPresetName}」を更新しました。`]);
  }

  /**
   * 選択中の表示プリセットを削除します。
   *
   * プリセットが 1 件しかない場合は削除できません。
   */
  protected deleteSelectedViewPreset(): void {
    const selectedPresetId = this.selectedViewPresetId().trim();
    const currentPresets = this.viewPresetDefinitions();

    // プリセットが 1 件しかない場合は削除できません。
    if (currentPresets.length <= 1) {
      this.viewPresetMessages.set(['表示プリセットが 1 件だけのため削除できません。']);
      return;
    }

    // 選択中プリセットがない場合は削除できません。
    if (!selectedPresetId) {
      this.viewPresetMessages.set(['削除するプリセットを選択してください。']);
      return;
    }

    const selectedPresetIndex = currentPresets.findIndex((preset: ViewPresetDefinition) => preset.id === selectedPresetId);

    // 対象プリセットが見つからない場合は処理を中断します。
    if (selectedPresetIndex < 0) {
      this.viewPresetMessages.set(['削除するプリセットが見つかりません。']);
      return;
    }

    const selectedPreset = currentPresets[selectedPresetIndex];
    const nextPresets = currentPresets.filter((preset: ViewPresetDefinition) => preset.id !== selectedPresetId);
    const fallbackPreset = nextPresets[Math.min(selectedPresetIndex, nextPresets.length - 1)] ?? nextPresets[0] ?? null;

    // 一覧から削除し、次に選ぶプリセットへ切り替えます。
    this.viewPresetDefinitions.set(nextPresets);
    this.selectedViewPresetId.set(fallbackPreset?.id ?? '');
    this.viewPresetDraftName.set(fallbackPreset?.name ?? '');
    this.viewPresetMessages.set([`表示プリセット「${selectedPreset.name}」を削除しました。`]);

    // 削除後に残ったプリセットを画面へ反映します。
    if (fallbackPreset) {
      this.applyViewPresetDefinition(fallbackPreset);
    }
  }

  /**
   * 現在保持している表示プリセット JSON をダウンロードします。
   */
  protected async downloadViewPresetsAsJson(): Promise<void> {
    const exportDefinition = this.buildViewPresetExportDefinition();
    const jsonText = `${JSON.stringify(exportDefinition, null, 2)}
`;
    const saved = await this.desktopIntegrationService.saveTextFile(
      this.buildViewPresetFileName(),
      jsonText,
      {
        mimeType: 'application/json;charset=utf-8',
        filters: [
          {
            name: 'JSON',
            extensions: ['json'],
          },
        ],
      },
    );

    if (saved) {
      this.viewPresetMessages.set(['表示プリセットをダウンロードしました。']);
    }
  }

  /**
   * 行編集ドロワーを開きます。
   */
  protected openTaskEditDrawer(): void {
    const task = this.selectedTask();

    // 選択中タスクがない場合は開けません。
    if (!task) {
      return;
    }

    this.closeTaskSectionActionMenu();

    // 他の追加ドロワーが開いている場合は閉じます。
    this.sectionAddDrawerOpen.set(false);
    this.sectionAddErrorMessages.set([]);
    this.sectionEditDrawerOpen.set(false);
    this.sectionEditErrorMessages.set([]);
    this.taskAddDrawerOpen.set(false);
    this.taskAddErrorMessages.set([]);

    // 現在のタスク内容をフォームへ反映します。
    this.taskEditFormValue.set({
      project: this.getRootTaskName(task),
      taskId: this.toOriginalTaskId(task.id),
      dependencies: this.getDependentTaskDisplayIds(task).join(','),
      taskType: this.normalizeTaskType(task.type),
      name: task.name,
      start: task.start,
      end: task.end,
      progress: task.progress,
      effort: task.effort == null ? '' : `${task.effort}`,
      assignee: task.assignee ?? '',
      parentTaskId: task.parentId ? this.toOriginalTaskId(task.parentId) : '',
      sortOrder: task.sortOrder == null ? '' : `${task.sortOrder}`,
      note: task.note ?? '',
      customClass: this.normalizeDisplayClassSelectionValue(task.custom_class),
    });
    this.taskEditErrorMessages.set([]);
    this.taskEditDrawerOpen.set(true);
  }

  /**
   * 行編集ドロワーを閉じます。
   */
  protected closeTaskEditDrawer(): void {
    this.taskEditDrawerOpen.set(false);
    this.taskEditErrorMessages.set([]);
  }

  /**
   * 行編集ドロワーの入力値を更新します。
   *
   * @param partialValues 更新したい項目
   */
  protected updateTaskEditFormValue(partialValues: Partial<TaskEditFormValue>): void {
    this.taskEditFormValue.update((currentValue) => {
      const mergedValue: TaskEditFormValue = {
        ...currentValue,
        ...partialValues,
      };
      const normalizedParentTaskId = Object.prototype.hasOwnProperty.call(partialValues, 'parentTaskId')
        ? (partialValues.parentTaskId ?? '').trim()
        : mergedValue.parentTaskId;
      const normalizedTaskType = this.normalizeTaskType(mergedValue.taskType);
      const shouldSyncEndDate = normalizedTaskType === 'milestone'
        && (Object.prototype.hasOwnProperty.call(partialValues, 'taskType')
          || Object.prototype.hasOwnProperty.call(partialValues, 'start'));

      return {
        ...mergedValue,
        taskType: normalizedTaskType,
        parentTaskId: normalizedParentTaskId,
        end: shouldSyncEndDate ? mergedValue.start : mergedValue.end,
      };
    });
  }

  /**
   * セクション・タスク操作メニューの開閉を切り替えます。
   *
   * @param event クリックイベント
   */
  protected toggleTaskSectionActionMenu(event: MouseEvent): void {
    // 画面全体クリックの閉じ処理へ伝播しないよう停止します。
    event.stopPropagation();
    this.taskSectionActionMenuOpen.update((currentValue) => !currentValue);
  }

  /**
   * セクション・タスク操作メニューを閉じます。
   */
  protected closeTaskSectionActionMenu(): void {
    this.taskSectionActionMenuOpen.set(false);
  }

  /**
   * セクション追加メニューを実行します。
   */
  protected onSectionAddMenuItemClick(): void {
    this.closeTaskSectionActionMenu();
    this.openSectionAddDrawer();
  }

  /**
   * セクション編集メニューを実行します。
   */
  protected onSectionEditMenuItemClick(): void {
    this.closeTaskSectionActionMenu();
    this.openSectionEditDrawer();
  }

  /**
   * タスク追加メニューを実行します。
   */
  protected onTaskAddMenuItemClick(): void {
    this.closeTaskSectionActionMenu();
    this.openTaskAddDrawer(undefined, 'task');
  }

  /**
   * マイルストーン追加メニューを実行します。
   */
  protected onMilestoneAddMenuItemClick(): void {
    this.closeTaskSectionActionMenu();
    this.openTaskAddDrawer(undefined, 'milestone');
  }

  /**
   * タスク編集メニューを実行します。
   */
  protected onTaskEditMenuItemClick(): void {
    this.closeTaskSectionActionMenu();
    this.openTaskEditDrawer();
  }

  /**
   * タスク削除メニューを実行します。
   */
  protected onTaskDeleteMenuItemClick(): void {
    this.closeTaskSectionActionMenu();
    this.deleteSelectedTask();
  }

  /**
   * タスクメニューから選択中タスクを 1 つ上へ移動します。
   */
  protected onTaskMoveUpMenuItemClick(): void {
    this.closeTaskSectionActionMenu();
    this.moveSelectedTaskUp();
  }

  /**
   * タスクメニューから選択中タスクを 1 つ下へ移動します。
   */
  protected onTaskMoveDownMenuItemClick(): void {
    this.closeTaskSectionActionMenu();
    this.moveSelectedTaskDown();
  }

  /**
   * タスクメニューから選択中タスクを 1 段右へ移動します。
   */
  protected onTaskIndentMenuItemClick(): void {
    this.closeTaskSectionActionMenu();
    this.indentSelectedTaskToPreviousTask();
  }

  /**
   * タスクメニューから選択中タスクを 1 段左へ移動します。
   */
  protected onTaskOutdentMenuItemClick(): void {
    this.closeTaskSectionActionMenu();
    this.outdentSelectedTaskToPreviousTaskLevel();
  }

  /**
   * セクション削除メニューを実行します。
   */
  protected onSectionDeleteMenuItemClick(): void {
    this.closeTaskSectionActionMenu();
    this.deleteSelectedSection();
  }

  /**
   * ドキュメント全体のクリック時に、メニュー外であれば操作メニューを閉じます。
   *
   * @param event クリックイベント
   */
  /**
   * 右クリック時の既定コンテキストメニューを抑止します。
   *
   * @param event マウスイベント
   */
  @HostListener('document:contextmenu', ['$event'])
  protected handleDocumentContextmenu(event: MouseEvent): void {
    event.preventDefault();
  }

  @HostListener('document:click', ['$event'])
  protected handleDocumentClick(event: MouseEvent): void {
    if (!this.taskSectionActionMenuOpen()) {
      return;
    }

    const actionMenuRootElement = this.taskSectionActionMenuRoot?.nativeElement;

    if (!actionMenuRootElement) {
      this.closeTaskSectionActionMenu();
      return;
    }

    if (event.target instanceof Node && actionMenuRootElement.contains(event.target)) {
      return;
    }

    this.closeTaskSectionActionMenu();
  }

  /**
   * 左側タスクペインのリサイズ中にマウス移動へ追従します。
   *
   * @param event マウスイベント
   */
  @HostListener('document:mousemove', ['$event'])
  protected handleDocumentMousemove(event: MouseEvent): void {
    if (!this.sectionPaneResizing()) {
      return;
    }

    event.preventDefault();
    this.updateSectionPaneWidthByPointer(event.clientX);
  }

  /**
   * 左側タスクペインのリサイズをマウスボタン解放で終了します。
   */
  @HostListener('document:mouseup')
  protected handleDocumentMouseup(): void {
    this.finishSectionPaneResize();
  }

  /**
   * Escape キー押下時に、開いているメニュー・ドロワー・ダイアログを閉じます。
   */
  @HostListener('document:keydown.escape')
  protected handleEscapeKeyDown(): void {
    this.closeTaskSectionActionMenu();
    this.closeRightSidePanels();

    if (this.excelSheetSelectionDialogOpen()) {
      this.cancelExcelSheetSelection();
    }
  }

  /**
   * デスクトップ版でネイティブメニューのショートカットが反応しない環境向けに、
   * 主要ショートカットを画面側でも補完します。
   *
   * Tauri のネイティブメニュー上にはショートカット表示を残しつつ、
   * WebView 側でキー入力を捕捉して同等の処理を実行します。
   *
   * @param event キーボードイベント
   */
  @HostListener('document:keydown', ['$event'])
  protected handleDesktopShortcutKeydown(event: KeyboardEvent): void {
    if (event.defaultPrevented || event.isComposing) {
      return;
    }

    const isEditableContext = this.isDesktopShortcutEditableContext(event.target);

    // 選択中タスクがある場合は F2 で左ペインの名称インライン編集へ入れるようにします。
    if (!event.ctrlKey && !event.metaKey && !event.altKey && !event.shiftKey && event.key === 'F2') {
      if (!isEditableContext && this.selectedTask() && !this.inlineTaskNameEditMode()) {
        event.preventDefault();
        this.startInlineTaskNameEdit();
      }
      return;
    }

    if (!this.isDesktopApp) {
      return;
    }

    const key = event.key.toLowerCase();
    const hasCtrlOrMeta = event.ctrlKey || event.metaKey;

    // テキスト編集中は、編集操作と衝突しやすいショートカットを無効化します。
    if (
      isEditableContext
      && (
        (hasCtrlOrMeta && !event.altKey && !event.shiftKey && (key === 'd' || key === 'e' || key === 'i'))
        || (hasCtrlOrMeta && !event.altKey && event.shiftKey && key === 'v')
        || (!hasCtrlOrMeta && !event.shiftKey && event.key.startsWith('Arrow'))
      )
    ) {
      return;
    }

    if (!hasCtrlOrMeta && !event.altKey && !event.shiftKey && event.key === 'ArrowUp') {
      event.preventDefault();
      this.selectPreviousVisibleTask();
      return;
    }

    if (!hasCtrlOrMeta && !event.altKey && !event.shiftKey && event.key === 'ArrowDown') {
      event.preventDefault();
      this.selectNextVisibleTask();
      return;
    }

    if (!hasCtrlOrMeta && event.altKey && !event.shiftKey && event.key === 'ArrowUp') {
      event.preventDefault();
      this.moveSelectedTaskUp();
      return;
    }

    if (!hasCtrlOrMeta && event.altKey && !event.shiftKey && event.key === 'ArrowDown') {
      event.preventDefault();
      this.moveSelectedTaskDown();
      return;
    }

    if (!hasCtrlOrMeta && event.altKey && !event.shiftKey && event.key === 'ArrowRight') {
      event.preventDefault();
      this.indentSelectedTaskToPreviousTask();
      return;
    }

    if (!hasCtrlOrMeta && event.altKey && !event.shiftKey && event.key === 'ArrowLeft') {
      event.preventDefault();
      this.outdentSelectedTaskToPreviousTaskLevel();
      return;
    }

    if (hasCtrlOrMeta && !event.altKey && !event.shiftKey && key === 'n') {
      event.preventDefault();
      void this.createNewDocument();
      return;
    }

    if (hasCtrlOrMeta && !event.altKey && !event.shiftKey && key === 'o') {
      event.preventDefault();
      void this.openTaskFilesFromDesktop();
      return;
    }

    if (hasCtrlOrMeta && !event.altKey && !event.shiftKey && key === 's') {
      event.preventDefault();
      void this.saveCurrentTasksAsDocument();
      return;
    }

    if (hasCtrlOrMeta && !event.altKey && event.shiftKey && key === 's') {
      event.preventDefault();
      void this.saveCurrentTasksAsDocumentAs();
      return;
    }

    if (hasCtrlOrMeta && !event.altKey && event.shiftKey && key === 'c') {
      event.preventDefault();
      void this.copyTasksToClipboard();
      return;
    }

    if (hasCtrlOrMeta && !event.altKey && event.shiftKey && key === 'v') {
      event.preventDefault();
      void this.importTasksFromClipboard();
      return;
    }

    if (hasCtrlOrMeta && !event.altKey && !event.shiftKey && key === 'e') {
      event.preventDefault();
      this.onTaskEditMenuItemClick();
      return;
    }

    if (hasCtrlOrMeta && !event.altKey && !event.shiftKey && (event.code === 'Comma' || event.key === ',')) {
      event.preventDefault();
      this.openConfigurationDrawer();
      return;
    }

    if (hasCtrlOrMeta && !event.altKey && !event.shiftKey && key === 'i') {
      event.preventDefault();
      this.onTaskAddMenuItemClick();
      return;
    }

    if (hasCtrlOrMeta && !event.altKey && !event.shiftKey && key === 'd') {
      event.preventDefault();
      this.onTaskDeleteMenuItemClick();
      return;
    }

    if (!hasCtrlOrMeta && !event.altKey && !event.shiftKey && event.key === 'F1') {
      event.preventDefault();
      this.openSettingsDrawer();
      return;
    }

    if (!hasCtrlOrMeta && !event.altKey && !event.shiftKey && event.key === 'F6') {
      event.preventDefault();
      this.scrollToReferenceDate();
    }
  }

  /**
   * キーイベント発火元がテキスト編集系の要素かどうかを判定します。
   *
   * @param eventTarget イベント発火元
   * @returns テキスト編集系要素の場合は true
   */
  private isDesktopShortcutEditableContext(eventTarget: EventTarget | null): boolean {
    const element = eventTarget instanceof HTMLElement ? eventTarget : null;

    if (!element) {
      return false;
    }

    if (element.isContentEditable) {
      return true;
    }

    const tagName = element.tagName.toLowerCase();
    return tagName === 'input' || tagName === 'textarea' || tagName === 'select';
  }

  /**
   * 表示中タスクの選択行を 1 つ上へ移動します。
   */
  private moveSelectedTaskUp(): void {
    this.moveSelectedTaskWithinSameParent(-1);
  }

  /**
   * 表示中タスクの選択行を 1 つ下へ移動します。
   */
  private moveSelectedTaskDown(): void {
    this.moveSelectedTaskWithinSameParent(1);
  }

  /**
   * 選択中タスクを同一親配下で上下移動します。
   *
   * @param direction 上方向は -1、下方向は 1
   */
  private moveSelectedTaskWithinSameParent(direction: -1 | 1): void {
    const selectedTask = this.selectedTask();

    if (!selectedTask || !this.isEditableTask(selectedTask)) {
      return;
    }

    const normalizedParentId = selectedTask.parentId?.trim() ?? '';
    const siblingTasks = this.tasks()
      .filter((task) => this.isEditableTask(task) && ((task.parentId?.trim() ?? '') === normalizedParentId))
      .sort((leftTask, rightTask) => this.compareTaskSortOrder(leftTask, rightTask));
    const selectedIndex = siblingTasks.findIndex((task) => task.id === selectedTask.id);
    const targetIndex = selectedIndex + direction;

    if (selectedIndex < 0 || targetIndex < 0 || targetIndex >= siblingTasks.length) {
      return;
    }

    const reorderedSiblings = [...siblingTasks];
    const temporaryTask = reorderedSiblings[selectedIndex];
    const swapTargetTask = reorderedSiblings[targetIndex];

    if (!temporaryTask || !swapTargetTask) {
      return;
    }

    reorderedSiblings[selectedIndex] = swapTargetTask;
    reorderedSiblings[targetIndex] = temporaryTask;

    this.applySiblingSortOrderUpdate(reorderedSiblings, selectedTask.id);
  }

  /**
   * 選択中タスクの階層を 1 段下げ、直前の表示行を親タスクに設定します。
   */
  private indentSelectedTaskToPreviousTask(): void {
    const selectedTask = this.selectedTask();
    const previousVisibleTask = this.findPreviousVisibleEditableTask();

    if (!selectedTask || !previousVisibleTask || !this.isEditableTask(selectedTask)) {
      return;
    }

    if (this.isMilestoneTask(previousVisibleTask)) {
      return;
    }

    const nextProjectName = previousVisibleTask.project?.trim() || this.getRootTaskName(previousVisibleTask);
    const siblingTasks = this.tasks()
      .filter((task) => (
        this.isEditableTask(task)
        && task.id !== selectedTask.id
        && (task.project?.trim() || '') === nextProjectName
        && (task.parentId ?? '') === previousVisibleTask.id
      ))
      .sort((leftTask, rightTask) => this.compareTaskSortOrder(leftTask, rightTask));

    this.applyTaskHierarchyMove(selectedTask, previousVisibleTask.id, nextProjectName, siblingTasks.length);
  }

  /**
   * 選択中タスクの階層を 1 段上げ、現在の親タスクと同じ階層へ移動します。
   */
  private outdentSelectedTaskToPreviousTaskLevel(): void {
    const selectedTask = this.selectedTask();
    const currentParentTask = selectedTask?.parentId
      ? this.tasks().find((task) => this.isEditableTask(task) && task.id === selectedTask.parentId) ?? null
      : null;

    if (!selectedTask || !currentParentTask || !this.isEditableTask(selectedTask)) {
      return;
    }

    const nextParentTaskId = currentParentTask.parentId?.trim() || undefined;
    const nextProjectName = selectedTask.project?.trim()
      || currentParentTask.project?.trim()
      || this.getRootTaskName(currentParentTask);
    const siblingTasks = this.tasks()
      .filter((task) => (
        this.isEditableTask(task)
        && task.id !== selectedTask.id
        && (task.project?.trim() || '') === nextProjectName
        && (task.parentId ?? '') === (nextParentTaskId ?? '')
      ))
      .sort((leftTask, rightTask) => this.compareTaskSortOrder(leftTask, rightTask));
    const currentParentIndex = siblingTasks.findIndex((task) => task.id === currentParentTask.id);
    const insertIndex = currentParentIndex < 0 ? siblingTasks.length : currentParentIndex + 1;

    this.applyTaskHierarchyMove(selectedTask, nextParentTaskId, nextProjectName, insertIndex);
  }

  /**
   * 現在表示中の編集対象タスク一覧を画面表示順で返します。
   *
   * @returns 表示順のタスク一覧
   */
  private getVisibleEditableTasksInDisplayOrder(): readonly GuanttScopeTask[] {
    return this.visibleChartTasks().filter((task) => this.isEditableTask(task));
  }

  /**
   * 現在選択されているタスクの 1 つ上に表示されている編集対象タスクを返します。
   *
   * @returns 直前の表示タスク。存在しない場合は null
   */
  private findPreviousVisibleEditableTask(): GuanttScopeTask | null {
    const selectedTask = this.selectedTask();

    if (!selectedTask) {
      return null;
    }

    const visibleTasks = this.getVisibleEditableTasksInDisplayOrder();
    const selectedIndex = visibleTasks.findIndex((task) => task.id === selectedTask.id);

    if (selectedIndex <= 0) {
      return null;
    }

    return visibleTasks[selectedIndex - 1] ?? null;
  }


  /**
   * 表示中タスクの選択行を 1 つ上へ移動します。
   */
  private selectPreviousVisibleTask(): void {
    const selectedTask = this.selectedTask();

    if (!selectedTask) {
      return;
    }

    const visibleTasks = this.getVisibleEditableTasksInDisplayOrder();
    const selectedIndex = visibleTasks.findIndex((task) => task.id === selectedTask.id);

    if (selectedIndex <= 0) {
      return;
    }

    const previousTask = visibleTasks[selectedIndex - 1] ?? null;

    if (!previousTask) {
      return;
    }

    this.selectTaskRow(previousTask.id);
  }

  /**
   * 表示中タスクの選択行を 1 つ下へ移動します。
   */
  private selectNextVisibleTask(): void {
    const selectedTask = this.selectedTask();

    if (!selectedTask) {
      return;
    }

    const visibleTasks = this.getVisibleEditableTasksInDisplayOrder();
    const selectedIndex = visibleTasks.findIndex((task) => task.id === selectedTask.id);

    if (selectedIndex < 0 || selectedIndex >= visibleTasks.length - 1) {
      return;
    }

    const nextTask = visibleTasks[selectedIndex + 1] ?? null;

    if (!nextTask) {
      return;
    }

    this.selectTaskRow(nextTask.id);
  }

  /**
   * 選択中タスクを別階層へ移動し、兄弟タスクの表示順も再採番します。
   *
   * @param selectedTask 移動対象タスク
   * @param nextParentTaskId 移動後の親タスク ID
   * @param nextProjectName 移動後の所属グループ名
   * @param insertIndex 移動先兄弟一覧内の挿入位置
   */
  private applyTaskHierarchyMove(
    selectedTask: GuanttScopeTask,
    nextParentTaskId: string | undefined,
    nextProjectName: string,
    insertIndex: number,
  ): void {
    const descendantTaskIds = this.collectDescendantTaskIds(selectedTask.id);
    const siblingTasks = this.tasks()
      .filter((task) => (
        this.isEditableTask(task)
        && task.id !== selectedTask.id
        && (task.project?.trim() || '') === nextProjectName
        && (task.parentId ?? '') === (nextParentTaskId ?? '')
      ))
      .sort((leftTask, rightTask) => this.compareTaskSortOrder(leftTask, rightTask));
    const boundedInsertIndex = Math.max(0, Math.min(insertIndex, siblingTasks.length));
    const reorderedSiblings = [...siblingTasks];
    reorderedSiblings.splice(boundedInsertIndex, 0, selectedTask);
    const nextSortOrderMap = new Map<string, number>(
      reorderedSiblings.map((task, index) => [task.id, (index + 1) * 10] as const),
    );

    this.updateTasksState((currentTasks) => currentTasks.map((task) => {
      if (task.id === selectedTask.id) {
        return {
          ...task,
          parentId: nextParentTaskId,
          project: nextProjectName,
          sortOrder: nextSortOrderMap.get(task.id) ?? task.sortOrder,
        };
      }

      if (descendantTaskIds.has(task.id)) {
        return {
          ...task,
          project: nextProjectName,
        };
      }

      const nextSortOrder = nextSortOrderMap.get(task.id);

      if (nextSortOrder === undefined) {
        return task;
      }

      return {
        ...task,
        sortOrder: nextSortOrder,
      };
    }));

    this.renderGantt();
    this.selectTaskRow(selectedTask.id);
  }

  /**
   * 指定した兄弟タスク一覧へ表示順を再採番して反映します。
   *
   * @param siblingTasks 並び替え後の兄弟タスク一覧
   * @param selectedTaskId 選択維持したいタスク ID
   */
  private applySiblingSortOrderUpdate(siblingTasks: readonly GuanttScopeTask[], selectedTaskId: string): void {
    const nextSortOrderMap = new Map<string, number>(
      siblingTasks.map((task, index) => [task.id, (index + 1) * 10] as const),
    );

    this.updateTasksState((existingTasks) => existingTasks.map((task) => {
      const nextSortOrder = nextSortOrderMap.get(task.id);

      if (nextSortOrder === undefined) {
        return task;
      }

      return {
        ...task,
        sortOrder: nextSortOrder,
      };
    }));

    this.renderGantt();
    this.selectTaskRow(selectedTaskId);
  }

  /**
   * セクション追加ドロワーを開きます。
   */
  protected openSectionAddDrawer(): void {
    this.closeTaskSectionActionMenu();
    this.taskEditDrawerOpen.set(false);
    this.taskEditErrorMessages.set([]);
    this.sectionEditDrawerOpen.set(false);
    this.sectionEditErrorMessages.set([]);
    this.taskAddDrawerOpen.set(false);
    this.taskAddErrorMessages.set([]);
    this.sectionAddFormValue.set(this.createEmptySectionAddFormValue());
    this.sectionAddErrorMessages.set([]);
    this.sectionAddDrawerOpen.set(true);
  }

  /**
   * セクション追加ドロワーを閉じます。
   */
  protected closeSectionAddDrawer(): void {
    this.sectionAddDrawerOpen.set(false);
    this.sectionAddErrorMessages.set([]);
  }

  /**
   * セクション追加ドロワーの入力値を更新します。
   *
   * @param partialValues 更新したい項目
   */
  protected updateSectionAddFormValue(partialValues: Partial<SectionAddFormValue>): void {
    this.sectionAddFormValue.update((currentValue) => ({
      ...currentValue,
      ...partialValues,
    }));
  }

  /**
   * セクション編集ドロワーを開きます。
   */
  protected openSectionEditDrawer(): void {
    const selectedSectionName = this.selectedSectionName()?.trim() ?? '';

    if (!selectedSectionName) {
      return;
    }

    this.closeTaskSectionActionMenu();

    this.taskEditDrawerOpen.set(false);
    this.taskEditErrorMessages.set([]);
    this.sectionAddDrawerOpen.set(false);
    this.sectionAddErrorMessages.set([]);
    this.taskAddDrawerOpen.set(false);
    this.taskAddErrorMessages.set([]);
    this.sectionEditFormValue.set({
      originalName: selectedSectionName,
      name: selectedSectionName,
    });
    this.sectionEditErrorMessages.set([]);
    this.sectionEditDrawerOpen.set(true);
  }

  /**
   * セクション編集ドロワーを閉じます。
   */
  protected closeSectionEditDrawer(): void {
    this.sectionEditDrawerOpen.set(false);
    this.sectionEditErrorMessages.set([]);
  }

  /**
   * セクション編集ドロワーの入力値を更新します。
   *
   * @param partialValues 更新したい項目
   */
  protected updateSectionEditFormValue(partialValues: Partial<SectionEditFormValue>): void {
    this.sectionEditFormValue.update((currentValue) => ({
      ...currentValue,
      ...partialValues,
    }));
  }

  /**
   * タスク追加ドロワーを開きます。
   *
   * @param projectName 初期選択するセクション名
   */
  protected openTaskAddDrawer(projectName?: string, taskType: GuanttScopeTaskType = 'task'): void {
    const initialParentTaskId = this.getDefaultParentTaskDisplayIdForNewTask();
    const initialProjectName = this.resolveTaskAddProjectName(initialParentTaskId, projectName?.trim() ?? '');
    const initialFormValue = this.createEmptyTaskAddFormValue(initialProjectName, taskType);

    this.closeTaskSectionActionMenu();

    this.taskEditDrawerOpen.set(false);
    this.taskEditErrorMessages.set([]);
    this.sectionAddDrawerOpen.set(false);
    this.sectionAddErrorMessages.set([]);
    this.sectionEditDrawerOpen.set(false);
    this.sectionEditErrorMessages.set([]);
    this.taskAddProjectMode.set(false);
    this.taskAddFormValue.set({
      ...initialFormValue,
      project: initialProjectName,
      parentTaskId: initialParentTaskId,
      sortOrder: `${this.buildNextTaskSortOrder(initialProjectName, initialParentTaskId)}`,
    });
    this.taskAddErrorMessages.set([]);
    this.taskAddDrawerOpen.set(true);
  }

  /**
   * タスク追加ドロワーを閉じます。
   */
  protected closeTaskAddDrawer(): void {
    this.taskAddDrawerOpen.set(false);
    this.taskAddProjectMode.set(false);
    this.taskAddErrorMessages.set([]);
  }

  /**
   * タスク追加ドロワーの入力値を更新します。
   *
   * @param partialValues 更新したい項目
   */
  protected updateTaskAddFormValue(partialValues: Partial<TaskAddFormValue>): void {
    this.taskAddFormValue.update((currentValue) => {
      const mergedValue: TaskAddFormValue = {
        ...currentValue,
        ...partialValues,
      };
      const normalizedParentTaskId = mergedValue.parentTaskId.trim();
      const normalizedProjectName = this.resolveTaskAddProjectName(normalizedParentTaskId, mergedValue.name);
      const normalizedTaskType = this.normalizeTaskType(mergedValue.taskType);
      const shouldRefreshSortOrder = Object.prototype.hasOwnProperty.call(partialValues, 'parentTaskId');
      const nextSortOrder = shouldRefreshSortOrder
        ? `${this.buildNextTaskSortOrder(normalizedProjectName, normalizedParentTaskId)}`
        : mergedValue.sortOrder;
      const startDateChanged = Object.prototype.hasOwnProperty.call(partialValues, 'start');
      const taskTypeChanged = Object.prototype.hasOwnProperty.call(partialValues, 'taskType');
      const endDateChanged = Object.prototype.hasOwnProperty.call(partialValues, 'end');
      const previousDefaultEndDate = this.buildDefaultTaskAddEndDate(currentValue.start);
      const shouldApplyDefaultEndDate = normalizedTaskType !== 'milestone'
        && startDateChanged
        && !endDateChanged
        && (!currentValue.end || currentValue.end === previousDefaultEndDate);
      let nextEndDate = mergedValue.end;

      if (normalizedTaskType === 'milestone' && (taskTypeChanged || startDateChanged)) {
        nextEndDate = mergedValue.start;
      } else if (shouldApplyDefaultEndDate) {
        nextEndDate = this.buildDefaultTaskAddEndDate(mergedValue.start);
      }

      return {
        ...mergedValue,
        project: normalizedProjectName,
        taskType: normalizedTaskType,
        parentTaskId: normalizedParentTaskId,
        sortOrder: nextSortOrder,
        end: nextEndDate,
      };
    });
  }

  /**
   * セクション追加ドロワーの内容を保存します。
   */
  protected saveSectionAdd(): void {
    const formValue = this.sectionAddFormValue();
    const validationMessages = this.validateSectionAddFormValue(formValue);
    this.sectionAddErrorMessages.set(validationMessages);

    // 入力に問題がある場合は保存しません。
    if (validationMessages.length > 0) {
      return;
    }

    const normalizedSectionName = formValue.name.trim();
    const placeholderTask = this.createSectionPlaceholderTask(normalizedSectionName);
    const hasExistingTasks = this.tasks().length > 0;

    this.updateTasksState((currentTasks) => [...currentTasks, placeholderTask]);

    // 最初のセクション追加時は、当月を基準に表示期間を補完します。
    if (!hasExistingTasks) {
      const referenceDateText = this.isValidDateText(this.referenceDate()) ? this.referenceDate() : this.getCurrentJstDateString();
      const referenceDate = this.parseDate(referenceDateText);
      const startDate = this.startOfMonth(referenceDate);
      const endDate = new Date(referenceDate.getFullYear(), referenceDate.getMonth(), this.getDaysInMonth(referenceDate));

      this.displayStartDate.set(this.toDateText(startDate));
      this.displayEndDate.set(this.toDateText(endDate));
      this.dateControlErrorMessage.set('');
    }

    this.selectedSectionName.set(normalizedSectionName);
    this.sectionAddDrawerOpen.set(false);
    this.sectionAddErrorMessages.set([]);
    this.renderGantt();
  }

  /**
   * セクション編集ドロワーの内容を保存します。
   */
  protected saveSectionEdit(): void {
    const formValue = this.sectionEditFormValue();
    const validationMessages = this.validateSectionEditFormValue(formValue);
    this.sectionEditErrorMessages.set(validationMessages);

    if (validationMessages.length > 0) {
      return;
    }

    const originalName = formValue.originalName.trim();
    const nextName = formValue.name.trim();

    this.updateTasksState((currentTasks) => currentTasks.map((task) => {
      const projectName = task.project?.trim() || '最上位タスク未設定';

      if (projectName !== originalName) {
        return task;
      }

      return {
        ...task,
        project: nextName,
      };
    }));

    this.selectedSectionName.set(nextName);
    this.sectionEditDrawerOpen.set(false);
    this.sectionEditErrorMessages.set([]);
    this.renderGantt();
  }


  /**
   * 選択中セクションを削除します。
   *
   * セクション配下の実タスクとプレースホルダー行をまとめて削除します。
   */
  protected deleteSelectedSection(): void {
    const selectedSectionName = this.selectedSectionName()?.trim() ?? '';

    // セクション未選択時は削除できません。
    if (!selectedSectionName) {
      return;
    }

    this.closeTaskSectionActionMenu();

    const editableTaskCount = this.tasks().filter((task) => (
      this.isEditableTask(task)
      && (task.project?.trim() ?? '') === selectedSectionName
    )).length;

    const confirmationMessage = editableTaskCount > 0
      ? `セクション「${selectedSectionName}」を削除します。配下のタスク ${editableTaskCount} 件も削除されます。よろしいですか？`
      : `空のセクション「${selectedSectionName}」を削除します。よろしいですか？`;

    const confirmed = window.confirm(confirmationMessage);

    // ユーザーがキャンセルした場合は何もしません。
    if (!confirmed) {
      return;
    }

    this.updateTasksState((currentTasks) => this.removeSectionFromCollection(currentTasks, selectedSectionName));

    this.clearSectionSelection();
    this.clearTaskSelection();
    this.sectionEditDrawerOpen.set(false);
    this.sectionEditErrorMessages.set([]);
    this.taskEditDrawerOpen.set(false);
    this.taskEditErrorMessages.set([]);
    this.taskAddDrawerOpen.set(false);
    this.taskAddErrorMessages.set([]);

    if (this.tasks().length === 0) {
      this.clearGantt();
      return;
    }

    this.renderGantt();
  }

  /**
   * タスク追加ドロワーの内容を保存します。
   */
  protected saveTaskAdd(): void {
    const formValue = this.taskAddFormValue();
    const validationMessages = this.validateTaskAddFormValue(formValue);
    this.taskAddErrorMessages.set(validationMessages);

    // 入力に問題がある場合は保存しません。
    if (validationMessages.length > 0) {
      return;
    }

    const newTask = this.createTaskFromAddFormValue(formValue);
    const hadEditableTask = this.tasks().some((task) => this.isEditableTask(task));

    // 追加直後から表示順が反映されるよう、挿入後の一覧をいったん明示的に正規化してから反映します。
    this.setTasksState(this.insertTaskIntoProject(this.tasks(), newTask));

    // 初回タスク追加時は、追加したタスク期間が見えるよう表示範囲を補完します。
    if (!hadEditableTask) {
      this.displayStartDate.set(newTask.start);
      this.displayEndDate.set(newTask.end);
      this.dateControlErrorMessage.set('');
    }

    this.taskAddDrawerOpen.set(false);
    this.taskAddProjectMode.set(false);
    this.taskAddErrorMessages.set([]);
    this.renderGantt();
    this.selectTaskRow(newTask.id);
  }

  /**
   * 指定されたタスク行を選択します。
   *
   * @param taskId 選択対象タスクの内部 ID
   */
  protected selectTaskRow(taskId: string): void {
    const selectedTask = this.tasks().find((task) => task.id === taskId) ?? null;

    // 対象タスクが見つからない場合、または編集対象外の行の場合は選択しません。
    if (!selectedTask || !this.isEditableTask(selectedTask)) {
      return;
    }

    // タスク選択へ切り替える際は、セクション名インライン編集を閉じます。
    this.cancelInlineSectionNameEdit();
    this.selectedSectionName.set(null);
    this.selectedTaskId.set(selectedTask.id);
    this.hideBuiltInGanttPopup();
    this.applySelectedTaskVisualState();
  }

  /**
   * 選択中タスクを解除します。
   */
  protected clearTaskSelection(): void {
    // タスク選択を解除する際は、名称のインライン編集状態も終了します。
    this.cancelInlineTaskNameEdit();
    this.selectedTaskId.set(null);
    this.hideBuiltInGanttPopup();
    this.applySelectedTaskVisualState();
  }

  /**
   * 選択中タスク名のインライン編集を開始します。
   */
  protected startInlineTaskNameEdit(): void {
    const selectedTask = this.selectedTask();

    // 編集対象タスクがない場合は開始しません。
    if (!selectedTask) {
      return;
    }

    // セクション名のインライン編集と同時に開かないよう先に閉じます。
    this.cancelInlineSectionNameEdit();
    this.inlineTaskNameDraft.set(selectedTask.name);
    this.inlineTaskNameErrorMessage.set('');
    this.inlineTaskNameEditMode.set(true);
    this.focusInlineTaskNameInput();
  }

  /**
   * 選択中タスク名のインライン編集中ドラフト値を更新します。
   *
   * @param value 入力中の名称
   */
  protected updateInlineTaskNameDraft(value: string): void {
    this.inlineTaskNameDraft.set(value);

    // 再入力中は直前のエラー表示を消しておきます。
    if (this.inlineTaskNameErrorMessage()) {
      this.inlineTaskNameErrorMessage.set('');
    }
  }

  /**
   * 選択中タスク名のインライン編集を保存します。
   */
  protected saveInlineTaskNameEdit(): void {
    const selectedTask = this.selectedTask();

    // 編集対象タスクがない場合は保存できません。
    if (!selectedTask) {
      return;
    }

    const normalizedTaskName = this.inlineTaskNameDraft().trim();

    // 名称未入力は受け付けません。
    if (!normalizedTaskName) {
      this.inlineTaskNameErrorMessage.set('名称を入力してください。');
      this.focusInlineTaskNameInput();
      return;
    }

    // 実質変更がない場合は編集状態だけ閉じます。
    if (normalizedTaskName === selectedTask.name.trim()) {
      this.cancelInlineTaskNameEdit();
      return;
    }

    this.updateTasksState((currentTasks) => currentTasks.map((task) => (
      task.id === selectedTask.id
        ? {
          ...task,
          name: normalizedTaskName,
        }
        : task
    )));

    // ラベル反映のため再描画し、選択状態は維持します。
    this.cancelInlineTaskNameEdit();
    this.renderGantt();
    this.selectTaskRow(selectedTask.id);
  }

  /**
   * 選択中タスク名のインライン編集をキャンセルします。
   */
  protected cancelInlineTaskNameEdit(): void {
    this.inlineTaskNameEditMode.set(false);
    this.inlineTaskNameDraft.set('');
    this.inlineTaskNameErrorMessage.set('');
  }

  /**
   * タスク名表示上でのキーボード操作を処理します。
   *
   * @param event キーボードイベント
   */
  protected onTaskTitleKeydown(event: KeyboardEvent): void {
    if (event.key !== 'Enter' && event.key !== 'F2') {
      return;
    }

    event.preventDefault();
    this.startInlineTaskNameEdit();
  }

  /**
   * タスク名インライン編集欄でのキーボード操作を処理します。
   *
   * @param event キーボードイベント
   */
  protected onInlineTaskNameInputKeydown(event: KeyboardEvent): void {
    if (event.key === 'Enter') {
      event.preventDefault();
      this.saveInlineTaskNameEdit();
      return;
    }

    if (event.key === 'Escape') {
      event.preventDefault();
      this.cancelInlineTaskNameEdit();
    }
  }

  /**
   * タスク名インライン編集欄のフォーカス離脱時に編集内容を確定します。
   *
   * ボタンを出さない運用のため、入力欄からフォーカスが外れた時点で
   * 変更を保存します。空文字だけは不正値として扱い、元の名称へ戻します。
   */
  protected onInlineTaskNameInputBlur(): void {
    if (!this.inlineTaskNameEditMode()) {
      return;
    }

    const normalizedTaskName = this.inlineTaskNameDraft().trim();

    if (!normalizedTaskName) {
      this.cancelInlineTaskNameEdit();
      return;
    }

    this.saveInlineTaskNameEdit();
  }

  /**
   * 指定したセクションを選択します。
   *
   * @param projectName 選択対象の最上位タスク名
   */
  protected selectSection(projectName: string): void {
    const normalizedProjectName = projectName.trim();

    if (!normalizedProjectName) {
      return;
    }

    // セクション選択へ切り替える際は、進行中のインライン編集を閉じます。
    this.cancelInlineTaskNameEdit();
    this.cancelInlineSectionNameEdit();
    this.selectedSectionName.set(normalizedProjectName);
    this.clearTaskSelection();
  }

  /**
   * セクション選択を解除します。
   */
  protected clearSectionSelection(): void {
    this.cancelInlineSectionNameEdit();
    this.selectedSectionName.set(null);
  }

  /**
   * セクション名クリック時にセクションを選択します。
   *
   * @param projectName 選択対象の最上位タスク名
   */
  protected onSectionClick(projectName: string): void {
    this.selectSection(projectName);
  }

  /**
   * セクション名ダブルクリック時に最上位タスク名編集ドロワーを開きます。
   *
   * @param projectName 編集対象の最上位タスク名
   */
  protected onSectionDoubleClick(projectName: string, event: MouseEvent): void {
    const triggerElement = event.currentTarget instanceof HTMLElement ? event.currentTarget : null;
    this.startInlineSectionNameEdit(projectName, triggerElement);
  }

  /**
   * 指定セクション名のインライン編集状態かどうかを返します。
   *
   * @param projectName 判定対象セクション名
   * @returns インライン編集中の場合 true
   */
  protected isInlineSectionNameEditing(projectName: string): boolean {
    return (this.inlineSectionNameEditTarget()?.trim() ?? '') === projectName.trim();
  }

  /**
   * セクション名のインライン編集を開始します。
   *
   * @param projectName 編集対象セクション名
   */
  protected startInlineSectionNameEdit(projectName: string, triggerElement?: HTMLElement | null): void {
    const normalizedProjectName = projectName.trim();

    if (!normalizedProjectName) {
      return;
    }

    // セクション選択状態へ切り替えてから編集を始めます。
    this.selectSection(normalizedProjectName);
    this.inlineSectionNameEditTarget.set(normalizedProjectName);
    this.inlineSectionNameDraft.set(normalizedProjectName);
    this.inlineSectionNameErrorMessage.set('');
    this.updateInlineSectionEditorViewport(triggerElement, normalizedProjectName);
    this.focusInlineSectionNameInput();
  }

  /**
   * セクション名のインライン編集中ドラフト値を更新します。
   *
   * @param value 入力中の名称
   */
  protected updateInlineSectionNameDraft(value: string): void {
    this.inlineSectionNameDraft.set(value);

    // 再入力中は直前のエラー表示を消しておきます。
    if (this.inlineSectionNameErrorMessage()) {
      this.inlineSectionNameErrorMessage.set('');
    }
  }

  /**
   * セクション名のインライン編集を保存します。
   */
  protected saveInlineSectionNameEdit(): void {
    const originalName = this.inlineSectionNameEditTarget()?.trim() ?? '';

    if (!originalName) {
      return;
    }

    const nextName = this.inlineSectionNameDraft().trim();
    const validationMessages = this.validateSectionEditFormValue({
      originalName,
      name: nextName,
    });

    if (validationMessages.length > 0) {
      this.inlineSectionNameErrorMessage.set(validationMessages[0]);
      this.focusInlineSectionNameInput();
      return;
    }

    // 実質変更がない場合は編集状態だけ閉じます。
    if (nextName === originalName) {
      this.cancelInlineSectionNameEdit();
      return;
    }

    this.updateTasksState((currentTasks) => currentTasks.map((task) => {
      const projectName = task.project?.trim() || '最上位タスク未設定';

      if (projectName !== originalName) {
        return task;
      }

      return {
        ...task,
        project: nextName,
      };
    }));

    // 名称変更後も対象セクションを選択したままにします。
    this.cancelInlineSectionNameEdit();
    this.selectedSectionName.set(nextName);
    this.renderGantt();
  }

  /**
   * セクション名のインライン編集をキャンセルします。
   */
  protected cancelInlineSectionNameEdit(): void {
    this.inlineSectionNameEditTarget.set(null);
    this.inlineSectionNameDraft.set('');
    this.inlineSectionNameErrorMessage.set('');
    this.inlineSectionEditorViewportTop.set(0);
    this.inlineSectionEditorViewportLeft.set(0);
    this.inlineSectionEditorViewportWidth.set(240);
  }

  /**
   * セクション名表示上でのキーボード操作を処理します。
   *
   * @param event キーボードイベント
   * @param projectName 対象セクション名
   */
  protected onSectionNameKeydown(event: KeyboardEvent, projectName: string): void {
    if (event.key !== 'Enter' && event.key !== 'F2') {
      return;
    }

    event.preventDefault();
    this.startInlineSectionNameEdit(projectName);
  }


  /**
   * 左側セクションパネル上のタスク行インデント量を返します。
   *
   * @param hierarchyDepth 階層深さ
   * @returns インデント量
   */
  protected resolveSectionTaskIndentPx(hierarchyDepth: number): number {
    return Math.max(hierarchyDepth, 0) * 16;
  }

  /**
   * 左側タスクペインのリサイズを開始します。
   *
   * @param event マウスイベント
   */
  protected startSectionPaneResize(event: MouseEvent): void {
    if (event.button !== 0) {
      return;
    }

    event.preventDefault();
    event.stopPropagation();

    this.sectionPaneResizeStartX = event.clientX;
    this.sectionPaneResizeStartWidth = this.sectionColumnWidth();
    this.sectionPaneResizing.set(true);
    document.body.style.cursor = 'col-resize';
    document.body.style.userSelect = 'none';
  }

  /**
   * 左側タスクペイン幅を既定値へ戻します。
   *
   * @param event マウスイベント
   */
  protected resetSectionPaneWidth(event?: MouseEvent): void {
    event?.preventDefault();
    event?.stopPropagation();
    this.sectionColumnWidth.set(this.defaultSectionColumnWidth);
  }

  /**
   * 左側タスクペインのリサイズ中に、現在位置から幅を再計算します。
   *
   * @param clientX 現在のマウス X 座標
   */
  private updateSectionPaneWidthByPointer(clientX: number): void {
    const deltaX = clientX - this.sectionPaneResizeStartX;
    const nextWidth = this.clampNumber(
      this.sectionPaneResizeStartWidth + deltaX,
      this.minSectionColumnWidth,
      this.resolveSectionPaneMaxWidth(),
    );

    this.sectionColumnWidth.set(nextWidth);
  }

  /**
   * 左側タスクペインのリサイズを終了します。
   */
  private finishSectionPaneResize(): void {
    if (!this.sectionPaneResizing()) {
      return;
    }

    this.sectionPaneResizing.set(false);
    document.body.style.cursor = '';
    document.body.style.userSelect = '';
  }

  /**
   * 左側タスクペインに設定可能な最大幅を返します。
   *
   * ガント領域の最小表示幅をある程度確保するため、
   * 画面全体の横幅から一定値を差し引いた値も上限として扱います。
   *
   * @returns 左側タスクペインの最大幅
   */
  private resolveSectionPaneMaxWidth(): number {
    const layoutElement = this.hostElement.nativeElement.querySelector('.gantt-layout');
    const layoutWidth = layoutElement instanceof HTMLElement
      ? layoutElement.getBoundingClientRect().width
      : this.hostElement.nativeElement.getBoundingClientRect().width;
    const widthBasedMax = Number.isFinite(layoutWidth) && layoutWidth > 0
      ? Math.max(this.minSectionColumnWidth, Math.floor(layoutWidth - 240))
      : this.maxSectionColumnWidth;

    return this.clampNumber(widthBasedMax, this.minSectionColumnWidth, this.maxSectionColumnWidth);
  }

  /**
   * 左側セクションパネル上のタスク行ダブルクリック時に名称のインライン編集を開始します。
   *
   * @param taskId 対象タスク ID
   * @param event 発火イベント
   */
  protected onSectionPanelTaskDoubleClick(taskId: string, event: MouseEvent): void {
    event.stopPropagation();
    this.selectTaskRow(taskId);
    this.startInlineTaskNameEdit();
  }

  /**
   * 親タスクの展開状態を切り替えます。
   *
   * @param taskId 対象タスク ID
   * @param event 発火イベント
   */
  protected toggleTaskExpanded(taskId: string, event?: Event): void {
    event?.preventDefault();
    event?.stopPropagation();

    if (!this.hasChildTasks(taskId)) {
      return;
    }

    this.updateTasksState((currentTasks) => currentTasks.map((task) => (
      task.id === taskId
        ? {
            ...task,
            isExpanded: task.isExpanded === false,
          }
        : task
    )));
    this.syncSelectionWithCurrentTaskPresentationMode();

    if (!this.hasTasks()) {
      return;
    }

    this.renderGantt();
  }

  /**
   * 左ペイン上でタスク行のドラッグを開始します。
   *
   * 表示順変更は同一親配下の兄弟タスク間のみを対象とし、
   * 階層構造そのものは変更しません。
   *
   * @param taskId ドラッグ開始したタスク ID
   * @param event ドラッグイベント
   */
  protected onLeftTreeTaskDragStart(taskId: string, event: DragEvent): void {
    const targetTask = this.tasks().find((task) => task.id === taskId);

    if (!targetTask || !this.isEditableTask(targetTask)) {
      event.preventDefault();
      return;
    }

    this.leftTreeDraggingTaskId.set(taskId);
    this.leftTreeDropTargetTaskId.set(null);
    event.dataTransfer?.setData('text/plain', taskId);

    if (event.dataTransfer) {
      event.dataTransfer.effectAllowed = 'move';
    }
  }

  /**
   * 左ペイン上のドラッグ状態を終了します。
   */
  protected onLeftTreeTaskDragEnd(): void {
    this.leftTreeDraggingTaskId.set(null);
    this.leftTreeDropTargetTaskId.set(null);
  }

  /**
   * 左ペイン上のドロップ候補判定を行います。
   *
   * @param targetTaskId ドロップ先候補タスク ID
   * @param event ドラッグイベント
   */
  protected onLeftTreeTaskDragOver(targetTaskId: string, event: DragEvent): void {
    if (!this.canReorderLeftTreeTask(this.leftTreeDraggingTaskId(), targetTaskId)) {
      return;
    }

    event.preventDefault();

    if (event.dataTransfer) {
      event.dataTransfer.dropEffect = 'move';
    }

    this.leftTreeDropTargetTaskId.set(targetTaskId);
  }

  /**
   * 左ペイン上のドロップ領域を離れた際に候補表示を解除します。
   *
   * @param targetTaskId 対象タスク ID
   */
  protected onLeftTreeTaskDragLeave(targetTaskId: string): void {
    if (this.leftTreeDropTargetTaskId() === targetTaskId) {
      this.leftTreeDropTargetTaskId.set(null);
    }
  }

  /**
   * 左ペイン上でタスクをドロップし、表示順を更新します。
   *
   * @param targetTaskId ドロップ先タスク ID
   * @param event ドラッグイベント
   */
  protected onLeftTreeTaskDrop(targetTaskId: string, event: DragEvent): void {
    event.preventDefault();
    event.stopPropagation();

    const draggedTaskId = this.leftTreeDraggingTaskId() ?? event.dataTransfer?.getData('text/plain') ?? '';

    this.leftTreeDropTargetTaskId.set(null);

    if (!this.canReorderLeftTreeTask(draggedTaskId, targetTaskId)) {
      return;
    }

    this.reorderTaskWithinSameParent(draggedTaskId, targetTaskId);
  }

  /**
   * セクション名インライン編集欄でのキーボード操作を処理します。
   *
   * @param event キーボードイベント
   */
  protected onInlineSectionNameInputKeydown(event: KeyboardEvent): void {
    if (event.key === 'Enter') {
      event.preventDefault();
      this.saveInlineSectionNameEdit();
      return;
    }

    if (event.key === 'Escape') {
      event.preventDefault();
      this.cancelInlineSectionNameEdit();
    }
  }


  /**
   * タスク一覧項目のクリック時にタスクを選択します。
   *
   * @param taskId 選択対象タスクの内部 ID
   */
  protected onTaskRowClick(taskId: string): void {
    this.selectTaskRow(taskId);
  }

  /**
   * タスク一覧項目のダブルクリック時に行編集ドロワーを開きます。
   *
   * @param taskId 編集対象タスクの内部 ID
   */
  protected onTaskRowDoubleClick(taskId: string): void {
    this.selectTaskRow(taskId);
    this.openTaskEditDrawer();
  }

  /**
   * 行編集ドロワーの内容を保存します。
   */
  protected saveTaskEdit(): void {
    const selectedTask = this.selectedTask();

    // 選択中タスクがない場合は保存対象がありません。
    if (!selectedTask) {
      return;
    }

    const editFormValue = this.taskEditFormValue();
    const validationMessages = this.validateTaskEditFormValue(editFormValue, selectedTask);
    this.taskEditErrorMessages.set(validationMessages);

    // 入力に問題がある場合は保存しません。
    if (validationMessages.length > 0) {
      return;
    }

    const normalizedTaskType = this.normalizeTaskType(editFormValue.taskType);
    const normalizedTaskName = editFormValue.name.trim();
    const normalizedProgress = Math.max(0, Math.min(100, Math.round(Number(editFormValue.progress))));
    const normalizedEffort = this.parseOptionalEffortInput(editFormValue.effort);
    const normalizedAssignee = this.normalizeOptionalText(editFormValue.assignee);
    const normalizedParentTaskId = this.normalizeTaskEditParentId(editFormValue.parentTaskId, selectedTask);
    const normalizedSortOrder = this.parseOptionalSortOrderInput(editFormValue.sortOrder)
      ?? this.buildNextTaskSortOrder(selectedTask.project?.trim() ?? '', editFormValue.parentTaskId.trim(), selectedTask.id);
    const normalizedNote = this.normalizeOptionalText(editFormValue.note);
    const normalizedCustomClass = this.normalizeDisplayClassSelectionValue(editFormValue.customClass);
    const normalizedDependentTaskIds = this.normalizeTaskEditDependencies(editFormValue.dependencies, selectedTask);

    const propagateProjectName = !(selectedTask.parentId?.trim()) && normalizedTaskName && normalizedTaskName !== (selectedTask.project?.trim() ?? '');
    const descendantTaskIds = propagateProjectName ? this.collectDescendantTaskIds(selectedTask.id) : new Set<string>();

    this.updateTasksState((currentTasks) => currentTasks.map((task) => {
      const taskWithDependencies = this.applyTaskDependencySelection(task, selectedTask.id, normalizedDependentTaskIds);

      if (task.id === selectedTask.id) {
        return {
          ...taskWithDependencies,
          project: propagateProjectName ? normalizedTaskName : taskWithDependencies.project,
          name: normalizedTaskName,
          start: editFormValue.start,
          end: normalizedTaskType === 'milestone' ? editFormValue.start : editFormValue.end,
          progress: normalizedProgress,
          effort: normalizedEffort,
          assignee: normalizedAssignee,
          parentId: normalizedParentTaskId,
          sortOrder: normalizedSortOrder,
          note: normalizedNote,
          custom_class: normalizedCustomClass || undefined,
          type: normalizedTaskType,
        };
      }

      if (propagateProjectName && descendantTaskIds.has(task.id)) {
        return {
          ...taskWithDependencies,
          project: normalizedTaskName,
        };
      }

      return taskWithDependencies;
    }));

    // 保存後はドロワーを閉じて再描画し、選択状態を維持します。
    this.taskEditDrawerOpen.set(false);
    this.taskEditErrorMessages.set([]);
    this.renderGantt();
    this.selectTaskRow(selectedTask.id);
  }

  /**
   * 選択中タスクを削除します。
   *
   * 関連する後続タスクの依存関係からも対象タスクを取り除き、
   * セクション内の最後の実タスクを削除した場合は空セクション用プレースホルダーを補完します。
   */
  protected deleteSelectedTask(): void {
    const selectedTask = this.selectedTask();

    // 選択中タスクがない場合は削除できません。
    if (!selectedTask) {
      return;
    }

    this.closeTaskSectionActionMenu();

    const taskDisplayId = this.toOriginalTaskId(selectedTask.id);
    const confirmed = window.confirm(`タスク「${selectedTask.name}（${taskDisplayId}）」を削除します。よろしいですか？`);

    // ユーザーがキャンセルした場合は何もしません。
    if (!confirmed) {
      return;
    }

    const deletedProjectName = selectedTask.project?.trim() ?? '';

    this.updateTasksState((currentTasks) => this.removeTaskFromCollection(currentTasks, selectedTask));

    // 削除後は選択状態とエラーメッセージを閉じ、必要に応じてセクションを選択します。
    this.clearTaskSelection();
    this.taskEditDrawerOpen.set(false);
    this.taskEditErrorMessages.set([]);

    if (deletedProjectName) {
      this.selectedSectionName.set(deletedProjectName);
    }

    this.renderGantt();
  }

  /** 左側に表示するセクション一覧です。 */
  protected readonly projectSections = computed<ProjectSectionDisplay[]>(() => {
    const visibleTasks = this.visibleChartTasks();
    const fallbackRowHeight = Math.max(this.syncedSectionRowHeight(), this.taskRowHeight);
    const selectedTaskId = this.selectedTaskId();
    const editableTaskMap = new Map<string, GuanttScopeTask>(
      this.tasks()
        .filter((task) => this.isEditableTask(task))
        .map((task) => [task.id, task] as const),
    );
    const displayTaskIdMap = this.buildSyntheticLevelDisplayIdMap(this.tasks());
    const orderedProjects = new Map<string, SectionTaskRowDisplay[]>();

    visibleTasks.forEach((task) => {
      const projectName = task.project?.trim() || '最上位タスク未設定';
      const currentRows = orderedProjects.get(projectName) ?? [];
      const rowIndex = currentRows.length;

      if (this.isSectionPlaceholderTask(task)) {
        currentRows.push({
          key: `${projectName}-placeholder-${rowIndex}`,
          topPx: rowIndex * fallbackRowHeight,
          heightPx: fallbackRowHeight,
          isFirstRowInSection: rowIndex === 0,
          isPlaceholder: true,
          taskId: null,
          taskDisplayId: '',
          taskName: '',
          projectName,
          parentTaskId: null,
          hierarchyDepth: 0,
          hasChildren: false,
          isExpanded: true,
          isSelected: false,
          taskType: null,
        });
        orderedProjects.set(projectName, currentRows);
        return;
      }

      currentRows.push({
        key: `${projectName}-${task.id}`,
        topPx: rowIndex * fallbackRowHeight,
        heightPx: fallbackRowHeight,
        isFirstRowInSection: rowIndex === 0,
        isPlaceholder: false,
        taskId: task.id,
        taskDisplayId: this.resolveUserVisibleTaskId(task, displayTaskIdMap),
        taskName: task.name,
        projectName,
        parentTaskId: task.parentId?.trim() || null,
        hierarchyDepth: this.resolveTaskHierarchyDepth(task, editableTaskMap),
        hasChildren: this.hasChildTasks(task.id),
        isExpanded: task.isExpanded !== false,
        isSelected: selectedTaskId === task.id,
        taskType: this.normalizeTaskType(task.type),
      });
      orderedProjects.set(projectName, currentRows);
    });

    let projectIndex = 0;

    return Array.from(orderedProjects.entries()).map(([projectName, rows]) => {
      const section: ProjectSectionDisplay = {
        key: `project-section-${projectIndex}`,
        projectName,
        taskCount: Math.max(rows.length, 1),
        heightPx: Math.max(rows.length, 1) * fallbackRowHeight,
        rows,
      };

      projectIndex += 1;
      return section;
    });
  });

  /** 左側パネルへ表示するタスクツリー行一覧です。 */
  protected readonly leftPanelTaskRows = computed<readonly SectionTaskRowDisplay[]>(() => {
    const fallbackRowHeight = Math.max(this.syncedSectionRowHeight(), this.taskRowHeight);
    const selectedTaskId = this.selectedTaskId();
    const editableTaskMap = new Map<string, GuanttScopeTask>(
      this.tasks()
        .filter((task) => this.isEditableTask(task))
        .map((task) => [task.id, task] as const),
    );
    const displayTaskIdMap = this.buildSyntheticLevelDisplayIdMap(this.tasks());

    return this.visibleChartTasks()
      .filter((task) => this.isEditableTask(task))
      .map((task, rowIndex) => ({
        key: `left-tree-${task.id}`,
        topPx: rowIndex * fallbackRowHeight,
        heightPx: fallbackRowHeight,
        isFirstRowInSection: rowIndex === 0,
        isPlaceholder: false,
        taskId: task.id,
        taskDisplayId: this.resolveUserVisibleTaskId(task, displayTaskIdMap),
        taskName: task.name,
        projectName: task.project?.trim() || '最上位タスク未設定',
        parentTaskId: task.parentId?.trim() || null,
        hierarchyDepth: this.resolveTaskHierarchyDepth(task, editableTaskMap),
        hasChildren: this.hasChildTasks(task.id),
        isExpanded: task.isExpanded !== false,
        isSelected: selectedTaskId === task.id,
        taskType: this.normalizeTaskType(task.type),
      }));
  });

  /** 左側パネル本体の高さです。 */
  protected readonly leftPanelBodyHeight = computed<number>(() => {
    const fallbackRowHeight = Math.max(this.syncedSectionRowHeight(), this.taskRowHeight);
    const baseHeight = Math.max(this.leftPanelTaskRows().length * fallbackRowHeight, fallbackRowHeight);
    return baseHeight + this.horizontalScrollbarReservePx();
  });

  /**
   * 描画済みセクション配置情報から対象セクションの上端位置を返します。
   *
   * @param projectName セクション名
   * @param fallbackTop 描画情報がない場合に使う既定値
   * @returns 上端位置
   */
  protected resolveSectionTop(projectName: string, fallbackTop: number): number {
    return this.renderedSectionMetrics()[projectName]?.topPx ?? fallbackTop;
  }

  /**
   * 描画済みセクション配置情報から対象セクションの高さを返します。
   *
   * @param projectName セクション名
   * @param fallbackHeight 描画情報がない場合に使う既定値
   * @returns セクション高さ
   */
  protected resolveSectionHeight(projectName: string, fallbackHeight: number): number {
    return this.renderedSectionMetrics()[projectName]?.heightPx ?? fallbackHeight;
  }

  /**
   * 描画情報が未取得のときに使うセクションの縦方向オフセットを返します。
   *
   * @param sectionIndex セクション番号
   * @returns フォールバック上端位置
   */
  protected resolveSectionFallbackTop(sectionIndex: number): number {
    return this.projectSections()
      .slice(0, sectionIndex)
      .reduce((sum, section) => sum + section.heightPx, 0);
  }

  /**
   * セクション本体領域の高さを返します。
   *
   * @returns セクション本体高さ
   */
  protected resolveSectionBodyHeight(): number {
    const renderedHeight = this.renderedSectionBodyHeight();
    const fallbackHeight = this.projectSections().reduce((sum, section) => sum + section.heightPx, 0);
    return Math.max(renderedHeight, fallbackHeight, this.syncedSectionRowHeight());
  }


  /**
   * セクション名インライン編集オーバーレイの上端位置を返します。
   *
   * @returns オーバーレイ上端位置
   */
  protected resolveInlineSectionEditorTop(): number {
    const editingSectionName = this.inlineSectionNameEditTarget()?.trim() ?? '';

    if (!editingSectionName) {
      return 0;
    }

    const sectionIndex = this.projectSections().findIndex((section) => section.projectName.trim() === editingSectionName);
    const fallbackTop = sectionIndex >= 0 ? this.resolveSectionFallbackTop(sectionIndex) : 0;
    return this.resolveSectionTop(editingSectionName, fallbackTop);
  }

  /**
   * セクション名インライン編集オーバーレイの最小高さを返します。
   *
   * 1 行分のセクション高さでは入力欄とボタンが収まらないため、
   * 編集時は十分な高さを確保します。
   *
   * @returns オーバーレイ最小高さ
   */
  protected resolveInlineSectionEditorMinHeight(): number {
    const editingSectionName = this.inlineSectionNameEditTarget()?.trim() ?? '';

    if (!editingSectionName) {
      return 92;
    }

    const targetSection = this.projectSections().find((section) => section.projectName.trim() === editingSectionName);
    const fallbackHeight = targetSection?.heightPx ?? this.syncedSectionRowHeight();
    return Math.max(this.resolveSectionHeight(editingSectionName, fallbackHeight), 92);
  }

  /**
   * 画面リサイズ時にセクション名インライン編集ポップオーバー位置を再計算します。
   */
  @HostListener('window:resize')
  protected handleWindowResize(): void {
    this.refreshInlineSectionEditorViewport();

    const normalizedWidth = this.clampNumber(
      this.sectionColumnWidth(),
      this.minSectionColumnWidth,
      this.resolveSectionPaneMaxWidth(),
    );

    if (normalizedWidth !== this.sectionColumnWidth()) {
      this.sectionColumnWidth.set(normalizedWidth);
    }
  }

  /**
   * 画面スクロール時にセクション名インライン編集ポップオーバー位置を再計算します。
   */
  @HostListener('window:scroll')
  protected handleWindowScroll(): void {
    this.refreshInlineSectionEditorViewport();
  }

  /**
   * 現在のタスク状態を新規ドキュメントとして初期化します。
   */
  protected async createNewDocument(): Promise<void> {
    if (this.hasTasks()) {
      const confirmed = window.confirm('現在の内容を破棄して新規作成します。よろしいですか？');

      if (!confirmed) {
        return;
      }
    }

    this.tasks.set([]);
    this.selectedFileName.set('');
    this.currentTaskDocumentPath.set('');
    this.currentExcelRoundTripContext.set(null);
    this.currentImportedTaskSourceFormat.set(null);
    this.resetSavedTaskDocumentSnapshot();
    this.errorMessages.set([]);
    this.warningMessages.set([]);
    this.loadedAt.set(null);
    this.clearTaskSelection();
    this.selectedSectionName.set(null);
    this.sectionEditDrawerOpen.set(false);
    this.sectionEditErrorMessages.set([]);
    this.taskEditDrawerOpen.set(false);
    this.taskEditErrorMessages.set([]);
    this.taskAddDrawerOpen.set(false);
    this.taskAddErrorMessages.set([]);
    this.sectionAddDrawerOpen.set(false);
    this.sectionAddErrorMessages.set([]);
    this.dateControlErrorMessage.set('');
    this.clearGantt();
    this.requestWindowTitleSync();
  }

  /**
   * 現在表示中のタスク一覧を上書き保存します。
   *
   * 保存先が未確定の場合は、名前を付けて保存へフォールバックします。
   */
  protected async saveCurrentTasksAsDocument(): Promise<void> {
    if (!this.hasTasks()) {
      return;
    }

    const currentPath = this.currentTaskDocumentPath().trim();
    const excelRoundTripContext = this.currentExcelRoundTripContext();

    if (!currentPath) {
      await this.saveCurrentTasksAsDocumentAs();
      return;
    }

    try {
      const saved = await this.saveCurrentTasksToPath(currentPath, excelRoundTripContext);

      if (saved) {
        this.markCurrentTaskDocumentAsSaved();
        this.warningMessages.set([]);
        this.errorMessages.set([]);
        this.requestWindowTitleSync();
      }
    } catch (error: unknown) {
      const message = error instanceof Error ? error.message : this.buildTaskDocumentSaveErrorMessage(currentPath);
      this.errorMessages.set([message]);
    }
  }

  /**
   * 現在表示中のタスク一覧を、選択した拡張子に合わせて名前を付けて保存します。
   */
  protected async saveCurrentTasksAsDocumentAs(): Promise<void> {
    if (!this.hasTasks()) {
      return;
    }

    const excelRoundTripContext = this.currentExcelRoundTripContext();

    try {
      const defaultFileName = this.buildDefaultTaskDocumentFileName();
      const filters = [{
        name: 'Excel',
        extensions: ['xlsx'],
      }, {
        name: 'CSV',
        extensions: ['csv'],
      }];
      const savedPath = await this.desktopIntegrationService.chooseSaveFilePath(defaultFileName, filters);

      if (!savedPath) {
        return;
      }

      const saved = await this.saveCurrentTasksToPath(savedPath, excelRoundTripContext);

      if (saved) {
        this.applySavedTaskDocumentPath(savedPath);
        this.markCurrentTaskDocumentAsSaved();
        this.warningMessages.set([]);
        this.errorMessages.set([]);
        this.requestWindowTitleSync();
      }
    } catch (error: unknown) {
      const message = error instanceof Error ? error.message : this.buildTaskDocumentSaveErrorMessage(this.buildDefaultTaskDocumentFileName());
      this.errorMessages.set([message]);
    }
  }

  /**
   * 現在表示中のタスク一覧を CSV 文字列としてクリップボードへコピーします。
   */
  protected async copyTasksToClipboard(): Promise<void> {
    if (!this.hasTasks()) {
      return;
    }

    try {
      await this.desktopIntegrationService.writeClipboardText(this.buildTasksCsvText(this.tasks()));
      this.warningMessages.set([]);
      this.errorMessages.set([]);
    } catch (error: unknown) {
      const message = error instanceof Error ? error.message : 'クリップボードへのコピーに失敗しました。';
      this.errorMessages.set([message]);
    }
  }

  /**
   * クリップボード上の CSV テキストを読み込み、タスク一覧へ反映します。
   */
  protected async importTasksFromClipboard(): Promise<void> {
    try {
      const clipboardText = (await this.desktopIntegrationService.readClipboardText()).trim();

      if (!clipboardText) {
        this.warningMessages.set(['クリップボードに読み込み可能なテキストがありません。']);
        this.errorMessages.set([]);
        return;
      }

      const clipboardValidationMessage = this.buildClipboardImportValidationMessage(clipboardText);

      if (clipboardValidationMessage) {
        this.errorMessages.set([clipboardValidationMessage]);
        this.warningMessages.set([]);
        this.showErrorDialog(clipboardValidationMessage);
        return;
      }

      this.applyImportedSources([{ csvText: clipboardText, sourceName: 'clipboard.csv', sourceType: 'csv' }]);
      this.currentTaskDocumentPath.set('');
      this.currentExcelRoundTripContext.set(null);
      this.currentImportedTaskSourceFormat.set(null);
      this.markCurrentTaskDocumentAsUnsaved();
      this.warningMessages.set([]);
      this.errorMessages.set([]);
      this.requestWindowTitleSync();
    } catch (error: unknown) {
      const message = error instanceof Error ? error.message : 'クリップボードからの読み込みに失敗しました。';
      this.errorMessages.set([message]);
      this.showErrorDialog(message);
    }
  }

  /**
   * デスクトップ版で開いたファイル一覧から、現在の保存先パスを更新します。
   *
   * 単一ファイルを開いた場合のみ、上書き保存先として記録します。
   *
   * @param openedFiles 開いたファイル一覧
   */
  private applyCurrentTaskDocumentPathFromOpenedFiles(openedFiles: readonly import('./services/desktop-integration.service').DesktopOpenedFile[]): void {
    if (openedFiles.length !== 1) {
      this.currentTaskDocumentPath.set('');
      this.requestWindowTitleSync();
      return;
    }

    const openedFile = openedFiles[0];

    if (!openedFile) {
      this.currentTaskDocumentPath.set('');
      this.requestWindowTitleSync();
      return;
    }

    this.applySavedTaskDocumentPath(openedFile.path);
  }

  /**
   * 保存済みドキュメントパスを画面状態へ反映します。
   *
   * @param path 保存済みドキュメントパス
   */
  private applySavedTaskDocumentPath(path: string): void {
    this.currentTaskDocumentPath.set(path);
    this.selectedFileName.set(this.extractFileNameFromPath(path));
    this.requestWindowTitleSync();
  }

  /**
   * 現在のタスク一覧をドキュメント保存向けの CSV 文字列へ変換します。
   *
   * @returns UTF-8 BOM 付き CSV 文字列
   */
  private buildCurrentTasksCsvText(): string {
    const csvBody = this.buildTasksCsvTextWithLevelHeaders(
      this.tasks(),
      this.resolveCurrentTaskSaveFormatProfile(this.tasks()),
    );

    return `﻿${csvBody}`;
  }


  /**
   * 現在の保存形式として利用する Lv 形式プロファイルを返します。
   *
   * @param tasks 保存対象タスク一覧
   * @returns 保存用の Lv 形式プロファイル
   */
  private resolveCurrentTaskSaveFormatProfile(tasks: readonly GuanttScopeTask[]): ImportedTaskSourceFormatProfile {
    const importedFormatProfile = this.currentImportedTaskSourceFormat();

    if (importedFormatProfile?.style === 'levelHierarchy') {
      const normalizedLevelHeaders = this.ensureMinimumLevelHierarchyHeaders(importedFormatProfile.levelHeaders ?? []);
      const headersWithoutLevelsOrId = importedFormatProfile.headers.filter(
        (header) => !this.isLevelHierarchyHeaderLabel(header) && !this.isIdHeaderLabel(header),
      );

      return {
        ...importedFormatProfile,
        headers: ['ID', ...normalizedLevelHeaders, ...headersWithoutLevelsOrId],
        levelHeaders: normalizedLevelHeaders,
      };
    }

    const exportTasks = this.getExportableTasks(tasks);
    const taskMap = new Map<string, GuanttScopeTask>(exportTasks.map((task) => [task.id, task] as const));
    const maxDepth = Math.max(
      1,
      ...exportTasks.map((task) => this.buildTaskHierarchyLabels(task, taskMap).length),
    );
    const levelHeaders = this.ensureMinimumLevelHierarchyHeaders(
      Array.from({ length: Math.min(Math.max(maxDepth, 1), 10) }, (_, index) => `Lv${index + 1}`),
    );

    return {
      style: 'levelHierarchy',
      headers: [
        'ID',
        ...levelHeaders,
        '開始日',
        '終了日',
        '種別',
        '進捗率',
        '工数',
        '担当者',
        '備考',
        '依存タスク',
        '背景色',
      ],
      levelHeaders,
    };
  }

  /**
   * CSV 文字列から Lv 形式プロファイルを組み立てます。
   *
   * @param csvText 解析対象 CSV 文字列
   * @returns 保存用の形式プロファイル
   */
  private buildLevelHierarchyFormatProfileFromCsvText(csvText: string): ImportedTaskSourceFormatProfile {
    const [headerLine = ''] = csvText.replace(/^\ufeff/u, '').split(/\r?\n/u);
    const headers = headerLine.split(',').map((header) => header.trim()).filter((header) => header.length > 0);
    const levelHeaders = headers.filter((header) => this.isLevelHierarchyHeaderLabel(header));

    return {
      style: levelHeaders.length > 0 ? 'levelHierarchy' : 'standard',
      headers,
      levelHeaders,
    };
  }

  /**
   * Lv 形式 CSV / Excel の出力ヘッダー一覧を解決します。
   *
   * @param tasks 出力対象タスク一覧
   * @param formatProfile 保存用の形式プロファイル
   * @returns 出力ヘッダー一覧
   */
  private resolveLevelHierarchyOutputHeaders(
    tasks: readonly GuanttScopeTask[],
    formatProfile: ImportedTaskSourceFormatProfile,
  ): readonly string[] {
    const exportTasks = this.getExportableTasks(tasks);
    const taskMap = new Map<string, GuanttScopeTask>(exportTasks.map((task) => [task.id, task] as const));
    const originalHeaders = formatProfile.headers.map((header) => header.trim()).filter((header) => header.length > 0);
    const originalLevelHeaders = (formatProfile.levelHeaders ?? []).map((header) => header.trim()).filter((header) => header.length > 0);
    const maxTaskDepth = exportTasks.reduce((maxDepth, task) => Math.max(maxDepth, this.buildTaskHierarchyLabels(task, taskMap).length), 1);
    const levelHeaders = this.ensureMinimumLevelHierarchyHeaders(
      originalLevelHeaders.length >= maxTaskDepth
        ? originalLevelHeaders
        : Array.from({ length: Math.max(originalLevelHeaders.length, maxTaskDepth) }, (_, index) => originalLevelHeaders[index] ?? `Lv${index + 1}`),
    );

    if (originalHeaders.length === 0) {
      return ['ID', ...levelHeaders, '開始日', '終了日'];
    }

    const headersWithoutLevelsOrId = originalHeaders.filter(
      (header) => !this.isLevelHierarchyHeaderLabel(header) && !this.isIdHeaderLabel(header),
    );
    const insertedHeaders = [...headersWithoutLevelsOrId];
    const insertionIndex = headersWithoutLevelsOrId.findIndex((header) => this.isStandardTaskNameHeaderLabel(header));

    if (insertionIndex >= 0) {
      insertedHeaders.splice(insertionIndex, 0, ...levelHeaders);
      return ['ID', ...insertedHeaders];
    }

    return ['ID', ...levelHeaders, ...insertedHeaders];
  }

  /**
   * Lv 形式保存時の見出しを最低 Lv1 ～ Lv5 まで補完します。
   *
   * @param headers 補完前の Lv 見出し一覧
   * @returns Lv5 まで補完した見出し一覧
   */
  private ensureMinimumLevelHierarchyHeaders(headers: readonly string[]): readonly string[] {
    const normalizedHeaders = headers.map((header) => header.trim()).filter((header) => header.length > 0);
    const requiredLength = Math.max(5, normalizedHeaders.length);

    return Array.from({ length: requiredLength }, (_, index) => normalizedHeaders[index] ?? `Lv${index + 1}`);
  }

  /**
   * Lv 形式で読み込んだ見出し構成に合わせて、CSV 文字列を構築します。
   *
   * @param tasks 出力対象タスク一覧
   * @param formatProfile 読み込み元形式プロファイル
   * @returns CSV 文字列
   */
  private buildTasksCsvTextWithLevelHeaders(
    tasks: readonly GuanttScopeTask[],
    formatProfile: ImportedTaskSourceFormatProfile,
  ): string {
    const exportTasks = this.getExportableTasks(tasks);
    const taskMap = new Map<string, GuanttScopeTask>(exportTasks.map((task) => [task.id, task] as const));
    const outputHeaders = this.resolveLevelHierarchyOutputHeaders(tasks, formatProfile);

    const rows = exportTasks.map((task) => {
      const hierarchyLabels = this.buildTaskHierarchyLabels(task, taskMap);

      return outputHeaders
        .map((header) => this.escapeCsvValue(this.buildLevelHierarchyCsvColumnValue(task, header, hierarchyLabels), {
          protectAgainstFormulaInjection: true,
        }))
        .join(',');
    });

    return [outputHeaders.join(','), ...rows].join('\n');
  }

  /**
   * 1 タスク分の階層ラベル一覧を返します。
   *
   * @param task 対象タスク
   * @param taskMap 編集対象タスク参照マップ
   * @returns ルートから自身までのタスク名一覧
   */
  private buildTaskHierarchyLabels(task: GuanttScopeTask, taskMap: ReadonlyMap<string, GuanttScopeTask>): readonly string[] {
    const labels: string[] = [];
    let currentTask: GuanttScopeTask | undefined = task;
    const visitedTaskIds = new Set<string>();

    while (currentTask) {
      labels.unshift(currentTask.name);
      const parentTaskId = currentTask.parentId?.trim() ?? '';

      if (!parentTaskId || visitedTaskIds.has(parentTaskId)) {
        break;
      }

      visitedTaskIds.add(parentTaskId);
      currentTask = taskMap.get(parentTaskId);
    }

    return labels;
  }

  /**
   * Lv 形式 CSV の 1 セル値を組み立てます。
   *
   * @param task 対象タスク
   * @param header 出力見出し
   * @param hierarchyLabels 階層ラベル一覧
   * @returns セル値
   */
  private buildLevelHierarchyCsvColumnValue(
    task: GuanttScopeTask,
    header: string,
    hierarchyLabels: readonly string[],
  ): string {
    const normalizedHeader = header.trim().toLowerCase().replace(/[\s_-]+/g, '');
    const levelMatch = normalizedHeader.match(/^(?:lv|level|l|階層)(10|[1-9])$/u);

    if (levelMatch) {
      const levelIndex = Number(levelMatch[1]) - 1;
      return hierarchyLabels[levelIndex] ?? '';
    }

    switch (normalizedHeader) {
      case 'id':
        return this.toOriginalTaskId(task.id);
      case 'name':
      case '名前':
      case 'タスク名':
      case 'タスク':
        return task.name;
      case 'start':
      case 'startdate':
      case '開始':
      case '開始日':
        return task.start;
      case 'end':
      case 'enddate':
      case '終了':
      case '終了日':
        return task.end;
      case 'parentid':
      case 'parent':
      case 'parenttaskid':
      case 'parenttask':
      case '親':
      case '親タスク':
        return task.parentId ? this.toOriginalTaskId(task.parentId) : '';
      case 'dependencies':
      case 'dependency':
      case '依存':
      case '依存タスク':
      case '先行':
      case '先行タスク':
        return this.toOriginalDependencies(task.dependencies);
      case 'progress':
      case '進捗':
      case '進捗率':
        return `${task.progress}`;
      case 'effort':
      case 'estimate':
      case 'hours':
      case '工数':
        return task.effort == null ? '' : `${task.effort}`;
      case 'assignee':
      case 'owner':
      case 'person':
      case '担当':
      case '担当者':
        return task.assignee?.trim() ?? '';
      case 'note':
      case 'notes':
      case 'memo':
      case 'remark':
      case 'remarks':
      case '備考':
      case 'メモ':
      case 'コメント':
        return task.note ?? '';
      case 'customclass':
      case 'class':
      case '背景色':
      case '色':
        return this.getTaskDisplayClassLabelForExport(task.custom_class);
      case 'sortorder':
      case 'order':
      case 'sequence':
      case '表示順':
      case '順序':
        return task.sortOrder == null ? '' : `${task.sortOrder}`;
      case 'isexpanded':
      case 'expanded':
      case 'open':
      case '展開':
      case '展開状態':
        return task.isExpanded === false ? 'false' : 'true';
      case 'type':
      case 'tasktype':
      case 'kind':
      case 'category':
      case '種別':
      case '分類':
        return this.normalizeTaskType(task.type);
      default:
        return '';
    }
  }

  /**
   * ラウンドトリップ保存向けに Lv 列値を組み立てます。
   *
   * @param task 対象タスク
   * @param tasks 現在のエクスポート対象タスク一覧
   * @returns Lv 列値一覧
   */
  private buildExcelRoundTripLevelFieldValues(
    task: GuanttScopeTask,
    tasks: readonly GuanttScopeTask[],
  ): Partial<Record<ImportedExcelRoundTripField, string>> {
    const taskMap = new Map<string, GuanttScopeTask>(tasks.map((currentTask) => [currentTask.id, currentTask] as const));
    const hierarchyLabels = this.buildTaskHierarchyLabels(task, taskMap);
    const levelFieldValues: Partial<Record<ImportedExcelRoundTripField, string>> = {};

    hierarchyLabels.forEach((label, index) => {
      const levelNumber = index + 1;

      if (levelNumber > 10) {
        return;
      }

      levelFieldValues[`level${levelNumber}` as ImportedExcelRoundTripField] = label;
    });

    return levelFieldValues;
  }

  /**
   * 見出しが Lv 形式かどうかを判定します。
   *
   * @param header 判定対象見出し
   * @returns Lv 形式の場合は true
   */
  private isLevelHierarchyHeaderLabel(header: string): boolean {
    return /^(?:lv|level|l|階層)(10|[1-9])$/u.test(header.trim().toLowerCase().replace(/[\s_-]+/g, ''));
  }

  /**
   * 見出しがタスク名列かどうかを判定します。
   *
   * @param header 判定対象見出し
   * @returns タスク名列の場合は true
   */
  private isStandardTaskNameHeaderLabel(header: string): boolean {
    return ['name', '名前', 'タスク名', 'タスク'].includes(header.trim());
  }

  /**
   * 見出しが ID 列かどうかを判定します。
   *
   * @param header 判定対象見出し
   * @returns ID 列の場合は true
   */
  private isIdHeaderLabel(header: string): boolean {
    return header.trim().toLowerCase() === 'id';
  }

  /**
   * 現在のタスク一覧を Lv 形式 Excel ワークブック定義へ変換します。
   *
   * @param tasks 出力対象タスク一覧
   * @returns Lv 形式 Excel ワークブック定義
   */
  private buildCurrentTasksExcelWorkbookDefinition(tasks: readonly GuanttScopeTask[]): TaskExcelWorkbookDefinition {
    const exportTasks = this.getExportableTasks(tasks);
    const taskMap = new Map<string, GuanttScopeTask>(exportTasks.map((task) => [task.id, task] as const));
    const formatProfile = this.resolveCurrentTaskSaveFormatProfile(tasks);
    const outputHeaders = this.resolveLevelHierarchyOutputHeaders(tasks, formatProfile);
    const taskWorksheet: TaskExcelWorksheetDefinition = {
      sheetName: 'タスク一覧',
      columns: outputHeaders.map((header) => this.buildLevelHierarchyExcelColumnDefinition(header)),
      headerCells: outputHeaders.map((header) => this.createTextExcelCell(header)),
      dataRows: exportTasks.map((task) => {
        const hierarchyLabels = this.buildTaskHierarchyLabels(task, taskMap);
        return outputHeaders.map((header) => this.buildLevelHierarchyExcelCell(task, header, hierarchyLabels));
      }),
    };
    const viewPresetWorksheet = this.buildViewPresetExcelWorksheetDefinition();

    return {
      ...taskWorksheet,
      sheets: [taskWorksheet, viewPresetWorksheet],
    };
  }

  /**
   * Lv 形式 Excel の列定義を返します。
   *
   * @param header 列見出し
   * @returns 列定義
   */
  private buildLevelHierarchyExcelColumnDefinition(header: string): TaskExcelColumnDefinition {
    const normalizedHeader = header.trim().toLowerCase().replace(/[\s_-]+/g, '');

    if (/^(?:lv|level|l|階層)(10|[1-9])$/u.test(normalizedHeader)) {
      return { header, width: 20 };
    }

    switch (normalizedHeader) {
      case '開始日':
      case '開始':
      case 'start':
      case 'startdate':
      case '終了日':
      case '終了':
      case 'end':
      case 'enddate':
        return { header, width: 14 };
      case '種別':
      case 'type':
      case 'tasktype':
      case 'kind':
      case 'category':
        return { header, width: 12, validationOptions: ['task', 'milestone'] };
      case '進捗率':
      case '進捗':
      case 'progress':
        return { header, width: 10 };
      case '工数':
      case 'effort':
      case 'estimate':
      case 'hours':
        return { header, width: 10 };
      case '担当者':
      case '担当':
      case 'assignee':
      case 'owner':
      case 'person':
        return { header, width: 16 };
      case '備考':
      case 'メモ':
      case 'コメント':
      case 'note':
      case 'notes':
      case 'memo':
      case 'remark':
      case 'remarks':
        return { header, width: 32 };
      case '依存タスク':
      case '依存':
      case '先行タスク':
      case '先行':
      case 'dependencies':
      case 'dependency':
        return { header, width: 20 };
      case '背景色':
      case '色':
      case 'class':
      case 'customclass':
        return {
          header,
          width: 20,
          validationOptions: ['', ...this.baseTaskDisplayClassOptions.filter((option) => option.value !== '').map((option) => option.label)],
        };
      default:
        return { header, width: 16 };
    }
  }

  /**
   * Lv 形式 Excel のセル定義を返します。
   *
   * @param task 対象タスク
   * @param header 列見出し
   * @param hierarchyLabels 階層ラベル一覧
   * @returns セル定義
   */
  private buildLevelHierarchyExcelCell(
    task: GuanttScopeTask,
    header: string,
    hierarchyLabels: readonly string[],
  ): TaskExcelCellDefinition {
    const cellValue = this.buildLevelHierarchyCsvColumnValue(task, header, hierarchyLabels);
    const normalizedHeader = header.trim().toLowerCase().replace(/[\s_-]+/g, '');

    switch (normalizedHeader) {
      case '開始日':
      case '開始':
      case 'start':
      case 'startdate':
      case '終了日':
      case '終了':
      case 'end':
      case 'enddate':
        return this.createDateExcelCell(cellValue);
      case '進捗率':
      case '進捗':
      case 'progress':
        return this.createNumberExcelCell(Number(cellValue || '0'));
      case '工数':
      case 'effort':
      case 'estimate':
      case 'hours':
        return this.createOptionalNumberExcelCell(cellValue === '' ? undefined : Number(cellValue));
      default:
        return this.createTextExcelCell(cellValue, ['備考', 'メモ', 'コメント', 'note', 'notes', 'memo', 'remark', 'remarks'].includes(normalizedHeader));
    }
  }

  /**
   * 現在のタスク一覧を、元の Excel ブックへ書き戻すための xlsx バッファへ変換します。
   *
   * @param context ラウンドトリップ保存情報
   * @returns 書き戻し後の xlsx バッファ
   */
  private async buildCurrentExcelRoundTripWorkbookBuffer(context: ImportedExcelRoundTripContext): Promise<ArrayBuffer> {
    return await this.taskExcelRoundTripService.buildWorkbookBuffer(
      context,
      this.buildCurrentExcelRoundTripRows(this.getExportableTasks(this.tasks())),
    );
  }

  /**
   * 現在のタスク一覧を、Excel ラウンドトリップ保存用の行一覧へ変換します。
   *
   * @param tasks 変換対象タスク一覧
   * @returns ラウンドトリップ保存用の行一覧
   */
  private buildCurrentExcelRoundTripRows(tasks: readonly GuanttScopeTask[]): readonly ExcelRoundTripTaskRow[] {
    return tasks.map((task) => ({
      fieldValues: {
        id: this.toOriginalTaskId(task.id),
        parentId: task.parentId ? this.toOriginalTaskId(task.parentId) : '',
        ...this.buildExcelRoundTripLevelFieldValues(task, tasks),
        sortOrder: task.sortOrder ?? null,
        name: task.name,
        start: task.start,
        end: task.end,
        isExpanded: task.isExpanded !== false,
        type: this.normalizeTaskType(task.type),
        progress: task.progress,
        effort: task.effort ?? null,
        assignee: task.assignee?.trim() ?? '',
        note: task.note ?? '',
        dependencies: this.toOriginalDependencies(task.dependencies),
        customClass: this.getTaskDisplayClassLabelForExport(task.custom_class),
        section: task.section?.trim() ?? '',
      },
    }));
  }

  /**
   * ラウンドトリップ保存時の既定ファイル名を返します。
   *
   * @param context ラウンドトリップ保存情報
   * @returns 既定ファイル名
   */
  private buildRoundTripExcelFileName(context: ImportedExcelRoundTripContext): string {
    const currentPath = this.currentTaskDocumentPath().trim();

    if (currentPath.toLowerCase().endsWith('.xlsx')) {
      return this.extractFileNameFromPath(currentPath);
    }

    const sourceFileName = context.sourceFileName.trim();

    if (sourceFileName.toLowerCase().endsWith('.xlsx')) {
      return sourceFileName;
    }

    return this.buildExcelFileName();
  }


  /**
   * 現在の保存状態から、名前を付けて保存時の既定ファイル名を返します。
   *
   * @returns 既定ファイル名
   */
  private buildDefaultTaskDocumentFileName(): string {
    const currentPath = this.currentTaskDocumentPath().trim();

    if (currentPath.length > 0) {
      return this.buildExcelPreferredFileName(this.extractFileNameFromPath(currentPath));
    }

    return this.buildExcelFileName();
  }

  /**
   * 保存ダイアログで Excel を既定にするため、候補ファイル名を .xlsx 優先へ正規化します。
   *
   * @param fileName 元の候補ファイル名
   * @returns Excel 優先の候補ファイル名
   */
  private buildExcelPreferredFileName(fileName: string): string {
    const trimmedFileName = fileName.trim();

    if (trimmedFileName.length === 0) {
      return this.buildExcelFileName();
    }

    if (trimmedFileName.toLowerCase().endsWith('.xlsx')) {
      return trimmedFileName;
    }

    return trimmedFileName.replace(/\.[^./\\]+$/u, '') + '.xlsx';
  }

  /**
   * 指定したパスが Excel 保存先かどうかを判定します。
   *
   * @param path 判定対象パス
   * @returns Excel 保存先の場合は true
   */
  private isExcelDocumentPath(path: string): boolean {
    return path.trim().toLowerCase().endsWith('.xlsx');
  }

  /**
   * 指定パスの拡張子に合わせて、現在のタスク一覧を書き込みます。
   *
   * @param path 保存先パス
   * @param excelRoundTripContext 単一 Excel 読み込み時の書き戻し情報
   * @returns 保存できた場合は true
   */
  private async saveCurrentTasksToPath(
    path: string,
    _excelRoundTripContext: ImportedExcelRoundTripContext | null,
  ): Promise<boolean> {
    if (this.isExcelDocumentPath(path)) {
      const workbookBuffer = await this.taskExcelExportService.buildWorkbookBuffer(
        this.buildCurrentTasksExcelWorkbookDefinition(this.tasks()),
      );

      if (this.desktopIntegrationService.isTauriRuntime()) {
        return await this.desktopIntegrationService.saveBinaryFileToPath(path, workbookBuffer);
      }

      return await this.desktopIntegrationService.saveBinaryFile(this.extractFileNameFromPath(path), workbookBuffer, {
        mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        filters: [
          {
            name: 'Excel',
            extensions: ['xlsx'],
          },
        ],
      });
    }

    const csvText = this.buildCurrentTasksCsvText();

    if (this.desktopIntegrationService.isTauriRuntime()) {
      return await this.desktopIntegrationService.saveTextFileToPath(path, csvText);
    }

    return await this.desktopIntegrationService.saveTextFile(this.extractFileNameFromPath(path), csvText, {
      mimeType: 'text/csv;charset=utf-8',
      filters: [
        {
          name: 'CSV',
          extensions: ['csv'],
        },
      ],
    });
  }

  /**
   * 保存先パスから、表示用の保存エラーメッセージを組み立てます。
   *
   * @param path 保存先パス
   * @returns 保存エラーメッセージ
   */
  private buildTaskDocumentSaveErrorMessage(path: string): string {
    return this.isExcelDocumentPath(path)
      ? 'Excel ファイルの保存に失敗しました。'
      : 'CSV ファイルの保存に失敗しました。';
  }

  /**
   * 単一 Excel 読み込み時だけ、元ブックへ書き戻す情報を保持します。
   *
   * @param sources 読み込み済みソース一覧
   */
  private applyImportedExcelRoundTripContext(sources: ReadonlyArray<ImportedTaskSource>): void {
    if (sources.length !== 1) {
      this.currentExcelRoundTripContext.set(null);
      this.currentImportedTaskSourceFormat.set(null);
      return;
    }

    const source = sources[0];
    this.currentExcelRoundTripContext.set(source?.sourceType === 'excel' ? source.excelRoundTripContext ?? null : null);
    this.currentImportedTaskSourceFormat.set(source?.formatProfile ?? null);
  }

  /**
   * 現在のタスク状態を保存済みとして扱い、比較用スナップショットを更新します。
   */
  private markCurrentTaskDocumentAsSaved(): void {
    this.savedTaskDocumentSnapshot.set(this.hasTasks() ? this.buildCurrentTasksCsvText() : '');
    this.requestWindowTitleSync();
  }

  /**
   * 現在のタスク状態を未保存として扱うため、比較用スナップショットを空に戻します。
   */
  private markCurrentTaskDocumentAsUnsaved(): void {
    this.savedTaskDocumentSnapshot.set('');
    this.requestWindowTitleSync();
  }

  /**
   * 比較用スナップショットを初期化します。
   */
  private resetSavedTaskDocumentSnapshot(): void {
    this.savedTaskDocumentSnapshot.set('');
    this.requestWindowTitleSync();
  }

  /**
   * クリップボードから読み込むテキストが想定フォーマットかどうかを検証します。
   *
   * @param clipboardText クリップボード上のテキスト
   * @returns 読み込めない場合のエラーメッセージ。読み込める場合は null
   */
  private buildClipboardImportValidationMessage(clipboardText: string): string | null {
    const parseResult = this.guanttScopeService.parse(clipboardText);

    if (parseResult.tasks.length > 0) {
      return null;
    }

    const firstErrorMessage = parseResult.errors[0]?.message?.trim();

    if (firstErrorMessage) {
      return `クリップボードの内容を読み込めませんでした。${firstErrorMessage}`;
    }

    const firstWarningMessage = parseResult.warnings[0]?.trim();

    if (firstWarningMessage) {
      return `クリップボードの内容を読み込めませんでした。${firstWarningMessage}`;
    }

    return 'クリップボードの内容を読み込めませんでした。CSV の列構成と内容を確認してください。';
  }

  /**
   * エラーダイアログを表示します。
   *
   * @param message 表示するメッセージ
   */
  private showErrorDialog(message: string): void {
    window.alert(message);
  }

  /**
   * ウィンドウタイトルを現在状態へ同期します。
   *
   * @param nextTitle 反映するウィンドウタイトル
   */
  private async applyWindowTitle(nextTitle: string): Promise<void> {
    if (this.lastAppliedWindowTitle === nextTitle) {
      return;
    }

    // ブラウザの document.title は常に最新状態へ揃えます。
    document.title = nextTitle;

    if (!this.isDesktopApp) {
      this.lastAppliedWindowTitle = nextTitle;
      return;
    }

    try {
      // Tauri 2 では JS の window.setTitle が権限設定の影響を受けるため、
      // Rust コマンド経由でメインウィンドウタイトルを更新します。
      await invoke('set_window_title', { title: nextTitle });
    } catch (error) {
      // Tauri 側の反映に失敗した場合でも、document.title は更新済みのため処理を継続します。
      console.error('ウィンドウタイトルの更新に失敗しました。', error);
    }

    this.lastAppliedWindowTitle = nextTitle;
  }

  /**
   * 現在状態からウィンドウタイトルを即時再反映します。
   *
   * メニュー操作や Tauri のコールバック起点では、効果反映タイミングを明示したほうが安定するため、
   * タイトルへ影響する状態変更直後にこのメソッドを呼び出します。
   */
  private requestWindowTitleSync(): void {
    queueMicrotask(() => {
      void this.applyWindowTitle(this.windowTitleText());
    });
  }

  /**
   * ファイルパス文字列から末尾のファイル名だけを取り出します。
   *
   * @param path ファイルパス
   * @returns ファイル名
   */
  private extractFileNameFromPath(path: string): string {
    const normalizedPath = path.trim();

    if (!normalizedPath) {
      return '';
    }

    const pathSegments = normalizedPath.split(/[\\/]+/);
    return pathSegments[pathSegments.length - 1] ?? normalizedPath;
  }


  /**
   * ユーザーがファイルを選択した際の処理です。
   * CSV / Excel を拡張子で判定し、複数ファイルは 1 つのガントチャートへまとめて表示します。
   *
   * @param event ファイル選択イベント
   */
  protected async onFileSelected(event: Event): Promise<void> {
    const inputElement = event.target as HTMLInputElement | null;
    const files = Array.from(inputElement?.files ?? []);

    // ファイル未選択なら何もしません。
    if (files.length === 0) {
      return;
    }

    try {
      const imported = await this.importTaskFiles(files);

      if (imported) {
        this.currentTaskDocumentPath.set('');
        this.markCurrentTaskDocumentAsSaved();
        this.requestWindowTitleSync();
      }
    } finally {
      // 同じファイルを再選択しても change が発火するよう入力値をクリアします。
      if (inputElement) {
        inputElement.value = '';
      }
    }
  }

  /**
   * Tauri 版でファイル選択ボタンを押下した際の処理です。
   */
  protected async openTaskFilesFromDesktop(): Promise<void> {
    const openedFiles = await this.desktopIntegrationService.openTaskFilesWithMetadata();

    // キャンセル時は何もしません。
    if (openedFiles.length === 0) {
      return;
    }

    const imported = await this.importTaskFiles(openedFiles.map((openedFile) => openedFile.file));

    if (imported) {
      this.applyCurrentTaskDocumentPathFromOpenedFiles(openedFiles);
      this.markCurrentTaskDocumentAsSaved();
      this.requestWindowTitleSync();
    }
  }

  /**
   * 指定された CSV / Excel ファイル一覧を読み込みます。
   *
   * @param files 読み込むファイル一覧
   * @returns 正常に読み込めた場合は true
   */
  private async importTaskFiles(files: readonly File[]): Promise<boolean> {
    try {
      const excelSheetSelections = await this.resolveExcelSheetSelections(files);

      if (excelSheetSelections === null) {
        return false;
      }

      // ファイル種別を判定しながら、CSV 解析向けソース一覧へ変換します。
      const importResult = await this.taskFileImportService.importFiles(files, excelSheetSelections);

      if (!importResult.success) {
        this.tasks.set([]);
        this.selectedFileName.set('');
        this.currentTaskDocumentPath.set('');
        this.currentExcelRoundTripContext.set(null);
        this.currentImportedTaskSourceFormat.set(null);
        this.resetSavedTaskDocumentSnapshot();
        this.errorMessages.set(importResult.errorMessages);
        this.warningMessages.set(importResult.warnings);
        this.clearGantt();
        this.requestWindowTitleSync();
        return false;
      }

      // 単一 Excel 読み込み時だけ、元ブックへ書き戻すための情報を保持します。
      this.applyImportedExcelRoundTripContext(importResult.sources);

      // 正常に読めたソース一覧をまとめて解析・描画します。
      this.applyImportedSources(importResult.sources, importResult.warnings);

      // Excel 内に表示プリセットシートが含まれている場合は、タスク読込後に適用します。
      if (importResult.viewPresetSheetSources && importResult.viewPresetSheetSources.length > 0) {
        this.applyImportedViewPresetSheets(importResult.viewPresetSheetSources);
      }

      return true;
    } catch (error: unknown) {
      const message = error instanceof Error ? error.message : 'ファイルの読み込みに失敗しました。';
      this.tasks.set([]);
      this.selectedFileName.set('');
      this.currentTaskDocumentPath.set('');
      this.currentExcelRoundTripContext.set(null);
      this.currentImportedTaskSourceFormat.set(null);
      this.resetSavedTaskDocumentSnapshot();
      this.errorMessages.set([message]);
      this.warningMessages.set([]);
      this.clearGantt();
      this.requestWindowTitleSync();
      return false;
    }
  }

  /**
   * Excel ファイルごとのシート選択結果を解決します。
   *
   * @param files 読み込み対象ファイル一覧
   * @returns 選択結果。キャンセル時は null
   */
  private async resolveExcelSheetSelections(files: ReadonlyArray<File>): Promise<ReadonlyMap<File, SelectedExcelImportSheets> | null> {
    const excelSheetSelections = new Map<File, SelectedExcelImportSheets>();

    for (const file of files) {
      if (this.taskFileImportService.detectFileType(file.name) !== 'excel') {
        continue;
      }

      const sheetNames = await this.taskFileImportService.listExcelSheetNames(file);

      if (sheetNames.length === 0) {
        throw new Error(`${file.name}: Excel ファイルに読み込み可能なシートがありません。`);
      }

      if (sheetNames.length === 1) {
        excelSheetSelections.set(file, {
          taskSheetName: sheetNames[0] ?? '',
          viewPresetSheetName: '',
        });
        continue;
      }

      const selectedSheets = await this.openExcelSheetSelectionDialog(file.name, sheetNames);

      if (!selectedSheets) {
        this.warningMessages.set([`${file.name}: シート選択をキャンセルしたため、読み込みを中止しました。`]);
        this.errorMessages.set([]);
        return null;
      }

      excelSheetSelections.set(file, selectedSheets);
    }

    return excelSheetSelections;
  }

  /**
   * Excel シート選択ダイアログを開き、利用者の選択結果を待機します。
   *
   * @param fileName 対象ファイル名
   * @param sheetNames 選択可能なシート名一覧
   * @returns 選択結果。キャンセル時は null
   */
  private async openExcelSheetSelectionDialog(fileName: string, sheetNames: readonly string[]): Promise<SelectedExcelImportSheets | null> {
    const defaultTaskSheetName = this.guessDefaultTaskSheetName(sheetNames);
    const defaultViewPresetSheetName = this.guessDefaultViewPresetSheetName(sheetNames, defaultTaskSheetName);

    this.excelSheetSelectionFileName.set(fileName);
    this.excelSheetSelectionOptions.set(sheetNames);
    this.selectedExcelSheetName.set(defaultTaskSheetName);
    this.selectedExcelViewPresetSheetName.set(defaultViewPresetSheetName);
    this.excelSheetSelectionDialogOpen.set(true);

    return new Promise<SelectedExcelImportSheets | null>((resolve) => {
      this.excelSheetSelectionResolver = resolve;
    });
  }


  /**
   * シート名一覧から、既定で選択するタスクシート名を推定します。
   *
   * @param sheetNames 候補シート名一覧
   * @returns 既定のタスクシート名
   */
  private guessDefaultTaskSheetName(sheetNames: readonly string[]): string {
    return this.findBestMatchingSheetName(sheetNames, [
      { keyword: 'タスク一覧', score: 100 },
      { keyword: 'タスク', score: 80 },
      { keyword: 'wbs', score: 70 },
      { keyword: 'schedule', score: 60 },
      { keyword: '計画', score: 60 },
      { keyword: '工程', score: 50 },
      { keyword: 'gantt', score: 50 },
      { keyword: '進捗', score: 40 },
      { keyword: 'tasks', score: 40 },
      { keyword: 'task', score: 35 },
    ]) ?? (sheetNames[0] ?? '');
  }

  /**
   * シート名一覧から、既定で選択する表示プリセットシート名を推定します。
   *
   * @param sheetNames 候補シート名一覧
   * @param selectedTaskSheetName 選択済みタスクシート名
   * @returns 既定の表示プリセットシート名。見つからない場合は空文字列
   */
  private guessDefaultViewPresetSheetName(sheetNames: readonly string[], selectedTaskSheetName: string): string {
    return this.findBestMatchingSheetName(
      sheetNames.filter((sheetName) => sheetName.trim() !== selectedTaskSheetName.trim()),
      [
        { keyword: '表示プリセット', score: 100 },
        { keyword: 'viewpreset', score: 95 },
        { keyword: 'preset', score: 80 },
        { keyword: 'プリセット', score: 80 },
        { keyword: '表示設定', score: 70 },
        { keyword: 'view', score: 50 },
      ],
    ) ?? '';
  }

  /**
   * シート名一覧から、キーワードに最も合う候補を返します。
   *
   * @param sheetNames 候補シート名一覧
   * @param keywordScores キーワードとスコア一覧
   * @returns 最適候補。見つからない場合は null
   */
  private findBestMatchingSheetName(
    sheetNames: readonly string[],
    keywordScores: readonly { readonly keyword: string; readonly score: number }[],
  ): string | null {
    const candidates = sheetNames
      .map((sheetName) => {
        const normalizedSheetName = sheetName.trim().toLowerCase().replace(/[\s_-]+/g, '');
        let score = 0;

        keywordScores.forEach((keywordScore) => {
          if (normalizedSheetName.includes(keywordScore.keyword)) {
            score = Math.max(score, keywordScore.score);
          }
        });

        return {
          sheetName,
          score,
        };
      })
      .filter((candidate) => candidate.score > 0);

    if (candidates.length <= 0) {
      return null;
    }

    const bestMatch = candidates.reduce((currentBest, candidate) => {
      if (candidate.score > currentBest.score) {
        return candidate;
      }

      return currentBest;
    });

    return bestMatch.sheetName;
  }

  /**
   * Excel シート選択ダイアログのタスクシート選択値変更時に呼び出されます。
   *
   * @param sheetName 新しいシート名
   */
  protected onSelectedExcelSheetNameChanged(sheetName: string): void {
    this.selectedExcelSheetName.set(sheetName);

    // 同じシートを表示プリセット用にも選んだ場合は、自動的に未選択へ戻します。
    if (this.selectedExcelViewPresetSheetName().trim() === sheetName.trim()) {
      this.selectedExcelViewPresetSheetName.set('');
    }
  }

  /**
   * Excel シート選択ダイアログの表示プリセットシート選択値変更時に呼び出されます。
   *
   * @param sheetName 新しいシート名。空文字列時は読み込みません。
   */
  protected onSelectedExcelViewPresetSheetNameChanged(sheetName: string): void {
    this.selectedExcelViewPresetSheetName.set(sheetName);
  }

  /**
   * Excel シート選択を確定します。
   */
  protected confirmExcelSheetSelection(): void {
    const selectedTaskSheetName = this.selectedExcelSheetName().trim();
    const selectedViewPresetSheetName = this.selectedExcelViewPresetSheetName().trim();

    if (!selectedTaskSheetName) {
      return;
    }

    if (selectedViewPresetSheetName && selectedViewPresetSheetName === selectedTaskSheetName) {
      return;
    }

    this.resolveExcelSheetSelection({
      taskSheetName: selectedTaskSheetName,
      viewPresetSheetName: selectedViewPresetSheetName,
    });
  }

  /**
   * Excel シート選択をキャンセルします。
   */
  protected cancelExcelSheetSelection(): void {
    this.resolveExcelSheetSelection(null);
  }

  /**
   * Excel シート選択ダイアログの待機を解決し、状態を初期化します。
   *
   * @param selection 選択結果
   */
  private resolveExcelSheetSelection(selection: SelectedExcelImportSheets | null): void {
    const resolver = this.excelSheetSelectionResolver;
    this.excelSheetSelectionResolver = null;
    this.excelSheetSelectionDialogOpen.set(false);
    this.excelSheetSelectionFileName.set('');
    this.excelSheetSelectionOptions.set([]);
    this.selectedExcelSheetName.set('');
    this.selectedExcelViewPresetSheetName.set('');

    resolver?.(selection);
  }

  /**
   * 同梱しているサンプル CSV を読み込みます。
   */
  protected async loadSample(): Promise<void> {
    try {
      // assets 配下のサンプル CSV を取得します。
      const response = await fetch('assets/guantt-scope-sample-tasks.csv');

      if (!response.ok) {
        throw new Error('sample load failed');
      }

      const csvText = await response.text();

      // サンプルデータを通常ファイルと同じ流れで反映します。
      this.applyImportedSources([{
        csvText,
        sourceName: 'guantt-scope-sample-tasks.csv',
        sourceType: 'csv',
        formatProfile: this.buildLevelHierarchyFormatProfileFromCsvText(csvText),
      }]);
      this.currentTaskDocumentPath.set('');
      this.currentExcelRoundTripContext.set(null);
      this.currentImportedTaskSourceFormat.set(this.buildLevelHierarchyFormatProfileFromCsvText(csvText));
      this.markCurrentTaskDocumentAsUnsaved();
      this.requestWindowTitleSync();
    } catch {
      // サンプル読込失敗時のメッセージを表示します。
      this.warningMessages.set(['サンプル CSV の読み込みに失敗しました。']);
    }
  }

  /**
   * 表示粒度変更時の処理です。
   *
   * @param viewMode 新しい表示粒度
   */
  protected onViewModeChanged(viewMode: GanttViewMode): void {
    // 画面左上で変更した表示粒度を、画面状態と選択中プリセットへ反映します。
    this.setCurrentViewMode(viewMode, { synchronizeSelectedPreset: true, refreshRenderedChart: true });
  }

  /**
   * タスク表示モード変更時の処理です。
   *
   * @param mode 新しい表示モード
   */
  protected onTaskPresentationModeChanged(mode: TaskPresentationMode): void {
    // 画面左上で変更した表示モードを、画面状態と選択中プリセットへ反映します。
    this.taskPresentationMode.set(mode);
    this.synchronizeSelectedViewPresetTaskPresentationMode(mode);
    this.syncSelectionWithCurrentTaskPresentationMode();

    if (!this.hasTasks()) {
      return;
    }

    this.renderGantt();
  }

  /**
   * 表示する階層の変更時に呼び出される処理です。
   *
   * @param value 入力値
   */
  protected onCustomerVisibleTaskLevelChanged(value: number | string): void {
    const numericValue = typeof value === 'number' ? value : Number(value);
    const normalizedValue = Number.isFinite(numericValue) && numericValue >= 0
      ? Math.floor(numericValue)
      : 0;

    this.customerVisibleTaskLevel.set(normalizedValue);
    this.syncSelectionWithCurrentTaskPresentationMode();

    if (!this.hasTasks()) {
      return;
    }

    this.renderGantt();
  }

  /**
   * 読み取り専用フラグ変更時の処理です。
   *
   * @param readonlyMode 新しい読み取り専用フラグ
   */
  protected onReadonlyChanged(readonlyMode: boolean): void {
    // 画面状態を更新します。
    this.readonlyMode.set(readonlyMode);

    // タスク未読込時は再描画不要です。
    if (!this.hasTasks()) {
      return;
    }

    // update_options() だけで状態を切り替えると、ライブラリが設定した高さ補正が
    // 徐々に積み上がり、チャートが縦に伸びていくことがあるため、
    // 読み取り専用切替時は常に描画し直して高さを初期化します。
    this.renderGantt();
  }

  /**
   * 表示開始日入力時の処理です。
   *
   * @param value 入力値
   */
  protected onDisplayStartDateChanged(value: string): void {
    this.displayStartDate.set(value);
    this.applyDateControlChangeToChart('range');
  }

  /**
   * 表示終了日入力時の処理です。
   *
   * @param value 入力値
   */
  protected onDisplayEndDateChanged(value: string): void {
    this.displayEndDate.set(value);
    this.applyDateControlChangeToChart('range');
  }

  /**
   * 青線で表す基準日入力時の処理です。
   *
   * @param value 入力値
   */
  protected onReferenceDateChanged(value: string): void {
    this.referenceDate.set(value);
    this.applyDateControlChangeToChart('reference');
  }

  /**
   * 四半期表示の起点月変更時の処理です。
   *
   * @param value 入力値
   */
  protected onQuarterStartMonthChanged(value: number | string): void {
    const parsedValue = Number(value);

    // 1〜12 の範囲外は不正値として無視します。
    if (!Number.isInteger(parsedValue) || parsedValue < 1 || parsedValue > 12) {
      return;
    }

    this.quarterStartMonth.set(parsedValue);

    // タスク未読込時は、画面状態の更新だけで十分です。
    if (!this.hasTasks()) {
      return;
    }

    // update_options() と change_view_mode() の組み合わせでは、
    // ライブラリが保持する gantt-container の高さ補正が残り、
    // 四半期起点月の変更時に縦スクロールバーが現れることがあります。
    // そのため、起点月変更時も常に描き直して高さを初期化します。
    this.renderGantt();
  }

  /**
   * 基準日マーカー表示チェックボックス変更時の処理です。
   *
   * @param value 入力値
   */
  protected onShowReferenceDateMarkerChanged(value: boolean): void {
    this.showReferenceDateMarker.set(!!value);
    this.updateReferenceDateMarker();
  }

  /**
   * イナズマ線表示トグル変更時の処理です。
   *
   * @param value 入力値
   */
  protected onShowProgressLineChanged(value: boolean): void {
    this.showProgressLine.set(!!value);
    this.updateReferenceDateMarker();
  }

  /**
   * 詳細バー表示トグル変更時の処理です。
   *
   * @param value 入力値
   */
  protected onShowTaskDetailBarChanged(value: boolean): void {
    this.showTaskDetailBar.set(!!value);
  }

  /**
   * 入力された日付条件を画面へ反映します。
   */
  protected applyDisplayDateSettings(): void {
    // タスク未読込時は適用対象がないため何もしません。
    if (!this.hasTasks()) {
      return;
    }

    // 日付入力の妥当性を先に確認します。
    const validationMessage = this.validateDateControls();
    this.dateControlErrorMessage.set(validationMessage);

    // 入力に問題がある場合は再描画を行いません。
    if (validationMessage) {
      return;
    }

    // 表示期間変更時に既存インスタンスへ render() を繰り返すと、
    // Frappe Gantt が内部で保持する高さ計算が積み上がり、
    // 画面全体が縦に伸びて見えることがあります。
    // そのため、日付設定の反映時はガントを新規描画し直して高さをリセットします。
    this.renderGantt();
  }

  /**
   * 日付系入力欄の変更内容を即座にガントチャートへ反映します。
   *
   * @param changeType 変更種別。表示期間変更時は再描画、基準日変更時はマーカー更新を行います。
   */
  private applyDateControlChangeToChart(changeType: 'range' | 'reference'): void {
    // タスク未読込時は画面状態だけ更新します。
    if (!this.hasTasks()) {
      return;
    }

    const validationMessage = this.validateDateControls();
    this.dateControlErrorMessage.set(validationMessage);

    // 入力に問題がある場合は現在表示を維持し、エラーだけ表示します。
    if (validationMessage) {
      return;
    }

    // 表示期間変更時はガント全体を描き直し、基準日変更時は基準日線とイナズマ線だけ更新します。
    if (changeType === 'range') {
      this.renderGantt();
      return;
    }

    this.updateReferenceDateMarker();
  }

  /**
   * 現在表示中のガントチャートを SVG ファイルとしてダウンロードします。
   */
  protected async downloadGanttAsSvg(): Promise<void> {
    const hostElement = this.ganttHost?.nativeElement;

    // 描画先が存在しない場合は何もしません。
    if (!hostElement) {
      return;
    }

    const sourceSvgElement = hostElement.querySelector('svg');

    // SVG 要素が存在しない場合はダウンロード対象がないため終了します。
    if (!(sourceSvgElement instanceof SVGSVGElement)) {
      return;
    }

    // 画面表示中の SVG を複製し、保存用の属性を補完します。
    const exportSvgElement = sourceSvgElement.cloneNode(true) as SVGSVGElement;
    exportSvgElement.setAttribute('xmlns', 'http://www.w3.org/2000/svg');
    exportSvgElement.setAttribute('xmlns:xlink', 'http://www.w3.org/1999/xlink');
    exportSvgElement.setAttribute('version', '1.1');

    // SVG 出力では編集ハンドルなどの操作要素を含めないよう除去します。
    this.removeInteractiveElementsFromExportSvg(exportSvgElement);

    // 単体 SVG として開いた際に配色が失われないよう、画面上のスタイルを埋め込みます。
    this.embedSvgStyles(exportSvgElement);

    // SVG 外側に重ね描画している基準日マーカーも、保存用 SVG へ描き込みます。
    this.appendReferenceMarkerToExportSvg(exportSvgElement, sourceSvgElement);

    // 進捗率から算出したイナズマ線も保存用 SVG へ描き込みます。
    this.appendProgressLineToExportSvg(exportSvgElement, sourceSvgElement);

    // Frappe Gantt が HTML 側へ描画しているヘッダー日付も、保存用 SVG へ転記します。
    this.appendHeaderTextsToExportSvg(exportSvgElement, sourceSvgElement);

    // 左側セクション列も含めて保存できるよう、SVG 左側へ統合します。
    this.appendSectionPanelToExportSvg(exportSvgElement, sourceSvgElement);

    // PowerPoint など一部ビューアではベースライン解釈が上寄りになりやすいため、
    // 左ペイン文字とバー内ラベルだけは少し下へ寄せて見た目を合わせます。
    this.adjustExportTextVerticalAlignment(exportSvgElement);

    // PowerPoint へ貼り付けた際に土日背景が黒化しないよう、土曜日と日曜日の塗りを明示します。
    this.applyWeekendColorsToExportSvg(exportSvgElement, sourceSvgElement);

    // 画面に表示されていない下側の余白行は、SVG 出力時には含めないよう高さを詰めます。
    this.trimExportSvgToVisibleTaskArea(exportSvgElement, sourceSvgElement);

    // viewBox が未設定の場合でも単体ファイルとして開きやすいように補完します。
    if (!exportSvgElement.hasAttribute('viewBox')) {
      const width = this.getSvgRenderedWidth(exportSvgElement, sourceSvgElement);
      const height = this.getSvgRenderedHeight(exportSvgElement, sourceSvgElement);
      exportSvgElement.setAttribute('viewBox', `0 0 ${Math.max(width, 1)} ${Math.max(height, 1)}`);
    }

    const serializer = new XMLSerializer();
    const serializedSvg = serializer.serializeToString(exportSvgElement);
    const svgText = `<?xml version="1.0" encoding="UTF-8"?>
${serializedSvg}`;

    await this.desktopIntegrationService.saveTextFile(this.buildSvgFileName(), svgText, {
      mimeType: 'image/svg+xml;charset=utf-8',
      filters: [
        {
          name: 'SVG',
          extensions: ['svg'],
        },
      ],
    });
  }

  /**
   * 現在表示中のタスク一覧を Excel ファイルとしてダウンロードします。
   */
  protected async downloadTasksAsExcel(): Promise<void> {
    const currentTasks = this.tasks();

    // タスク未読込時は出力対象がないため終了します。
    if (currentTasks.length === 0) {
      return;
    }

    try {
      const workbookDefinition = this.buildTasksExcelWorkbookDefinition(currentTasks);

      // 既存の表示内容を 1 シートのタスク一覧として保存します。
      await this.taskExcelExportService.downloadWorkbook(this.buildExcelFileName(), workbookDefinition);
    } catch (error: unknown) {
      const message = error instanceof Error ? error.message : 'Excel ファイルの出力に失敗しました。';
      this.errorMessages.set([message]);
    }
  }

  /**
   * 現在表示中のタスク一覧を CSV ファイルとしてダウンロードします。
   */
  protected async downloadTasksAsCsv(): Promise<void> {
    const currentTasks = this.tasks();

    // タスク未読込時は出力対象がないため終了します。
    if (currentTasks.length === 0) {
      return;
    }

    const csvText = `﻿${this.buildTasksCsvText(currentTasks)}`;

    await this.desktopIntegrationService.saveTextFile(this.buildCsvFileName(), csvText, {
      mimeType: 'text/csv;charset=utf-8',
      filters: [
        {
          name: 'CSV',
          extensions: ['csv'],
        },
      ],
    });
  }

  /**
   * 出力対象タスク一覧から Excel 出力用ワークブック定義を構築します。
   *
   * @param tasks 出力対象タスク一覧
   * @returns Excel 出力用ワークブック定義
   */
  private buildTasksExcelWorkbookDefinition(tasks: readonly GuanttScopeTask[]): TaskExcelWorkbookDefinition {
    const exportTasks = this.getExportableTasks(tasks);
    const columns = this.buildTaskExportColumnDefinitions(exportTasks);
    const taskWorksheet: TaskExcelWorksheetDefinition = {
      sheetName: 'タスク一覧',
      columns: columns.map((column) => ({
        header: column.excelHeader,
        width: column.excelWidth,
        validationOptions: column.validationOptions,
      })),
      headerCells: columns.map((column) => this.createTextExcelCell(column.excelHeader)),
      dataRows: exportTasks.map((task) => columns.map((column) => column.buildExcelCell(task))),
    };
    const viewPresetWorksheet = this.buildViewPresetExcelWorksheetDefinition();

    return {
      ...taskWorksheet,
      sheets: [taskWorksheet, viewPresetWorksheet],
    };
  }

  /**
   * 現在の表示プリセット一覧を Excel の別シートとして出力するための定義を構築します。
   *
   * @returns 表示プリセット用ワークシート定義
   */
  private buildViewPresetExcelWorksheetDefinition(): TaskExcelWorksheetDefinition {
    const exportDefinition = this.buildViewPresetExportDefinition();
    const columns: readonly TaskExcelColumnDefinition[] = [
      { header: '既定', width: 10, validationOptions: ['はい', 'いいえ'] },
      { header: 'ID', width: 22 },
      { header: '名前', width: 22 },
      { header: '表示', width: 12, validationOptions: this.viewModes.map((viewMode) => this.viewModeLabels[viewMode]) },
      { header: '詳細バー表示', width: 14, validationOptions: ['表示', '非表示'] },
      { header: 'タスクレベル', width: 16 },
      { header: '四半期起点月', width: 14 },
      { header: '基準日', width: 14 },
    ];

    return {
      sheetName: '表示プリセット',
      columns: columns.map((column) => ({
        header: column.header,
        width: column.width,
        validationOptions: column.validationOptions,
      })),
      headerCells: columns.map((column) => this.createTextExcelCell(column.header)),
      dataRows: exportDefinition.presets.map((preset) => ([
        this.createTextExcelCell(preset.id === exportDefinition.defaultPresetId ? 'はい' : 'いいえ'),
        this.createTextExcelCell(preset.id),
        this.createTextExcelCell(preset.name),
        this.createTextExcelCell(this.viewModeLabels[preset.settings.viewMode]),
        this.createTextExcelCell(preset.settings.showDetailPanel ? '表示' : '非表示'),
        this.createNumberExcelCell(preset.settings.customerTaskLevel),
        this.createNumberExcelCell(preset.settings.quarterStartMonth),
        this.createDateExcelCell(preset.settings.baseDate),
      ])),
    };
  }

  /**
   * 出力対象タスク一覧から CSV 文字列を構築します。
   *
   * @param tasks 出力対象タスク一覧
   * @returns CSV 文字列
   */
  private buildTasksCsvText(tasks: readonly GuanttScopeTask[]): string {
    const exportTasks = this.getExportableTasks(tasks);
    const columns = this.buildTaskExportColumnDefinitions(exportTasks);
    const headerRow = columns.map((column) => column.csvHeader).join(',');
    const rows = exportTasks.map((task) => columns
      .map((column) => {
        const cell = column.buildCsvColumn(task);
        return this.escapeCsvValue(cell.value, cell.options);
      })
      .join(','));

    return [headerRow, ...rows].join('\n');
  }

  /**
   * CSV / Excel 出力対象に含めるタスクだけを抽出します。
   *
   * @param tasks 判定対象タスク一覧
   * @returns 出力対象タスク一覧
   */
  private getExportableTasks(tasks: readonly GuanttScopeTask[]): readonly GuanttScopeTask[] {
    // 最上位タスク見出し行とセクション用プレースホルダー行は、ダウンロード対象から除外します。
    return tasks.filter((task) => !this.isProjectHeaderTask(task) && !this.isSectionPlaceholderTask(task));
  }

  /**
   * 現在のタスク内容から CSV / Excel 共通の列定義一覧を組み立てます。
   *
   * @param exportTasks 出力対象タスク一覧
   * @returns 列定義一覧
   */
  private buildTaskExportColumnDefinitions(exportTasks: readonly GuanttScopeTask[]): readonly TaskExportColumnDefinition[] {
    const columns: TaskExportColumnDefinition[] = [
      {
        csvHeader: 'ID',
        excelHeader: 'ID',
        excelWidth: 16,
        buildCsvColumn: (task) => ({ value: this.toOriginalTaskId(task.id), options: { protectAgainstFormulaInjection: true } }),
        buildExcelCell: (task) => this.createTextExcelCell(this.toOriginalTaskId(task.id)),
      },
      {
        csvHeader: 'タスク名',
        excelHeader: 'タスク名',
        excelWidth: 28,
        buildCsvColumn: (task) => ({ value: task.name, options: { protectAgainstFormulaInjection: true } }),
        buildExcelCell: (task) => this.createTextExcelCell(task.name),
      },
      {
        csvHeader: '種別',
        excelHeader: '種別',
        excelWidth: 14,
        buildCsvColumn: (task) => ({ value: this.normalizeTaskType(task.type) }),
        buildExcelCell: (task) => this.createTextExcelCell(this.normalizeTaskType(task.type)),
      },
      {
        csvHeader: '開始日',
        excelHeader: '開始日',
        excelWidth: 14,
        buildCsvColumn: (task) => ({ value: task.start }),
        buildExcelCell: (task) => this.createDateExcelCell(task.start),
      },
      {
        csvHeader: '終了日',
        excelHeader: '終了日',
        excelWidth: 14,
        buildCsvColumn: (task) => ({ value: task.end }),
        buildExcelCell: (task) => this.createDateExcelCell(task.end),
      },
      {
        csvHeader: '親タスク',
        excelHeader: '親タスク',
        excelWidth: 16,
        buildCsvColumn: (task) => ({
          value: task.parentId ? this.toOriginalTaskId(task.parentId) : '',
          options: { protectAgainstFormulaInjection: true },
        }),
        buildExcelCell: (task) => this.createTextExcelCell(task.parentId ? this.toOriginalTaskId(task.parentId) : ''),
      },
      {
        csvHeader: '依存タスク',
        excelHeader: '依存タスク',
        excelWidth: 20,
        buildCsvColumn: (task) => ({ value: this.toOriginalDependencies(task.dependencies), options: { protectAgainstFormulaInjection: true } }),
        buildExcelCell: (task) => this.createTextExcelCell(this.toOriginalDependencies(task.dependencies)),
      },
      {
        csvHeader: '進捗率',
        excelHeader: '進捗率',
        excelWidth: 10,
        buildCsvColumn: (task) => ({ value: `${task.progress}` }),
        buildExcelCell: (task) => this.createNumberExcelCell(task.progress),
      },
      {
        csvHeader: '工数',
        excelHeader: '工数',
        excelWidth: 10,
        buildCsvColumn: (task) => ({ value: task.effort == null ? '' : `${task.effort}` }),
        buildExcelCell: (task) => this.createOptionalNumberExcelCell(task.effort),
      },
      {
        csvHeader: '担当者',
        excelHeader: '担当者',
        excelWidth: 16,
        buildCsvColumn: (task) => ({ value: task.assignee?.trim() ?? '', options: { protectAgainstFormulaInjection: true } }),
        buildExcelCell: (task) => this.createTextExcelCell(task.assignee?.trim() ?? ''),
      },
      {
        csvHeader: '備考',
        excelHeader: '備考',
        excelWidth: 32,
        buildCsvColumn: (task) => ({ value: task.note ?? '', options: { protectAgainstFormulaInjection: true } }),
        buildExcelCell: (task) => this.createTextExcelCell(task.note ?? '', true),
      },
      {
        csvHeader: '背景色',
        excelHeader: '背景色',
        excelWidth: 20,
        validationOptions: ['', ...this.baseTaskDisplayClassOptions.filter((option) => option.value !== '').map((option) => option.label)],
        buildCsvColumn: (task) => ({ value: this.getTaskDisplayClassLabelForExport(task.custom_class), options: { protectAgainstFormulaInjection: true } }),
        buildExcelCell: (task) => this.createTextExcelCell(this.getTaskDisplayClassLabelForExport(task.custom_class)),
      },
    ];

    return columns;
  }

  /**
   * Excel 出力用の文字列セルを生成します。
   *
   * @param value セル文字列
   * @param wrap 折り返し表示するかどうか
   * @returns 文字列セル定義
   */
  private createTextExcelCell(value: string, wrap = false): TaskExcelCellDefinition {
    return {
      value,
      valueType: 'text',
      wrap,
    };
  }

  /**
   * Excel 出力用の数値セルを生成します。
   *
   * @param value セル数値
   * @returns 数値セル定義
   */
  private createNumberExcelCell(value: number): TaskExcelCellDefinition {
    return {
      value,
      valueType: 'number',
    };
  }

  /**
   * Excel 出力用の任意数値セルを生成します。
   *
   * @param value セル数値。未指定時は空文字列セルへ変換します。
   * @returns 数値または空文字列セル定義
   */
  private createOptionalNumberExcelCell(value: number | undefined): TaskExcelCellDefinition {
    // 空欄を許容する列は、未指定時に文字列の空セルとして出力します。
    if (value == null) {
      return this.createTextExcelCell('');
    }

    return this.createNumberExcelCell(value);
  }

  /**
   * Excel 出力用の真偽値セルを生成します。
   *
   * @param value 真偽値
   * @returns 真偽値セル定義
   */
  private createBooleanExcelCell(value: boolean): TaskExcelCellDefinition {
    return {
      value,
      valueType: 'boolean',
    };
  }

  /**
   * Excel 出力用の日付セルを生成します。
   *
   * @param value YYYY-MM-DD 形式の日付文字列
   * @returns 日付セル定義。日付として解釈できない場合は文字列セル定義
   */
  private createDateExcelCell(value: string): TaskExcelCellDefinition {
    const parsedDate = this.parseExcelDate(value);

    // 念のため解釈できない値は文字列のまま残し、情報欠落を防ぎます。
    if (!parsedDate) {
      return this.createTextExcelCell(value);
    }

    return {
      value: parsedDate,
      valueType: 'date',
    };
  }

  /**
   * YYYY-MM-DD 形式の文字列を Excel 出力向け Date へ変換します。
   *
   * @param value 変換元文字列
   * @returns Date。解釈できない場合は null
   */
  private parseExcelDate(value: string): Date | null {
    const normalizedValue = value.trim();
    const matchResult = /^(\d{4})-(\d{2})-(\d{2})$/.exec(normalizedValue);

    // 形式が一致しない場合は Date 化せず、文字列セルとして扱います。
    if (!matchResult) {
      return null;
    }

    const year = Number(matchResult[1]);
    const month = Number(matchResult[2]);
    const day = Number(matchResult[3]);
    const parsedDate = new Date(year, month - 1, day);

    // Date の桁あふれを防ぐため、生成後の年月日が一致するかも確認します。
    if (
      parsedDate.getFullYear() !== year
      || parsedDate.getMonth() !== month - 1
      || parsedDate.getDate() !== day
    ) {
      return null;
    }

    return parsedDate;
  }

  /**
   * 現在の画面設定から表示プリセット設定値を組み立てます。
   *
   * @returns 現在設定を反映した表示プリセット設定値
   */
  private createCurrentViewPresetSettings(): ViewPresetSettings {
    return {
      mode: this.taskPresentationMode(),
      viewMode: this.currentViewMode(),
      showDetailPanel: this.showTaskDetailBar(),
      customerTaskLevel: this.customerVisibleTaskLevel(),
      quarterStartMonth: this.quarterStartMonth(),
      baseDate: this.referenceDate(),
    };
  }

  /**
   * 現在の状態から、ダウンロード用の表示プリセット JSON を組み立てます。
   *
   * @returns ダウンロード用の表示プリセット定義
   */
  private buildViewPresetExportDefinition(): ViewPresetFileDefinition {
    const currentPresets = this.viewPresetDefinitions();

    // 既存プリセットがない場合でも、現在設定を 1 件のプリセットとして出力できるよう補完します。
    if (currentPresets.length === 0) {
      const fallbackPreset: ViewPresetDefinition = {
        id: 'current-settings',
        name: this.viewPresetDraftName().trim() || '現在設定',
        settings: this.createCurrentViewPresetSettings(),
      };

      return {
        schemaVersion: 1,
        defaultPresetId: fallbackPreset.id,
        presets: [fallbackPreset],
      };
    }

    const defaultPresetId = this.resolveDefaultViewPresetId(this.selectedViewPresetId(), currentPresets);
    return {
      schemaVersion: 1,
      defaultPresetId,
      presets: currentPresets,
    };
  }

  /**
   * 表示プリセット JSON ダウンロード時に使用するファイル名を生成します。
   *
   * @returns ダウンロード用ファイル名
   */
  private buildViewPresetFileName(): string {
    return `${this.buildSanitizedBaseFileName()}.view.json`;
  }

  /**
   * CSV ダウンロード時に使用するファイル名を生成します。
   *
   * @returns ダウンロード用ファイル名
   */
  private buildCsvFileName(): string {
    return `${this.buildSanitizedBaseFileName()}-updated.csv`;
  }

  /**
   * Excel ダウンロード時に使用するファイル名を生成します。
   *
   * @returns ダウンロード用ファイル名
   */
  private buildExcelFileName(): string {
    return `${this.buildSanitizedBaseFileName()}-updated.xlsx`;
  }

  /**
   * 元ファイル名からダウンロード用の安全なベース名を生成します。
   *
   * @returns 記号を整理したベース名
   */
  private buildSanitizedBaseFileName(): string {
    const sourceName = this.currentDocumentDisplayName().trim() || this.selectedFileName().trim();
    const sanitizedBaseName = sourceName
      ? sourceName.replace(/\.[^.]+$/, '').replace(/[^a-zA-Z0-9._-]+/g, '-').replace(/-+/g, '-').replace(/^-|-$/g, '')
      : 'gantt-chart';

    return sanitizedBaseName || 'gantt-chart';
  }

  /**
   * 内部的に最上位タスク単位で一意化したタスク ID を、CSV 出力用の元 ID へ戻します。
   *
   * @param value 内部タスク ID
   * @returns 元のタスク ID
   */
  private toOriginalTaskId(value: string): string {
    const syntheticLevelPath = this.tryDecodeLevelHierarchyTaskId(value);

    if (syntheticLevelPath) {
      return syntheticLevelPath;
    }

    const separatorIndex = value.lastIndexOf('__');

    if (separatorIndex < 0) {
      return value;
    }

    return value.slice(separatorIndex + 2);
  }


  /**
   * Lv 形式タスク向けに、画面表示専用の P / T 形式 ID マップを構築します。
   *
   * @param tasks 採番対象タスク一覧
   * @returns 内部タスク ID と表示用 ID の対応表
   */
  private buildSyntheticLevelDisplayIdMap(tasks: readonly GuanttScopeTask[]): ReadonlyMap<string, string> {
    const editableTaskEntries = tasks
      .filter((task) => this.isEditableTask(task))
      .map((task, index) => ({ task, originalIndex: index } as const));
    const editableTaskMap: ReadonlyMap<string, { readonly task: GuanttScopeTask; readonly originalIndex: number }> = new Map(
      editableTaskEntries.map((entry) => [entry.task.id, entry] as const),
    );
    const displayIdMap = new Map<string, string>();
    let rootTaskCounter = 0;
    let childTaskCounter = 0;

    editableTaskEntries.forEach((entry) => {
      const { task } = entry;

      if (!this.tryDecodeLevelHierarchyTaskId(task.id)) {
        return;
      }

      const isRootTask = !this.resolveValidParentTaskId(task, editableTaskMap);
      const nextDisplayId = isRootTask
        ? `P${rootTaskCounter + 1}`
        : `T${childTaskCounter + 1}`;

      displayIdMap.set(task.id, nextDisplayId);

      if (isRootTask) {
        rootTaskCounter += 1;
      } else {
        childTaskCounter += 1;
      }
    });

    return displayIdMap;
  }

  /**
   * 画面へ表示するタスク ID を返します。
   *
   * Lv 形式の自動生成 ID は長くなりやすいため、画面上では P1 / T1 形式で見せます。
   * それ以外は従来どおり元 ID を表示します。
   *
   * @param task 対象タスク
   * @param displayIdMap 事前計算した表示用 ID マップ
   * @returns 画面表示用タスク ID
   */
  private resolveUserVisibleTaskId(
    task: Pick<GuanttScopeTask, 'id'>,
    displayIdMap: ReadonlyMap<string, string> = this.buildSyntheticLevelDisplayIdMap(this.tasks()),
  ): string {
    return displayIdMap.get(task.id) ?? this.toOriginalTaskId(task.id);
  }

  /**
   * 内部 Lv タスク ID を表示用の階層パスへ戻します。
   *
   * @param value 内部タスク ID
   * @returns 復元できた場合は階層パス、対象外なら null
   */
  private tryDecodeLevelHierarchyTaskId(value: string): string | null {
    const markerIndex = value.indexOf('__lv__');

    if (markerIndex < 0) {
      return null;
    }

    const encodedPath = value.slice(markerIndex + '__lv__'.length);

    if (!encodedPath) {
      return null;
    }

    const decoder = new TextDecoder();
    const labels = encodedPath
      .split('--')
      .filter((segment) => segment.length > 0)
      .map((segment) => {
        const bytes = new Uint8Array((segment.match(/.{1,2}/g) ?? []).map((byteText) => Number.parseInt(byteText, 16)));
        return decoder.decode(bytes);
      })
      .filter((label) => label.length > 0);

    return labels.length > 0 ? labels.join(' / ') : null;
  }

  /**
   * 内部 ID ベースの依存関係を、CSV 出力用の元 ID 群へ戻します。
   *
   * @param dependencies 内部依存関係文字列
   * @returns 元 ID ベースの依存関係文字列
   */
  private toOriginalDependencies(dependencies: unknown): string {
    if (dependencies == null || dependencies === '') {
      return '';
    }

    const dependencyValues = Array.isArray(dependencies)
      ? dependencies.map((value) => `${value ?? ''}`)
      : `${dependencies}`.split(',');

    return dependencyValues
      .map((dependencyId) => dependencyId.trim())
      .filter((dependencyId) => dependencyId.length > 0)
      .map((dependencyId) => this.toOriginalTaskId(dependencyId))
      .join(',');
  }

  /**
   * 選択中タスクに依存している後続タスクの元 ID 一覧を返します。
   *
   * @param targetTask 対象タスク
   * @returns 後続タスクの元 ID 一覧
   */
  private getDependentTaskDisplayIds(targetTask: GuanttScopeTask): string[] {
    const targetScopePrefix = this.getTaskScopePrefix(targetTask.id);

    return this.tasks()
      .filter((task) => {
        if (task.id === targetTask.id) {
          return false;
        }

        if (this.getTaskScopePrefix(task.id) !== targetScopePrefix) {
          return false;
        }

        return this.parseDependencyValue(task.dependencies).includes(targetTask.id);
      })
      .map((task) => this.toOriginalTaskId(task.id));
  }

  /**
   * 依存関係の保持値を内部タスク ID 配列へ変換します。
   * Frappe Gantt の内部処理や再描画の過程で、依存関係が
   * カンマ区切り文字列ではなく配列として保持される場合があるため、
   * 文字列・配列の両方を受け付けます。
   *
   * @param dependencies 依存関係の保持値
   * @returns 内部タスク ID 配列
   */
  private parseDependencyValue(dependencies: unknown): string[] {
    if (dependencies == null || dependencies === '') {
      return [];
    }

    const dependencyValues = Array.isArray(dependencies)
      ? dependencies.map((value) => `${value ?? ''}`)
      : `${dependencies}`.split(',');

    return dependencyValues
      .map((dependencyId) => dependencyId.trim())
      .filter((dependencyId) => dependencyId.length > 0)
      .filter((dependencyId, index, dependencyIds) => dependencyIds.indexOf(dependencyId) === index);
  }

  /**
   * 最上位タスク見出し用の疑似タスクかどうかを判定します。
   *
   * @param task 判定対象タスク
   * @returns 最上位タスク見出し行の場合は true
   */
  private isProjectHeaderTask(task: GuanttScopeTask): boolean {
    return task.id.startsWith('__project__') || task.custom_class === 'project-header';
  }

  /**
   * 空のセクション表示用プレースホルダー行かどうかを判定します。
   *
   * @param task 判定対象タスク
   * @returns 空セクション用の疑似行の場合は true
   */
  private isSectionPlaceholderTask(task: GuanttScopeTask): boolean {
    return task.id.startsWith('__section_placeholder__') || task.custom_class === 'section-placeholder';
  }

  /**
   * ユーザーが選択・編集できる実タスクかどうかを判定します。
   *
   * @param task 判定対象タスク
   * @returns 編集対象タスクの場合は true
   */
  private isEditableTask(task: GuanttScopeTask): boolean {
    return !this.isProjectHeaderTask(task) && !this.isSectionPlaceholderTask(task);
  }

  /**
   * 最上位タスクを表す最上位の最上位タスクかどうかを判定します。
   *
   * @param task 判定対象タスク
   * @returns 最上位タスクの場合は true
   */
  private isRootTask(task: GuanttScopeTask | null | undefined): boolean {
    return !!task && this.isEditableTask(task) && !(task.parentId?.trim());
  }

  /**
   * 指定タスクが属する最上位タスク名を返します。
   *
   * 画面上のグルーピングと表示は、常に親子関係の最上位タスク名へ統一します。
   *
   * @param task 判定対象タスク
   * @param taskMap 参照用タスクマップ
   * @param visitingTaskIds 循環参照検出用のタスク ID 一覧
   * @returns 最上位タスク名
   */
  private getRootTaskName(
    task: GuanttScopeTask | null | undefined,
    taskMap = new Map(this.tasks().filter((candidate) => this.isEditableTask(candidate)).map((candidate) => [candidate.id, candidate] as const)),
    visitingTaskIds = new Set<string>(),
  ): string {
    if (!task || !this.isEditableTask(task)) {
      return '最上位タスク未設定';
    }

    const normalizedTaskName = task.name.trim();
    const normalizedProjectName = task.project?.trim() || normalizedTaskName;
    const normalizedParentTaskId = task.parentId?.trim();

    if (!normalizedParentTaskId) {
      return normalizedTaskName || normalizedProjectName || '最上位タスク未設定';
    }

    if (visitingTaskIds.has(task.id)) {
      return normalizedProjectName || normalizedTaskName || '最上位タスク未設定';
    }

    const parentTask = taskMap.get(normalizedParentTaskId);

    if (!parentTask || !this.isEditableTask(parentTask)) {
      return normalizedProjectName || normalizedTaskName || '最上位タスク未設定';
    }

    visitingTaskIds.add(task.id);
    return this.getRootTaskName(parentTask, taskMap, visitingTaskIds);
  }

  /**
   * タスクの所属最上位タスク名を、現在の親子関係に基づいて正規化します。
   *
   * @param tasks 正規化対象タスク一覧
   * @returns 正規化後タスク一覧
   */
  private normalizeRootTaskGrouping(tasks: readonly GuanttScopeTask[]): GuanttScopeTask[] {
    const editableTaskMap = new Map(
      tasks
        .filter((task) => this.isEditableTask(task))
        .map((task) => [task.id, task] as const),
    );

    return tasks.map((task) => {
      if (!this.isEditableTask(task)) {
        return task;
      }

      const rootTaskName = this.getRootTaskName(task, editableTaskMap);

      if ((task.project?.trim() ?? '') === rootTaskName) {
        return task;
      }

      return {
        ...task,
        project: rootTaskName,
      };
    });
  }

  /**
   * CSV 用にセル値をエスケープします。
   *
   * @param value セル値
   * @returns CSV 出力用にエスケープした値
   */
  private escapeCsvValue(value: string, options: CsvExportCellOptions = {}): string {
    // 数式インジェクション対策を含めた CSV セル文字列へ変換します。
    return formatCsvExportCell(value, options);
  }

  /**
   * 指定した要素配下の子要素を安全に削除します。
   * Trusted Types を有効化した場合でも文字列ベースの DOM クリアを避けられます。
   *
   * @param hostElement 子要素を削除する対象要素
   */
  private clearElementChildren(hostElement: HTMLElement): void {
    // replaceChildren を使用し、innerHTML を介さずに DOM を空にします。
    hostElement.replaceChildren();
  }

  /**
   * 保存用 SVG から、編集用ハンドルなどの操作要素を取り除きます。
   *
   * 画面上では編集可能状態でも、SVG 出力時は読み取り専用の見た目へ寄せることで、
   * ハンドルやドラッグ用ノブが混ざらないようにします。
   *
   * @param exportSvgElement 保存対象の SVG 要素
   */
  private removeInteractiveElementsFromExportSvg(exportSvgElement: SVGSVGElement): void {
    const removableSelectors = [
      '.handle-group',
      '.handle',
      '.bar-wrapper .handle.left',
      '.bar-wrapper .handle.right',
      '.bar-wrapper .handle.progress',
    ].join(', ');

    exportSvgElement.querySelectorAll(removableSelectors).forEach((element) => {
      element.remove();
    });
  }

  /**
   * 単体 SVG を開いた際にも配色や線種が維持されるよう、必要な CSS を SVG 内へ埋め込みます。
   *
   * @param exportSvgElement 保存対象の SVG 要素
   */
  private embedSvgStyles(exportSvgElement: SVGSVGElement): void {
    const cssTexts: string[] = [];

    // 画面に適用されているスタイルシートから、読み出し可能な CSS ルールを収集します。
    for (const styleSheet of Array.from(document.styleSheets)) {
      try {
        const cssRules = styleSheet.cssRules;

        for (const cssRule of Array.from(cssRules)) {
          cssTexts.push(cssRule.cssText);
        }
      } catch {
        // 外部参照などで読み出せないスタイルシートは無視します。
      }
    }

    // 収集できなかった場合でも最低限の表示が崩れないように、主要な色指定を補完します。
    if (cssTexts.length === 0) {
      cssTexts.push(this.buildFallbackSvgStyles());
    }

    const styleElement = document.createElementNS('http://www.w3.org/2000/svg', 'style');
    styleElement.setAttribute('type', 'text/css');

    // 収集した CSS とフォールバック CSS を結合し、SVG 内へ埋め込みます。
    const combinedStyles = [...cssTexts, this.buildFallbackSvgStyles()].join('\n');
    styleElement.textContent = combinedStyles;
    exportSvgElement.insertBefore(styleElement, exportSvgElement.firstChild);
  }

  /**
   * SVG 外側へ重ね描画している基準日マーカーを、保存用 SVG の内部へ描き込みます。
   *
   * @param exportSvgElement 保存対象の SVG 要素
   * @param sourceSvgElement 画面表示中の元 SVG 要素
   */
  private appendReferenceMarkerToExportSvg(exportSvgElement: SVGSVGElement, sourceSvgElement: SVGSVGElement): void {
    const instance = this.ganttInstance as ExtendedGanttInstance | null;
    const hostElement = this.ganttHost?.nativeElement;
    const referenceDateText = this.referenceDate();

    // 基準日表示が無効な場合は保存用 SVG にも描画しません。
    if (!this.showReferenceDateMarker()) {
      return;
    }

    // 元の描画情報や基準日が不足している場合は何もしません。
    if (!instance || !hostElement || !referenceDateText || !this.isValidDateText(referenceDateText)) {
      return;
    }

    const containerElement = hostElement.querySelector('.gantt-container');

    // 画面上の計測に必要な要素が取得できない場合は描画しません。
    if (!(containerElement instanceof HTMLElement)) {
      return;
    }

    const markerDate = this.parseDate(referenceDateText);
    const markerLeft = this.calculateReferenceMarkerLeft(instance, markerDate);
    const contentWidth = Math.max(containerElement.scrollWidth, containerElement.offsetWidth, sourceSvgElement.viewBox.baseVal.width || 0, this.getSvgLengthValueSafely(sourceSvgElement, 'width'), sourceSvgElement.clientWidth || 0, sourceSvgElement.getBoundingClientRect().width || 0);

    // 表示範囲外の基準日は保存用 SVG へも描画しません。
    if (markerLeft < 0 || markerLeft > contentWidth) {
      return;
    }

    const svgHeight = sourceSvgElement.viewBox.baseVal.height || this.getSvgLengthValueSafely(sourceSvgElement, 'height') || sourceSvgElement.clientHeight || sourceSvgElement.getBoundingClientRect().height || containerElement.scrollHeight || 1;
    const lineTop = 0;
    const lineBottom = Math.max(svgHeight, lineTop);

    const groupElement = document.createElementNS('http://www.w3.org/2000/svg', 'g');
    groupElement.setAttribute('data-export-marker', 'reference-date');

    // 基準日の縦線だけを描画します。
    const lineElement = document.createElementNS('http://www.w3.org/2000/svg', 'line');
    lineElement.setAttribute('x1', `${markerLeft}`);
    lineElement.setAttribute('x2', `${markerLeft}`);
    lineElement.setAttribute('y1', `${lineTop}`);
    lineElement.setAttribute('y2', `${lineBottom}`);
    lineElement.setAttribute('stroke', '#2563eb');
    lineElement.setAttribute('stroke-width', '2');
    groupElement.appendChild(lineElement);

    exportSvgElement.appendChild(groupElement);
  }


  /**
   * 画面上へ重ね描画しているイナズマ線を、保存用 SVG の内部へ描き込みます。
   *
   * @param exportSvgElement 保存対象の SVG 要素
   * @param sourceSvgElement 画面表示中の元 SVG 要素
   */
  private appendProgressLineToExportSvg(exportSvgElement: SVGSVGElement, sourceSvgElement: SVGSVGElement): void {
    const instance = this.ganttInstance as ExtendedGanttInstance | null;
    const hostElement = this.ganttHost?.nativeElement;

    // イナズマ線表示が無効な場合は保存用 SVG へも描画しません。
    if (!this.showProgressLine()) {
      return;
    }

    if (!instance || !hostElement) {
      return;
    }

    const chartWidth = Math.max(this.getSvgRenderedWidth(exportSvgElement, sourceSvgElement), 1);
    const progressLineSegments = this.buildProgressLineSegments(instance, chartWidth);

    if (progressLineSegments.length === 0) {
      return;
    }

    const groupElement = document.createElementNS('http://www.w3.org/2000/svg', 'g');
    groupElement.setAttribute('data-export-marker', 'progress-line');

    progressLineSegments.forEach((segmentPoints) => {
      const pointsAttribute = segmentPoints.map((point) => `${point.x},${point.y}`).join(' ');
      const lineElement = document.createElementNS('http://www.w3.org/2000/svg', 'polyline');
      lineElement.setAttribute('points', pointsAttribute);
      this.applyProgressLinePolylineStyle(lineElement, 'main');
      groupElement.appendChild(lineElement);
    });

    exportSvgElement.appendChild(groupElement);
  }


  /**
   * Frappe Gantt が HTML 側へ描画しているヘッダー日付文字列を、保存用 SVG へ転記します。
   *
   * @param exportSvgElement 保存対象の SVG 要素
   * @param sourceSvgElement 画面表示中の元 SVG 要素
   */
  private appendHeaderTextsToExportSvg(exportSvgElement: SVGSVGElement, sourceSvgElement: SVGSVGElement): void {
    const hostElement = this.ganttHost?.nativeElement;
    const headerElement = hostElement?.querySelector('.grid-header');

    // ヘッダー要素が取得できない場合は何もしません。
    if (!hostElement || !(headerElement instanceof HTMLElement)) {
      return;
    }

    const sourceViewBox = sourceSvgElement.viewBox.baseVal;
    const viewBoxWidth = sourceViewBox?.width || this.getSvgLengthValueSafely(sourceSvgElement, 'width') || sourceSvgElement.clientWidth || sourceSvgElement.getBoundingClientRect().width || 1;
    const viewBoxHeight = sourceViewBox?.height || this.getSvgLengthValueSafely(sourceSvgElement, 'height') || sourceSvgElement.clientHeight || sourceSvgElement.getBoundingClientRect().height || 1;
    const sourceRect = sourceSvgElement.getBoundingClientRect();
    const headerRect = headerElement.getBoundingClientRect();

    // 位置計算に必要なサイズが取得できない場合は処理を終了します。
    if (sourceRect.width <= 0 || sourceRect.height <= 0 || headerRect.width <= 0 || headerRect.height <= 0) {
      return;
    }

    const scaleX = viewBoxWidth / sourceRect.width;
    const scaleY = viewBoxHeight / sourceRect.height;
    const headerGroup = document.createElementNS('http://www.w3.org/2000/svg', 'g');
    headerGroup.setAttribute('data-export-header', 'date-texts');

    const leafElements = Array.from(headerElement.querySelectorAll('*')).filter((element) => {
      if (!(element instanceof HTMLElement)) {
        return false;
      }

      // 基準日バッジなどアプリ側の重ね描画要素は別処理で描画するため除外します。
      if (element.classList.contains('reference-date-badge') || element.classList.contains('reference-ball-highlight')) {
        return false;
      }

      // 子要素を持たないテキスト主体の要素のみ転記対象とします。
      if (element.children.length > 0) {
        return false;
      }

      const textContent = (element.textContent ?? '').trim();

      if (!textContent) {
        return false;
      }

      const style = window.getComputedStyle(element);

      if (style.display == 'none' || style.visibility == 'hidden' || style.opacity == '0') {
        return false;
      }

      const rect = element.getBoundingClientRect();

      return rect.width > 0 && rect.height > 0;
    });

    for (const leafElement of leafElements) {
      if (!(leafElement instanceof HTMLElement)) {
        continue;
      }

      const textRect = leafElement.getBoundingClientRect();
      const computedStyle = window.getComputedStyle(leafElement);
      const x = ((textRect.left - sourceRect.left) + (textRect.width / 2)) * scaleX;
      const y = ((textRect.top - sourceRect.top) + (textRect.height / 2)) * scaleY;
      const textElement = document.createElementNS('http://www.w3.org/2000/svg', 'text');
      const fontSize = Number.parseFloat(computedStyle.fontSize || '12');
      const fontWeight = computedStyle.fontWeight || '400';
      const fillColor = computedStyle.color || '#374151';
      const letterSpacing = computedStyle.letterSpacing;

      textElement.setAttribute('x', `${x}`);
      textElement.setAttribute('y', `${y}`);
      textElement.setAttribute('fill', fillColor);
      textElement.setAttribute('font-size', `${(Number.isFinite(fontSize) ? fontSize : 12) * scaleY}`);
      textElement.setAttribute('font-weight', fontWeight);
      textElement.setAttribute('text-anchor', 'middle');
      textElement.setAttribute('dominant-baseline', 'central');

      if (letterSpacing && letterSpacing != 'normal') {
        textElement.setAttribute('letter-spacing', letterSpacing);
      }

      textElement.textContent = (leafElement.textContent ?? '').trim();
      headerGroup.appendChild(textElement);
    }

    // 追加対象がある場合のみ保存用 SVG へ組み込みます。
    if (headerGroup.childNodes.length > 0) {
      exportSvgElement.appendChild(headerGroup);
    }
  }

  /**
   * 画面左側のタスクペインを、保存用 SVG の左側へ統合します。
   *
   * 横スクロールしている場合でも、SVG 出力は「現在見えている期間」だけを含めるため、
   * ガント本体はスクロール位置ぶん左へずらしてから左ペインと合成します。
   *
   * @param exportSvgElement 保存対象の SVG 要素
   * @param sourceSvgElement 画面表示中の元 SVG 要素
   */
  private appendSectionPanelToExportSvg(exportSvgElement: SVGSVGElement, sourceSvgElement: SVGSVGElement): void {
    const hostElement = this.ganttHost?.nativeElement;
    const sectionPanelElement = document.querySelector('.section-panel');
    const headerElement = sectionPanelElement?.querySelector('.section-panel__header');
    const bodyElement = sectionPanelElement?.querySelector('.section-panel__body');
    const rowElements = bodyElement
      ? Array.from(bodyElement.querySelectorAll('.section-panel__task-row')).filter((element): element is HTMLElement => element instanceof HTMLElement)
      : [];

    // 左ペインの主要要素が存在しない場合は何もしません。
    if (!hostElement || !(sectionPanelElement instanceof HTMLElement) || !(headerElement instanceof HTMLElement) || !(bodyElement instanceof HTMLElement)) {
      return;
    }

    const panelRect = sectionPanelElement.getBoundingClientRect();
    const headerRect = headerElement.getBoundingClientRect();
    const panelWidth = Math.max(sectionPanelElement.offsetWidth || Math.round(panelRect.width) || this.sectionColumnWidth(), 1);
    const originalChartWidth = Math.max(this.getSvgRenderedWidth(exportSvgElement, sourceSvgElement), 1);
    const originalHeight = this.getSvgRenderedHeight(exportSvgElement, sourceSvgElement);

    // SVG 出力時の横幅は日付再計算ではなく、実際に描画済みのグリッド / バー要素から求めます。
    // Frappe Gantt の内部表示期間とアプリ側の表示期間がずれるケースでは、
    // 日付差分ベースだと表示期間外の幅まで残ることがあるためです。
    const visibleChartBounds = this.getSvgVisibleChartHorizontalBounds(sourceSvgElement, originalChartWidth);
    const exportRangeStartX = visibleChartBounds.startX;
    const exportChartWidth = visibleChartBounds.width;
    const visibleRowsBottom = rowElements.reduce((currentMaxBottom, rowElement) => {
      const rowRect = rowElement.getBoundingClientRect();
      return Math.max(currentMaxBottom, (rowRect.bottom - panelRect.top));
    }, 0);
    const headerHeight = Math.max(headerElement.offsetHeight, Math.round(headerRect.height), this.syncedSectionHeaderHeight(), 0);
    const panelHeight = Math.max(headerHeight, visibleRowsBottom, this.syncedSectionRowHeight(), this.taskRowHeight);
    const totalWidth = panelWidth + exportChartWidth;
    const totalHeight = Math.max(originalHeight, panelHeight);

    exportSvgElement.setAttribute('viewBox', `0 0 ${Math.max(totalWidth, 1)} ${Math.max(totalHeight, 1)}`);
    exportSvgElement.setAttribute('width', `${Math.max(totalWidth, 1)}`);
    exportSvgElement.setAttribute('height', `${Math.max(totalHeight, 1)}`);

    // 既存のガント描画要素は、外側 SVG で clipPath を使わず、
    // 内側の入れ子 SVG の viewport / viewBox で「設定された表示期間」だけを切り出します。
    // これにより、現在の横スクロール位置に関係なく表示期間内の全タスクを出力しつつ、
    // PowerPoint で崩れやすい clipPath 依存も避けます。
    const chartViewportElement = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
    chartViewportElement.setAttribute('x', `${panelWidth}`);
    chartViewportElement.setAttribute('y', '0');
    chartViewportElement.setAttribute('width', `${exportChartWidth}`);
    chartViewportElement.setAttribute('height', `${totalHeight}`);
    chartViewportElement.setAttribute('viewBox', `${exportRangeStartX} 0 ${Math.max(exportChartWidth, 1)} ${Math.max(totalHeight, 1)}`);
    chartViewportElement.setAttribute('preserveAspectRatio', 'none');
    chartViewportElement.setAttribute('overflow', 'hidden');
    chartViewportElement.setAttribute('data-export-chart-content', 'true');

    const movableNodes = Array.from(exportSvgElement.childNodes).filter((node) => {
      if (!(node instanceof Element)) {
        return true;
      }

      return node.tagName.toLowerCase() !== 'style';
    });

    movableNodes.forEach((node) => {
      chartViewportElement.appendChild(node);
    });

    const panelGroup = document.createElementNS('http://www.w3.org/2000/svg', 'g');
    panelGroup.setAttribute('data-export-section-panel', 'true');

    const appendPanelText = (sourceElement: HTMLElement, options?: { anchor?: 'start' | 'middle'; text?: string }): void => {
      const textContent = (options?.text ?? sourceElement.textContent ?? '').trim();

      if (!textContent) {
        return;
      }

      const elementStyle = window.getComputedStyle(sourceElement);
      const elementRect = sourceElement.getBoundingClientRect();

      if (elementRect.width <= 0 || elementRect.height <= 0 || elementStyle.display === 'none' || elementStyle.visibility === 'hidden' || elementStyle.opacity === '0') {
        return;
      }

      const anchor = options?.anchor ?? 'start';
      const textElement = document.createElementNS('http://www.w3.org/2000/svg', 'text');
      const fontSize = Number.parseFloat(elementStyle.fontSize || '13');
      const x = anchor === 'middle'
        ? (elementRect.left - panelRect.left) + (elementRect.width / 2)
        : (elementRect.left - panelRect.left);
      const y = (elementRect.top - panelRect.top) + (elementRect.height / 2);

      textElement.setAttribute('x', `${x}`);
      textElement.setAttribute('y', `${y}`);
      textElement.setAttribute('fill', elementStyle.color || '#334155');
      textElement.setAttribute('font-size', `${Number.isFinite(fontSize) ? fontSize : 13}`);
      textElement.setAttribute('font-weight', elementStyle.fontWeight || '400');
      textElement.setAttribute('dominant-baseline', 'central');
      textElement.setAttribute('text-anchor', anchor);

      if (anchor === 'start') {
        textElement.setAttribute('xml:space', 'preserve');
      }

      textElement.textContent = textContent;
      panelGroup.appendChild(textElement);
    };

    // 左ペイン全体の背景を描画します。
    const panelBackground = document.createElementNS('http://www.w3.org/2000/svg', 'rect');
    panelBackground.setAttribute('x', '0');
    panelBackground.setAttribute('y', '0');
    panelBackground.setAttribute('width', `${panelWidth}`);
    panelBackground.setAttribute('height', `${totalHeight}`);
    panelBackground.setAttribute('fill', '#f8fafc');
    panelGroup.appendChild(panelBackground);

    // ヘッダー背景とタイトルを描画します。
    const headerBackground = document.createElementNS('http://www.w3.org/2000/svg', 'rect');
    headerBackground.setAttribute('x', '0');
    headerBackground.setAttribute('y', '0');
    headerBackground.setAttribute('width', `${panelWidth}`);
    headerBackground.setAttribute('height', `${headerHeight}`);
    headerBackground.setAttribute('fill', '#ffffff');
    headerBackground.setAttribute('stroke', '#e5e7eb');
    panelGroup.appendChild(headerBackground);
    appendPanelText(headerElement, { anchor: 'start', text: 'タスク' });

    rowElements.forEach((rowElement) => {
      const computedRowStyle = window.getComputedStyle(rowElement);
      const rowRect = rowElement.getBoundingClientRect();
      const rowTop = rowRect.top - panelRect.top;
      const rowHeight = Math.max(rowRect.height, this.syncedSectionRowHeight(), this.taskRowHeight);
      const rowFill = computedRowStyle.backgroundColor && computedRowStyle.backgroundColor !== 'rgba(0, 0, 0, 0)'
        ? computedRowStyle.backgroundColor
        : 'transparent';
      const rowBorderColor = computedRowStyle.borderBottomColor && computedRowStyle.borderBottomColor !== 'rgba(0, 0, 0, 0)'
        ? computedRowStyle.borderBottomColor
        : '#e2e8f0';
      const rowBackground = document.createElementNS('http://www.w3.org/2000/svg', 'rect');
      rowBackground.setAttribute('x', '0');
      rowBackground.setAttribute('y', `${rowTop}`);
      rowBackground.setAttribute('width', `${panelWidth}`);
      rowBackground.setAttribute('height', `${rowHeight}`);
      rowBackground.setAttribute('fill', rowFill);
      rowBackground.setAttribute('stroke', rowBorderColor);
      rowBackground.setAttribute('stroke-width', '1');
      panelGroup.appendChild(rowBackground);

      const toggleElement = rowElement.querySelector('.section-panel__task-toggle');
      const typeMarkerElement = rowElement.querySelector('.section-panel__task-type-marker');
      const taskNameElement = rowElement.querySelector('.section-panel__task-name');

      if (toggleElement instanceof HTMLElement) {
        appendPanelText(toggleElement, { anchor: 'middle' });
      }

      if (typeMarkerElement instanceof HTMLElement) {
        appendPanelText(typeMarkerElement, { anchor: 'middle' });
      }

      if (taskNameElement instanceof HTMLElement) {
        appendPanelText(taskNameElement, { anchor: 'start' });
      }
    });

    // 左ペインとガントチャートの境界線を描画します。
    const separator = document.createElementNS('http://www.w3.org/2000/svg', 'line');
    separator.setAttribute('x1', `${panelWidth}`);
    separator.setAttribute('y1', '0');
    separator.setAttribute('x2', `${panelWidth}`);
    separator.setAttribute('y2', `${totalHeight}`);
    separator.setAttribute('stroke', '#e5e7eb');
    panelGroup.appendChild(separator);

    exportSvgElement.appendChild(panelGroup);
    exportSvgElement.appendChild(chartViewportElement);
  }


  /**
   * SVG 出力時の文字位置を、縦方向へわずかに下げて補正します。
   *
   * ブラウザ表示と比べて、PowerPoint などではベースラインが上寄りに解釈されることがあり、
   * 左ペイン文字やバー内ラベルが少し浮いて見えるため、出力専用に Y 座標を補正します。
   *
   * @param exportSvgElement 保存対象の SVG 要素
   */
  private adjustExportTextVerticalAlignment(exportSvgElement: SVGSVGElement): void {
    const selector = [
      'g[data-export-section-panel="true"] text',
      'svg[data-export-chart-content="true"] text.bar-label',
    ].join(', ');

    exportSvgElement.querySelectorAll<SVGTextElement>(selector).forEach((textElement) => {
      this.shiftExportTextElementDown(textElement);
    });
  }

  /**
   * 指定した SVG テキスト要素の Y 座標を少しだけ下へ移動します。
   *
   * 既に補正済みの要素へ重複適用しないよう属性で管理し、
   * フォントサイズの約 35% 分だけ下へ寄せます。
   *
   * @param textElement 補正対象のテキスト要素
   */
  private shiftExportTextElementDown(textElement: SVGTextElement): void {
    if (textElement.getAttribute('data-export-vertical-shifted') === 'true') {
      return;
    }

    const currentY = Number.parseFloat(textElement.getAttribute('y') ?? '');
    const fontSize = Number.parseFloat(textElement.getAttribute('font-size') ?? '');
    const shiftAmount = Number.isFinite(fontSize) && fontSize > 0
      ? fontSize * 0.35
      : 4;

    if (Number.isFinite(currentY)) {
      textElement.setAttribute('y', `${currentY + shiftAmount}`);
    }

    textElement.setAttribute('data-export-vertical-shifted', 'true');
  }

  /**
   * SVG 出力時に、表示中タスクが存在する領域まで高さを切り詰めます。
   *
   * 横方向は appendSectionPanelToExportSvg で現在のスクロール位置ぶんへ寄せているため、
   * ここでは下側の空行だけを取り除き、PowerPoint 貼り付け時の余白を抑えます。
   *
   * @param exportSvgElement 保存対象の SVG 要素
   * @param sourceSvgElement 画面表示中の元 SVG 要素
   */
  private trimExportSvgToVisibleTaskArea(exportSvgElement: SVGSVGElement, sourceSvgElement: SVGSVGElement): void {
    const sectionPanelElement = document.querySelector('.section-panel');
    const headerElement = sectionPanelElement?.querySelector('.section-panel__header');
    const bodyElement = sectionPanelElement?.querySelector('.section-panel__body');
    const rowElements = bodyElement
      ? Array.from(bodyElement.querySelectorAll('.section-panel__task-row')).filter((element): element is HTMLElement => element instanceof HTMLElement)
      : [];

    // 左ペインの表示行を取得できない場合は既存サイズを維持します。
    if (!(sectionPanelElement instanceof HTMLElement) || !(headerElement instanceof HTMLElement) || !(bodyElement instanceof HTMLElement)) {
      return;
    }

    const headerHeight = Math.max(headerElement.offsetHeight, this.syncedSectionHeaderHeight(), 0);
    const renderedBodyBottom = rowElements.reduce((currentMaxBottom, rowElement) => {
      const rowBottom = rowElement.offsetTop + rowElement.offsetHeight;
      return Math.max(currentMaxBottom, rowBottom);
    }, 0);

    // タスク行が 1 件もない場合でも、ヘッダーだけは残します。
    const fallbackRowHeight = Math.max(this.syncedSectionRowHeight(), this.taskRowHeight, 0);
    const desiredContentHeight = headerHeight + Math.max(renderedBodyBottom, rowElements.length > 0 ? 0 : fallbackRowHeight);
    const currentWidth = Math.max(this.getSvgRenderedWidth(exportSvgElement, sourceSvgElement), 1);
    const currentHeight = Math.max(this.getSvgRenderedHeight(exportSvgElement, sourceSvgElement), 1);
    const targetHeight = Math.max(1, Math.min(currentHeight, Math.ceil(desiredContentHeight)));

    const currentViewBox = exportSvgElement.viewBox.baseVal;
    const viewBoxX = Number.isFinite(currentViewBox?.x) ? currentViewBox.x : 0;
    const viewBoxY = Number.isFinite(currentViewBox?.y) ? currentViewBox.y : 0;
    exportSvgElement.setAttribute('viewBox', `${viewBoxX} ${viewBoxY} ${currentWidth} ${targetHeight}`);
    exportSvgElement.setAttribute('height', `${targetHeight}`);
    exportSvgElement.style.overflow = 'hidden';
  }

  /**
   * SVG の描画幅を取得します。
   *
   * @param exportSvgElement 保存対象の SVG 要素
   * @param sourceSvgElement 画面表示中の元 SVG 要素
   * @returns SVG の幅
   */

  /**
   * SVG 出力時に、土曜日と日曜日の背景色を明示的な属性として付与します。
   *
   * PowerPoint は一部の埋め込み CSS を正しく解釈できず、週末背景が黒く見えることがあるため、
   * 既存要素への fill 属性付与と、日単位背景の補助描画を両方実施します。
   *
   * @param exportSvgElement 保存対象の SVG 要素
   * @param sourceSvgElement 画面表示中の元 SVG 要素
   */
  private applyWeekendColorsToExportSvg(exportSvgElement: SVGSVGElement, sourceSvgElement: SVGSVGElement): void {
    // 2週間・月・四半期・年表示では、土日背景そのものを SVG へ出力しません。
    if (!this.shouldRenderWeekendBackgroundForSvgExport()) {
      this.removeWeekendBackgroundElementsFromExportSvg(exportSvgElement);
      return;
    }

    const visibleRange = this.buildVisibleDateRange();

    // 表示期間が確定できない場合は土日背景を補正できません。
    if (!visibleRange) {
      return;
    }

    const renderedRangeStart = this.getRenderedRangeStart(visibleRange);
    const renderedRangeEnd = this.getRenderedRangeEnd(visibleRange);

    // 表示終了日が開始日以前の場合は何もしません。
    if (renderedRangeEnd <= renderedRangeStart) {
      return;
    }

    const weekendDates: Date[] = [];

    for (let cursor = new Date(renderedRangeStart); cursor < renderedRangeEnd; cursor = this.addDays(cursor, 1)) {
      const day = cursor.getDay();

      if (day === 6 || day === 0) {
        weekendDates.push(new Date(cursor));
      }
    }

    // 表示範囲内に土日がない場合は補正不要です。
    if (weekendDates.length === 0) {
      return;
    }

    this.applyExplicitFillToExistingWeekendElements(exportSvgElement, weekendDates);
    this.appendWeekendBackgroundBandsToExportSvg(exportSvgElement, sourceSvgElement, renderedRangeStart, renderedRangeEnd, weekendDates);
  }

  /**
   * 現在の表示単位で、SVG 出力時に土日背景を描画するか判定します。
   *
   * 2週間以上の粗い表示単位では 1 日単位の背景帯がかえって位置ずれに見えるため、
   * 日表示および週表示のときだけ土日背景を出力します。
   *
   * @returns 土日背景を描画する場合は true
   */
  private shouldRenderWeekendBackgroundForSvgExport(): boolean {
    const viewMode = this.currentViewMode();
    return viewMode === 'Day' || viewMode === 'Week';
  }

  /**
   * 保存用 SVG から、週末背景に該当する要素を取り除きます。
   *
   * 表示単位が粗い場合でも、元 SVG に既存の休日背景要素が含まれていることがあるため、
   * 明示的に削除して出力結果へ残らないようにします。
   *
   * @param exportSvgElement 保存対象の SVG 要素
   */
  private removeWeekendBackgroundElementsFromExportSvg(exportSvgElement: SVGSVGElement): void {
    const weekendSelector = [
      '[data-export-weekend-bands="true"]',
      '.holiday-highlight',
      '.weekend-highlight',
      '.weekend',
      '[class*="weekend"]',
      '[class*="saturday"]',
      '[class*="sunday"]',
    ].join(', ');

    exportSvgElement.querySelectorAll<SVGElement>(weekendSelector).forEach((element) => element.remove());
  }

  /**
   * Frappe Gantt が出力している週末背景要素へ、PowerPoint でも解釈される fill 属性を直接付与します。
   *
   * @param exportSvgElement 保存対象の SVG 要素
   * @param weekendDates 表示範囲内の土日一覧
   */
  private applyExplicitFillToExistingWeekendElements(exportSvgElement: SVGSVGElement, weekendDates: readonly Date[]): void {
    const weekendElements = Array.from(exportSvgElement.querySelectorAll<SVGGraphicsElement>([
      '.holiday-highlight',
      '.weekend-highlight',
      '.weekend',
      '[class*="weekend"]',
      '[class*="saturday"]',
      '[class*="sunday"]',
    ].join(', ')));

    // 対象要素がない場合は補助描画だけに委ねます。
    if (weekendElements.length === 0) {
      return;
    }

    const sortedWeekendElements = [...weekendElements].sort((left, right) => {
      const leftX = Number(left.getAttribute('x') ?? '0');
      const rightX = Number(right.getAttribute('x') ?? '0');
      return leftX - rightX;
    });

    sortedWeekendElements.forEach((element, index) => {
      const date = this.resolveWeekendElementDate(element, weekendDates, index);

      // 日付が特定できない要素は安全のため変更しません。
      if (!date) {
        return;
      }

      const fillColor = date.getDay() === 6 ? '#dbeafe' : '#fee2e2';
      const strokeColor = date.getDay() === 6 ? '#bfdbfe' : '#fecaca';
      this.applyExplicitPaintStyleToSvgElement(element, fillColor, strokeColor);
    });
  }

  /**
   * 週末背景要素に対応する日付を解決します。
   *
   * holiday-highlight には日付クラスが付与されているため、それを優先して利用します。
   * それ以外は X 座標順に並べた週末一覧から補完します。
   *
   * @param element 対象の SVG 要素
   * @param weekendDates 表示範囲内の土日一覧
   * @param fallbackIndex 日付クラスが無い場合の代替インデックス
   * @returns 対応する日付。特定できない場合は null
   */
  private resolveWeekendElementDate(
    element: SVGGraphicsElement,
    weekendDates: readonly Date[],
    fallbackIndex: number,
  ): Date | null {
    const className = element.getAttribute('class') ?? '';
    const dateToken = className
      .split(/\s+/)
      .find((token) => /^\d{4}-\d{2}-\d{2}$/.test(token));

    if (dateToken) {
      return this.parseDate(dateToken);
    }

    return weekendDates[fallbackIndex] ? new Date(weekendDates[fallbackIndex]) : null;
  }

  /**
   * PowerPoint が CSS 変数を解釈できなくても色が崩れないよう、
   * fill / stroke を style 属性ごと明示色へ置き換えます。
   *
   * @param element 対象の SVG 要素
   * @param fillColor 背景色
   * @param strokeColor 枠線色
   */
  private applyExplicitPaintStyleToSvgElement(
    element: SVGGraphicsElement,
    fillColor: string,
    strokeColor: string,
  ): void {
    const styleValue = element.getAttribute('style') ?? '';
    const cleanedStyle = styleValue
      .replace(/(?:^|;)\s*fill\s*:[^;]+;?/gi, ';')
      .replace(/(?:^|;)\s*fill-opacity\s*:[^;]+;?/gi, ';')
      .replace(/(?:^|;)\s*stroke\s*:[^;]+;?/gi, ';')
      .replace(/(?:^|;)\s*stroke-opacity\s*:[^;]+;?/gi, ';')
      .replace(/;;+/g, ';')
      .replace(/^;\s*|\s*;$/g, '')
      .trim();
    const explicitPaintStyle = `fill: ${fillColor}; fill-opacity: 1; stroke: ${strokeColor}; stroke-opacity: 1;`;

    element.setAttribute('fill', fillColor);
    element.setAttribute('fill-opacity', '1');
    element.setAttribute('stroke', strokeColor);
    element.setAttribute('stroke-opacity', '1');
    element.setAttribute('style', cleanedStyle ? `${cleanedStyle}; ${explicitPaintStyle}` : explicitPaintStyle);
  }

  /**
   * 週末背景が存在しない場合でも土日が分かるよう、日単位の淡色帯を保存用 SVG へ追加します。
   *
   * @param exportSvgElement 保存対象の SVG 要素
   * @param sourceSvgElement 画面表示中の元 SVG 要素
   * @param renderedRangeStart 実際に描画されている開始日
   * @param renderedRangeEnd 実際に描画されている終了日
   * @param weekendDates 表示範囲内の土日一覧
   */
  private appendWeekendBackgroundBandsToExportSvg(
    exportSvgElement: SVGSVGElement,
    sourceSvgElement: SVGSVGElement,
    renderedRangeStart: Date,
    renderedRangeEnd: Date,
    weekendDates: readonly Date[],
  ): void {
    const chartContentGroup = exportSvgElement.querySelector<SVGGElement>('g[data-export-chart-content="true"]');
    const weekendGroup = document.createElementNS('http://www.w3.org/2000/svg', 'g');
    const chartWidth = Math.max(this.getSvgRenderedWidth(sourceSvgElement, sourceSvgElement), 1);
    const chartHeight = Math.max(this.getSvgRenderedHeight(sourceSvgElement, sourceSvgElement), 1);
    const chartBodyStartY = this.resolveExportChartBodyStartY(exportSvgElement, sourceSvgElement, chartHeight);
    const chartBodyHeight = Math.max(chartHeight - chartBodyStartY, 0);

    // ヘッダーの土日背景は不要なため、本文領域が特定できない場合は補助帯を描画しません。
    if (chartBodyHeight <= 0.5) {
      return;
    }

    weekendGroup.setAttribute('data-export-weekend-bands', 'true');
    weekendGroup.setAttribute('pointer-events', 'none');

    weekendDates.forEach((date) => {
      const bandStartX = this.calculateDateBoundaryXPosition(renderedRangeStart, date, this.currentViewMode());
      const bandEndDate = date < renderedRangeEnd ? this.addDays(date, 1) : renderedRangeEnd;
      const bandEndX = this.calculateDateBoundaryXPosition(renderedRangeStart, bandEndDate, this.currentViewMode());
      const normalizedX = this.clampNumber(bandStartX, 0, chartWidth);
      const normalizedEndX = this.clampNumber(bandEndX, 0, chartWidth);
      const bandWidth = normalizedEndX - normalizedX;

      // 画面上に見えている幅がない場合は描画しません。
      if (bandWidth <= 0.5) {
        return;
      }

      const bandElement = document.createElementNS('http://www.w3.org/2000/svg', 'rect');
      bandElement.setAttribute('x', `${normalizedX}`);
      bandElement.setAttribute('y', `${chartBodyStartY}`);
      bandElement.setAttribute('width', `${bandWidth}`);
      bandElement.setAttribute('height', `${chartBodyHeight}`);
      bandElement.setAttribute('fill', date.getDay() === 6 ? '#dbeafe' : '#fee2e2');
      bandElement.setAttribute('fill-opacity', '0.7');
      weekendGroup.appendChild(bandElement);
    });

    // 実際に描画対象がある場合だけ組み込みます。
    if (weekendGroup.childNodes.length === 0) {
      return;
    }

    if (chartContentGroup instanceof SVGGElement) {
      chartContentGroup.insertBefore(weekendGroup, chartContentGroup.firstChild);
      return;
    }

    const styleElement = exportSvgElement.querySelector('style');
    exportSvgElement.insertBefore(weekendGroup, styleElement?.nextSibling ?? exportSvgElement.firstChild);
  }

  /**
   * 保存用 SVG におけるチャート本文領域の開始 Y 座標を求めます。
   *
   * SVG ヘッダーへ土日背景がはみ出さないよう、最初のグリッド行または既存の休日背景の開始位置を採用します。
   *
   * @param exportSvgElement 保存対象の SVG 要素
   * @param sourceSvgElement 画面表示中の元 SVG 要素
   * @param fallbackHeight 代替判定に使用する SVG 高さ
   * @returns チャート本文の開始 Y 座標
   */
  private resolveExportChartBodyStartY(
    exportSvgElement: SVGSVGElement,
    sourceSvgElement: SVGSVGElement,
    fallbackHeight: number,
  ): number {
    const candidateSelectors = [
      '.grid-row',
      '.holiday-highlight',
      '.weekend-highlight',
    ];
    const candidateValues: number[] = [];

    candidateSelectors.forEach((selector) => {
      exportSvgElement.querySelectorAll<SVGGraphicsElement>(selector).forEach((element) => {
        const yValue = Number.parseFloat(element.getAttribute('y') ?? '');

        if (Number.isFinite(yValue) && yValue >= 0) {
          candidateValues.push(yValue);
        }
      });
    });

    if (candidateValues.length > 0) {
      return Math.min(...candidateValues);
    }

    const hostElement = this.ganttHost?.nativeElement;
    const headerElement = hostElement?.querySelector('.grid-header');
    const sourceHeight = Math.max(this.getSvgRenderedHeight(sourceSvgElement, sourceSvgElement), fallbackHeight, 1);

    if (hostElement instanceof HTMLElement && headerElement instanceof HTMLElement) {
      const sourceRect = sourceSvgElement.getBoundingClientRect();
      const headerRect = headerElement.getBoundingClientRect();

      if (sourceRect.height > 0 && headerRect.height > 0) {
        const bodyStartY = (headerRect.height / sourceRect.height) * sourceHeight;
        return this.clampNumber(bodyStartY, 0, sourceHeight);
      }
    }

    return 0;
  }

  /**
   * 表示開始日から見た指定日の左端境界 X 座標を計算します。
   *
   * @param rangeStart 表示開始日
   * @param targetDate 対象日
   * @param viewMode 表示粒度
   * @returns SVG 上の X 座標
   */
  private calculateDateBoundaryXPosition(rangeStart: Date, targetDate: Date, viewMode: GanttViewMode): number {
    switch (viewMode) {
      case 'Day':
        return this.diffInDays(rangeStart, targetDate) * this.dayColumnWidth;
      case 'Week':
        return (this.diffInDays(rangeStart, targetDate) / 7) * this.weekColumnWidth;
      case 'TwoWeek':
        return (this.diffInDays(rangeStart, targetDate) / 14) * this.twoWeekColumnWidth;
      case 'Month': {
        const monthStart = this.startOfMonth(rangeStart);
        const targetMonthStart = this.startOfMonth(targetDate);
        const wholeMonths = this.diffInMonths(monthStart, targetMonthStart);
        const dayOffset = (targetDate.getDate() - 1) / this.getDaysInMonth(targetDate);
        return (wholeMonths + dayOffset) * this.monthColumnWidth;
      }
      case 'Quarter': {
        const quarterStart = this.startOfQuarter(rangeStart);
        const targetQuarterStart = this.startOfQuarter(targetDate);
        const wholeQuarters = this.diffInMonths(quarterStart, targetQuarterStart) / 3;
        const monthOffsetInQuarter = (targetDate.getMonth() - targetQuarterStart.getMonth() + 12) % 12;
        const monthRatio = monthOffsetInQuarter / 3;
        const dayRatio = ((targetDate.getDate() - 1) / this.getDaysInMonth(targetDate)) / 3;
        return (wholeQuarters + monthRatio + dayRatio) * this.quarterColumnWidth;
      }
      case 'Year': {
        const yearStart = this.startOfYear(rangeStart);
        const wholeYears = targetDate.getFullYear() - yearStart.getFullYear();
        const dayOffset = this.getDayOfYearOffset(targetDate) / this.getDaysInYear(targetDate);
        return (wholeYears + dayOffset) * this.yearColumnWidth;
      }
      default:
        return this.diffInDays(rangeStart, targetDate) * this.dayColumnWidth;
    }
  }

  /**
   * 実際に描画されているチャートの表示終了日を返します。
   *
   * @param fallbackRange 入力値から算出した表示期間
   * @returns マーカー計算に利用する表示終了日
   */
  private getRenderedRangeEnd(fallbackRange: VisibleDateRange): Date {
    const instance = this.ganttInstance as ExtendedGanttInstance | null;
    const renderedEnd = instance?.gantt_end;

    // ライブラリ側で補正後の終了日が取得できる場合はそちらを優先します。
    if (renderedEnd instanceof Date && !Number.isNaN(renderedEnd.getTime())) {
      return renderedEnd;
    }

    return fallbackRange.end;
  }

  private getSvgRenderedWidth(exportSvgElement: SVGSVGElement, sourceSvgElement: SVGSVGElement): number {
    return exportSvgElement.viewBox.baseVal.width
      || sourceSvgElement.viewBox.baseVal.width
      || this.getSvgLengthValueSafely(exportSvgElement, 'width')
      || this.getSvgLengthValueSafely(sourceSvgElement, 'width')
      || sourceSvgElement.getBoundingClientRect().width
      || sourceSvgElement.clientWidth
      || 1;
  }


  /**
   * 現在の SVG 内で実際に描画されているチャート領域の横方向境界を取得します。
   *
   * 表示期間外要素を除外した後の grid-background / bar などの実座標から算出することで、
   * Frappe Gantt の内部表示期間とアプリの表示期間が一致しない場合でも、
   * 出力 SVG の横幅を見えている期間ぴったりに揃えます。
   *
   * @param sourceSvgElement 画面表示中の元 SVG 要素
   * @param fallbackWidth 境界を取得できない場合に使用する代替幅
   * @returns 描画済みチャート領域の開始位置・終了位置・幅
   */
  private getSvgVisibleChartHorizontalBounds(
    sourceSvgElement: SVGSVGElement,
    fallbackWidth: number,
  ): { startX: number; endX: number; width: number } {
    const candidateSelectors = [
      '.grid-background',
      '.grid-row',
      '.row-line',
      '.tick',
      '.holiday-highlight',
      '.bar-wrapper .bar',
      '.bar-wrapper .bar-progress',
      '.bar-wrapper .bar-label',
      '.bar-wrapper .date-range-highlight',
      '.bar-wrapper .milestone',
    ].join(', ');
    const candidateElements = Array.from(sourceSvgElement.querySelectorAll<SVGGraphicsElement>(candidateSelectors));
    let minX = Number.POSITIVE_INFINITY;
    let maxX = Number.NEGATIVE_INFINITY;

    candidateElements.forEach((element) => {
      const bounds = this.getSvgGraphicsHorizontalBoundsSafely(element);

      // 実寸を取得できない要素は集計対象から除外します。
      if (!bounds) {
        return;
      }

      minX = Math.min(minX, bounds.startX);
      maxX = Math.max(maxX, bounds.endX);
    });

    if (Number.isFinite(minX) && Number.isFinite(maxX) && maxX > minX) {
      return {
        startX: minX,
        endX: maxX,
        width: Math.max(maxX - minX, 1),
      };
    }

    return {
      startX: 0,
      endX: Math.max(fallbackWidth, 1),
      width: Math.max(fallbackWidth, 1),
    };
  }

  /**
   * SVG 図形要素の横方向境界を安全に取得します。
   *
   * getBBox() は要素種別や描画状態によって例外になることがあるため、
   * 属性値から取得可能な場合はそちらもフォールバックとして使用します。
   *
   * @param element 対象の SVG 図形要素
   * @returns 横方向境界。取得できない場合は null
   */
  private getSvgGraphicsHorizontalBoundsSafely(
    element: SVGGraphicsElement,
  ): { startX: number; endX: number } | null {
    try {
      const box = element.getBBox();

      if (Number.isFinite(box.x) && Number.isFinite(box.width) && box.width > 0) {
        return {
          startX: box.x,
          endX: box.x + box.width,
        };
      }
    } catch {
      // getBBox() が取得できない場合は属性値からの推定へフォールバックします。
    }

    const xValue = this.parseSvgNumericAttribute(element.getAttribute('x'));
    const widthValue = this.parseSvgNumericAttribute(element.getAttribute('width'));

    if (xValue != null && widthValue != null && widthValue > 0) {
      return {
        startX: xValue,
        endX: xValue + widthValue,
      };
    }

    const x1Value = this.parseSvgNumericAttribute(element.getAttribute('x1'));
    const x2Value = this.parseSvgNumericAttribute(element.getAttribute('x2'));

    if (x1Value != null && x2Value != null) {
      return {
        startX: Math.min(x1Value, x2Value),
        endX: Math.max(x1Value, x2Value),
      };
    }

    const cxValue = this.parseSvgNumericAttribute(element.getAttribute('cx'));
    const radiusValue = this.parseSvgNumericAttribute(element.getAttribute('r'));

    if (cxValue != null && radiusValue != null && radiusValue > 0) {
      return {
        startX: cxValue - radiusValue,
        endX: cxValue + radiusValue,
      };
    }

    const pointsAttribute = element.getAttribute('points')?.trim() ?? '';

    if (pointsAttribute) {
      const pointXValues = pointsAttribute
        .split(/\s+/)
        .map((token) => token.split(',')[0]?.trim() ?? '')
        .map((token) => Number.parseFloat(token))
        .filter((value) => Number.isFinite(value));

      if (pointXValues.length > 0) {
        return {
          startX: Math.min(...pointXValues),
          endX: Math.max(...pointXValues),
        };
      }
    }

    return null;
  }

  /**
   * SVG 属性値を数値として安全に解釈します。
   *
   * @param value 対象属性値
   * @returns 数値化できた場合はその値。できない場合は null
   */
  private parseSvgNumericAttribute(value: string | null): number | null {
    if (!value) {
      return null;
    }

    const parsedValue = Number.parseFloat(value);

    return Number.isFinite(parsedValue) ? parsedValue : null;
  }

  /**
   * SVG の描画高さを取得します。
   *
   * @param exportSvgElement 保存対象の SVG 要素
   * @param sourceSvgElement 画面表示中の元 SVG 要素
   * @returns SVG の高さ
   */
  private getSvgRenderedHeight(exportSvgElement: SVGSVGElement, sourceSvgElement: SVGSVGElement): number {
    return exportSvgElement.viewBox.baseVal.height
      || sourceSvgElement.viewBox.baseVal.height
      || this.getSvgLengthValueSafely(exportSvgElement, 'height')
      || this.getSvgLengthValueSafely(sourceSvgElement, 'height')
      || sourceSvgElement.getBoundingClientRect().height
      || sourceSvgElement.clientHeight
      || 1;
  }

  /**
   * SVG の width / height を安全に数値化して取得します。
   * 相対値や未解決値が設定されている場合でも例外を出さず 0 を返します。
   *
   * @param svgElement 対象の SVG 要素
   * @param dimension 取得対象の寸法名
   * @returns 数値化できた寸法。取得できない場合は 0
   */
  private getSvgLengthValueSafely(svgElement: SVGSVGElement, dimension: 'width' | 'height'): number {
    try {
      const length = dimension === 'width' ? svgElement.width.baseVal : svgElement.height.baseVal;
      const value = length.value;

      if (Number.isFinite(value) && value > 0) {
        return value;
      }
    } catch {
      // 100% などの相対値で解決できない場合は属性値からの取得へフォールバックします。
    }

    const attributeValue = svgElement.getAttribute(dimension)?.trim() ?? '';

    if (attributeValue && !attributeValue.includes('%')) {
      const parsedValue = Number.parseFloat(attributeValue.replace(/px$/i, ''));

      if (Number.isFinite(parsedValue) && parsedValue > 0) {
        return parsedValue;
      }
    }

    return 0;
  }

  /**
   * SVG 単体表示時にも最低限の見た目を維持するためのフォールバック CSS を返します。
   *
   * @returns 埋め込み用 CSS 文字列
   */
  private buildFallbackSvgStyles(): string {
    return `
      .bar { fill: #d1d5db; stroke: #94a3b8; stroke-width: 1; }
      .bar-progress { fill: #475569; stroke: #334155; stroke-width: 1; }
      .bar-label { fill: #f8fafc; font-weight: 600; stroke: transparent; stroke-width: 0; }
      .grid-row { fill: #ffffff; }
      .grid-row:nth-child(even) { fill: #f8fafc; }
      .row-line, .tick, .today-highlight, .upper-line, .lower-line { stroke: #e5e7eb; }
      .phase-planning .bar, .bar.phase-planning { fill: #60a5fa; stroke: transparent; }
      .phase-planning .bar-progress, .bar-progress.phase-planning { fill: #1d4ed8; stroke: #1e40af; }
      .phase-requirements .bar, .bar.phase-requirements { fill: #4ade80; stroke: transparent; }
      .phase-requirements .bar-progress, .bar-progress.phase-requirements { fill: #15803d; stroke: #166534; }
      .phase-design .bar, .bar.phase-design { fill: #a78bfa; stroke: transparent; }
      .phase-design .bar-progress, .bar-progress.phase-design { fill: #6d28d9; stroke: #5b21b6; }
      .phase-build .bar, .bar.phase-build { fill: #2dd4bf; stroke: transparent; }
      .phase-build .bar-progress, .bar-progress.phase-build { fill: #115e59; stroke: #134e4a; }
      .phase-environment .bar, .bar.phase-environment { fill: #22d3ee; stroke: transparent; }
      .phase-environment .bar-progress, .bar-progress.phase-environment { fill: #0e7490; stroke: #155e75; }
      .phase-test .bar, .bar.phase-test { fill: #fb923c; stroke: transparent; }
      .phase-test .bar-progress, .bar-progress.phase-test { fill: #c2410c; stroke: #9a3412; }
      .phase-deploy .bar, .bar.phase-deploy { fill: #f87171; stroke: transparent; }
      .phase-deploy .bar-progress, .bar-progress.phase-deploy { fill: #b91c1c; stroke: #991b1b; }
      .project-header .bar, .bar.project-header, .section-header .bar, .bar.section-header { fill: #334155; stroke: #334155; }
      .project-header .bar-progress, .bar-progress.project-header, .section-header .bar-progress, .bar-progress.section-header { fill: #334155; stroke: #334155; }
      .project-header .bar-label, .bar-label.project-header, .section-header .bar-label, .bar-label.section-header { fill: #ffffff; font-weight: 700; stroke: transparent; }
      .section-placeholder .bar, .bar.section-placeholder, .section-placeholder .bar-progress, .bar-progress.section-placeholder, .section-placeholder .bar-label, .bar-label.section-placeholder { fill: transparent; opacity: 0; }
      .arrow { stroke: #94a3b8; }
      .details-container { fill: #ffffff; }
      .date text, .lower-text, .upper-text { fill: #374151; }
      .progress-line-underlay { fill: none; stroke: rgba(255, 255, 255, 0.78); stroke-width: 6; stroke-linejoin: round; stroke-linecap: round; }
      .progress-line-main { fill: none; stroke: #dc2626; stroke-width: 3; stroke-linejoin: round; stroke-linecap: round; }
      .progress-line-point { fill: #ffffff; stroke: #dc2626; stroke-width: 2; }
    `;
  }

  /**
   * ガントチャートを現在指定中の基準日位置までスクロールします。
   */
  protected scrollToReferenceDate(): void {
    const targetDate = this.referenceDate();

    // 入力された基準日が有効なら、その日付位置まで独自計算でスクロールします。
    if (targetDate && this.isValidDateText(targetDate)) {
      this.scrollChartToDate(targetDate);
      return;
    }

    // フォールバックとして Frappe Gantt 標準の今日移動を利用します。
    this.ganttInstance?.scroll_current();
  }

  /**
   * SVG ダウンロード時に使用するファイル名を生成します。
   *
   * @returns ダウンロード用ファイル名
   */
  private buildSvgFileName(): string {
    return `${this.buildSanitizedBaseFileName()}-${this.currentViewMode().toLowerCase()}.svg`;
  }

  /**
   * JST ベースで読込日時を文字列化します。
   *
   * @param value 読込日時
   * @returns 画面表示用の日時文字列
   */
  protected formatLoadedAt(value: Date | null): string {
    // 読込日時がない場合は空文字を返します。
    if (!value) {
      return '';
    }

    return new Intl.DateTimeFormat('ja-JP', {
      timeZone: 'Asia/Tokyo',
      year: 'numeric',
      month: '2-digit',
      day: '2-digit',
      hour: '2-digit',
      minute: '2-digit',
      second: '2-digit',
    }).format(value);
  }

  /**
   * 表示プリセットシートの行一覧から、表示プリセット定義を正規化します。
   *
   * @param rows シート行一覧
   * @returns 正規化した表示プリセット定義と補足メッセージ一覧
   */
  private normalizeViewPresetSheetDefinition(rows: ReadonlyArray<ReadonlyArray<unknown>>): { file: ViewPresetFileDefinition; messages: string[] } {
    const tableRows = this.extractViewPresetSheetTableRows(rows);

    if (tableRows.length === 0) {
      throw new Error('表示プリセットシートに有効な行がありません。');
    }

    const headerRow = tableRows[0] ?? [];
    const dataRows = tableRows.slice(1).filter((row) => row.some((cell) => this.normalizeImportedViewPresetSheetCellValue(cell).trim() !== ''));

    if (dataRows.length === 0) {
      throw new Error('表示プリセットシートにデータ行がありません。');
    }

    const columnIndexes = this.createViewPresetSheetColumnIndexMap(headerRow);

    if (columnIndexes.name == null) {
      throw new Error('表示プリセットシートに必須列「名前」がありません。');
    }

    const rawPresets = dataRows.map((row) => {
      const presetName = this.getViewPresetSheetCellValue(row, columnIndexes.name);
      const rawMode = this.getViewPresetSheetCellValue(row, columnIndexes.mode) || this.inferTaskPresentationModeFromPresetName(presetName);

      return {
        id: this.getViewPresetSheetCellValue(row, columnIndexes.id),
        name: presetName,
        settings: {
          mode: rawMode,
          viewMode: this.parseViewPresetSheetViewModeValue(this.getViewPresetSheetCellValue(row, columnIndexes.viewMode)),
          showDetailPanel: this.parseViewPresetSheetBooleanValue(this.getViewPresetSheetCellValue(row, columnIndexes.showDetailPanel)),
          customerTaskLevel: this.parseViewPresetSheetNumberValue(this.getViewPresetSheetCellValue(row, columnIndexes.customerTaskLevel)),
          quarterStartMonth: this.parseViewPresetSheetNumberValue(this.getViewPresetSheetCellValue(row, columnIndexes.quarterStartMonth)),
          baseDate: this.getViewPresetSheetCellValue(row, columnIndexes.baseDate),
        },
      };
    });

    const defaultPresetId = dataRows.reduce<string | undefined>((selectedPresetId, row) => {
      if (selectedPresetId) {
        return selectedPresetId;
      }

      const defaultCellValue = this.getViewPresetSheetCellValue(row, columnIndexes.defaultPreset);
      const presetId = this.getViewPresetSheetCellValue(row, columnIndexes.id);

      if (!this.parseViewPresetSheetBooleanValue(defaultCellValue)) {
        return undefined;
      }

      return presetId || undefined;
    }, undefined);

    return this.normalizeViewPresetFileDefinition(JSON.stringify({
      schemaVersion: 1,
      defaultPresetId,
      presets: rawPresets,
    }));
  }


  /**
   * 表示プリセットシート内から表部分だけを切り出します。
   * ヘッダー候補が見つからない場合は、元の行一覧をそのまま返します。
   *
   * @param rows 元の行一覧
   * @returns 表部分の行一覧
   */
  private extractViewPresetSheetTableRows(rows: ReadonlyArray<ReadonlyArray<unknown>>): ReadonlyArray<ReadonlyArray<unknown>> {
    const detectedRange = this.detectViewPresetSheetTableRange(rows);

    if (!detectedRange) {
      return rows;
    }

    return rows
      .slice(detectedRange.headerRowIndex)
      .map((row) => row.slice(detectedRange.startColumnIndex, detectedRange.endColumnIndex + 1));
  }

  /**
   * 表示プリセットシート内からヘッダー行と表の開始列を検出します。
   *
   * @param rows 元の行一覧
   * @returns 検出結果。見つからない場合は null
   */
  private detectViewPresetSheetTableRange(
    rows: ReadonlyArray<ReadonlyArray<unknown>>,
  ): { headerRowIndex: number; startColumnIndex: number; endColumnIndex: number } | null {
    const candidates: Array<{ headerRowIndex: number; startColumnIndex: number; endColumnIndex: number; score: number; hasRequiredHeaders: boolean }> = [];

    rows.forEach((row, rowIndex) => {
      const detectedColumnIndexes: number[] = [];
      let hasNameHeader = false;

      row.forEach((cell, columnIndex) => {
        const normalizedHeader = this.normalizeImportedViewPresetSheetHeaderName(cell);

        if (!this.isViewPresetSheetSupportedHeader(normalizedHeader)) {
          return;
        }

        detectedColumnIndexes.push(columnIndex);

        if (normalizedHeader === 'name' || normalizedHeader === '名前' || normalizedHeader === 'プリセット名') {
          hasNameHeader = true;
        }
      });

      if (detectedColumnIndexes.length === 0) {
        return;
      }

      const startColumnIndex = Math.min(...detectedColumnIndexes);
      const endColumnIndex = Math.max(...detectedColumnIndexes, this.findLastNonEmptyImportedViewPresetSheetColumnIndex(row));
      const score = (hasNameHeader ? 1000 : 0) + (detectedColumnIndexes.length * 100) - startColumnIndex;

      candidates.push({
        headerRowIndex: rowIndex,
        startColumnIndex,
        endColumnIndex,
        score,
        hasRequiredHeaders: hasNameHeader,
      });
    });

    if (candidates.length === 0) {
      return null;
    }

    const selectedCandidate = candidates.reduce((bestCandidate, currentCandidate) => {
      return currentCandidate.score > bestCandidate.score ? currentCandidate : bestCandidate;
    });

    if (!selectedCandidate.hasRequiredHeaders) {
      return null;
    }

    return {
      headerRowIndex: selectedCandidate.headerRowIndex,
      startColumnIndex: selectedCandidate.startColumnIndex,
      endColumnIndex: selectedCandidate.endColumnIndex,
    };
  }

  /**
   * 表示プリセットシートで認識するヘッダーかどうかを判定します。
   *
   * @param normalizedHeader 正規化済みヘッダー文字列
   * @returns 判定結果
   */
  private isViewPresetSheetSupportedHeader(normalizedHeader: string): boolean {
    return [
      '既定',
      'default',
      'defaultpreset',
      'id',
      'name',
      '名前',
      'プリセット名',
      'mode',
      'モード',
      'viewmode',
      '表示',
      '表示単位',
      'showdetailpanel',
      '詳細バー表示',
      'customertasklevel',
      '顧客向けタスクレベル',
      '表示する階層',
      '表示階層',
      'タスクレベル',
      'customerdisplayorder',
      '顧客向け表示順位',
      '表示順位',
      'quarterstartmonth',
      '四半期起点月',
      'basedate',
      '基準日',
    ].includes(normalizedHeader);
  }

  /**
   * 表示プリセットシートのヘッダー文字列を比較用に正規化します。
   *
   * @param value 元セル値
   * @returns 正規化済みヘッダー文字列
   */
  private normalizeImportedViewPresetSheetHeaderName(value: unknown): string {
    return this.normalizeImportedViewPresetSheetCellValue(value)
      .trim()
      .toLowerCase()
      .replace(/[\s_-]+/g, '');
  }

  /**
   * 表示プリセットシート行の最終入力列番号を取得します。
   *
   * @param row 行データ
   * @returns 最終入力列番号。空行の場合は 0
   */
  private findLastNonEmptyImportedViewPresetSheetColumnIndex(row: ReadonlyArray<unknown>): number {
    for (let columnIndex = row.length - 1; columnIndex >= 0; columnIndex -= 1) {
      if (this.normalizeImportedViewPresetSheetCellValue(row[columnIndex]).trim() !== '') {
        return columnIndex;
      }
    }

    return 0;
  }

  /**
   * 表示プリセットシートのヘッダー行から列番号対応表を構築します。
   *
   * @param headerRow ヘッダー行
   * @returns 列番号対応表
   */
  private createViewPresetSheetColumnIndexMap(headerRow: ReadonlyArray<unknown>): Record<'defaultPreset' | 'id' | 'name' | 'mode' | 'viewMode' | 'showDetailPanel' | 'customerTaskLevel' | 'quarterStartMonth' | 'baseDate', number | null> {
    const indexes: Record<'defaultPreset' | 'id' | 'name' | 'mode' | 'viewMode' | 'showDetailPanel' | 'customerTaskLevel' | 'quarterStartMonth' | 'baseDate', number | null> = {
      defaultPreset: null,
      id: null,
      name: null,
      mode: null,
      viewMode: null,
      showDetailPanel: null,
      customerTaskLevel: null,
      quarterStartMonth: null,
      baseDate: null,
    };

    headerRow.forEach((cell, index) => {
      const normalizedHeader = this.normalizeImportedViewPresetSheetHeaderName(cell);

      switch (normalizedHeader) {
        case '既定':
        case 'default':
        case 'defaultpreset':
          indexes.defaultPreset ??= index;
          break;
        case 'id':
          indexes.id ??= index;
          break;
        case 'name':
        case '名前':
        case 'プリセット名':
          indexes.name ??= index;
          break;
        case 'mode':
        case 'モード':
          indexes.mode ??= index;
          break;
        case 'viewmode':
        case '表示':
        case '表示単位':
          indexes.viewMode ??= index;
          break;
        case 'showdetailpanel':
        case '詳細バー表示':
          indexes.showDetailPanel ??= index;
          break;
        case 'customertasklevel':
        case '顧客向けタスクレベル':
        case '表示する階層':
        case '表示階層':
        case 'タスクレベル':
        case 'customerdisplayorder':
        case '顧客向け表示順位':
        case '表示順位':
          indexes.customerTaskLevel ??= index;
          break;
        case 'quarterstartmonth':
        case '四半期起点月':
          indexes.quarterStartMonth ??= index;
          break;
        case 'basedate':
        case '基準日':
          indexes.baseDate ??= index;
          break;
      }
    });

    return indexes;
  }

  /**
   * 表示プリセットシートの指定列から文字列値を取得します。
   *
   * @param row データ行
   * @param columnIndex 列番号
   * @returns 正規化済み文字列
   */
  private getViewPresetSheetCellValue(row: ReadonlyArray<unknown>, columnIndex: number | null): string {
    if (columnIndex == null) {
      return '';
    }

    return this.normalizeImportedViewPresetSheetCellValue(row[columnIndex]);
  }

  /**
   * 表示プリセットシートのセル値を文字列へ正規化します。
   *
   * @param value 元セル値
   * @returns 正規化済み文字列
   */
  private normalizeImportedViewPresetSheetCellValue(value: unknown): string {
    if (value == null) {
      return '';
    }

    if (value instanceof Date) {
      return this.toDateText(value);
    }

    return String(value).trim();
  }

  /**
   * 表示プリセットシートの文字列値を真偽値へ変換します。
   *
   * @param value 元文字列
   * @returns 真偽値
   */
  private parseViewPresetSheetBooleanValue(value: string): boolean {
    const normalizedValue = value.trim().toLowerCase();
    return normalizedValue === 'true'
      || normalizedValue === '1'
      || normalizedValue === 'yes'
      || normalizedValue === 'y'
      || normalizedValue === 'はい'
      || normalizedValue === '表示'
      || normalizedValue === '表示する'
      || normalizedValue === 'on'
      || normalizedValue === '○'
      || normalizedValue === '◯';
  }

  /**
   * 表示プリセットシートの表示文字列を内部の表示粒度値へ変換します。
   *
   * @param value 元文字列
   * @returns 内部の表示粒度値。変換できない場合は元文字列
   */
  private parseViewPresetSheetViewModeValue(value: string): string {
    const normalizedValue = value.trim();

    if (!normalizedValue) {
      return '';
    }

    const matchedEntry = Object.entries(this.viewModeLabels)
      .find(([, label]) => label === normalizedValue);

    if (matchedEntry) {
      return matchedEntry[0];
    }

    return normalizedValue;
  }

  /**
   * 表示プリセットシートの文字列値を数値へ変換します。
   *
   * @param value 元文字列
   * @returns 数値。変換できない場合は undefined
   */
  private parseViewPresetSheetNumberValue(value: string): number | undefined {
    const normalizedValue = value.trim();

    if (!normalizedValue) {
      return undefined;
    }

    const parsedValue = Number(normalizedValue);
    return Number.isFinite(parsedValue) ? parsedValue : undefined;
  }

  /**
   * 表示プリセット JSON 文字列を正規化し、アプリで扱える構造へ変換します。
   *
   * @param jsonText 読み込んだ JSON 文字列
   * @returns 正規化した表示プリセット定義と補足メッセージ一覧
   */
  private normalizeViewPresetFileDefinition(jsonText: string): { file: ViewPresetFileDefinition; messages: string[] } {
    let parsedValue: unknown;

    try {
      // まずは JSON として構文解析します。
      parsedValue = JSON.parse(jsonText);
    } catch {
      throw new Error('表示プリセット JSON の形式が不正です。');
    }

    const rootRecord = this.toObjectRecord(parsedValue);

    if (!rootRecord) {
      throw new Error('表示プリセット JSON のルートはオブジェクトである必要があります。');
    }

    const messages: string[] = [];
    const schemaVersion = typeof rootRecord['schemaVersion'] === 'number'
      ? Math.floor(rootRecord['schemaVersion'])
      : 1;

    // 現在は schemaVersion 1 のみを扱いますが、未知の値でも読める範囲は読み込みます。
    if (schemaVersion !== 1) {
      messages.push(`schemaVersion=${schemaVersion} は未確認です。互換範囲で読み込みました。`);
    }

    const rawPresets = Array.isArray(rootRecord['presets']) ? rootRecord['presets'] : [];
    const normalizedPresets: ViewPresetDefinition[] = [];
    const usedPresetIds = new Set<string>();

    rawPresets.forEach((rawPreset, index) => {
      const normalizedResult = this.normalizeViewPresetDefinition(rawPreset, index + 1, usedPresetIds);

      // 正規化できたプリセットだけを結果へ取り込みます。
      if (normalizedResult.preset) {
        normalizedPresets.push(normalizedResult.preset);
      }

      messages.push(...normalizedResult.messages);
    });

    if (normalizedPresets.length === 0) {
      throw new Error('有効な表示プリセットが 1 件も含まれていません。');
    }

    const requestedDefaultPresetId = typeof rootRecord['defaultPresetId'] === 'string'
      ? rootRecord['defaultPresetId'].trim()
      : '';
    const defaultPresetId = this.resolveDefaultViewPresetId(requestedDefaultPresetId, normalizedPresets);

    if (requestedDefaultPresetId && requestedDefaultPresetId !== defaultPresetId) {
      messages.push('defaultPresetId が見つからなかったため、先頭の表示プリセットを既定値として適用しました。');
    }

    return {
      file: {
        schemaVersion,
        defaultPresetId,
        presets: normalizedPresets,
      },
      messages,
    };
  }

  /**
   * 表示プリセット 1 件分を正規化します。
   *
   * @param rawPreset 正規化対象プリセット
   * @param index 表示用の通番
   * @param usedPresetIds 既に使用済みのプリセット ID 一覧
   * @returns 正規化結果
   */
  private normalizeViewPresetDefinition(
    rawPreset: unknown,
    index: number,
    usedPresetIds: Set<string>,
  ): { preset: ViewPresetDefinition | null; messages: string[] } {
    const presetRecord = this.toObjectRecord(rawPreset);
    const messages: string[] = [];

    if (!presetRecord) {
      return {
        preset: null,
        messages: [`${index} 件目の表示プリセットはオブジェクトではないため読み込みをスキップしました。`],
      };
    }

    const rawName = typeof presetRecord['name'] === 'string' ? presetRecord['name'].trim() : '';
    const normalizedName = rawName || `プリセット${index}`;

    if (!rawName) {
      messages.push(`${index} 件目の表示プリセットに name が無かったため、「${normalizedName}」を補いました。`);
    }

    const rawId = typeof presetRecord['id'] === 'string' ? presetRecord['id'].trim() : '';
    const normalizedBaseId = rawId || this.toViewPresetId(normalizedName);

    if (!rawId) {
      messages.push(`${index} 件目の表示プリセットに id が無かったため、自動採番しました。`);
    }

    const uniquePresetId = this.ensureUniqueViewPresetId(normalizedBaseId, usedPresetIds);

    if (uniquePresetId !== normalizedBaseId) {
      messages.push(`${index} 件目の表示プリセット ID が重複していたため、「${uniquePresetId}」へ変更しました。`);
    }

    const settingsRecord = this.toObjectRecord(presetRecord['settings']);

    if (!settingsRecord) {
      return {
        preset: null,
        messages: [...messages, `${index} 件目の表示プリセットは settings を解釈できなかったため読み込みをスキップしました。`],
      };
    }

    const normalizedSettings = this.normalizeViewPresetSettings(settingsRecord, index);
    messages.push(...normalizedSettings.messages);

    return {
      preset: {
        id: uniquePresetId,
        name: normalizedName,
        settings: normalizedSettings.settings,
      },
      messages,
    };
  }

  /**
   * 表示プリセット名から既定の表示対象モードを推定します。
   *
   * @param presetName プリセット名
   * @returns 推定した表示対象モード
   */
  private inferTaskPresentationModeFromPresetName(presetName: string): TaskPresentationMode {
    const normalizedName = presetName.trim().toLowerCase();

    if (!normalizedName) {
      return 'management';
    }

    if (
      normalizedName.includes('顧客')
      || normalizedName.includes('customer')
      || normalizedName.includes('階層')
      || normalizedName.includes('共有')
    ) {
      return 'customer';
    }

    if (
      normalizedName.includes('管理')
      || normalizedName.includes('management')
      || normalizedName.includes('すべて')
      || normalizedName.includes('全体')
    ) {
      return 'management';
    }

    return 'management';
  }

  /**
   * 表示プリセット settings オブジェクトを正規化します。
   *
   * @param settingsRecord 正規化対象 settings
   * @param index 表示用の通番
   * @returns 正規化済み settings と補足メッセージ一覧
   */
  private normalizeViewPresetSettings(
    settingsRecord: Record<string, unknown>,
    index: number,
  ): { settings: ViewPresetSettings; messages: string[] } {
    const defaultSettings = this.createDefaultViewPresetSettings();
    const messages: string[] = [];

    const rawMode = settingsRecord['mode'];
    const normalizedMode: TaskPresentationMode = rawMode === 'customer' || rawMode === 'management'
      ? rawMode
      : defaultSettings.mode;

    if (normalizedMode !== rawMode) {
      messages.push(`${index} 件目の settings.mode が不正なため、「${normalizedMode}」を適用しました。`);
    }

    const rawViewMode = settingsRecord['viewMode'];
    const normalizedViewMode = this.isGanttViewMode(rawViewMode)
      ? rawViewMode
      : defaultSettings.viewMode;

    if (normalizedViewMode !== rawViewMode) {
      messages.push(`${index} 件目の settings.viewMode が不正なため、「${this.viewModeLabels[normalizedViewMode]}」を適用しました。`);
    }

    const rawShowDetailPanel = settingsRecord['showDetailPanel'];
    const normalizedShowDetailPanel = typeof rawShowDetailPanel === 'boolean'
      ? rawShowDetailPanel
      : defaultSettings.showDetailPanel;

    if (normalizedShowDetailPanel !== rawShowDetailPanel) {
      messages.push(`${index} 件目の settings.showDetailPanel が不正なため、既定値を適用しました。`);
    }

    const rawCustomerTaskLevelSource = settingsRecord['customerTaskLevel'] ?? settingsRecord['customerDisplayOrder'];
    const rawCustomerTaskLevel = typeof rawCustomerTaskLevelSource === 'number'
      ? rawCustomerTaskLevelSource
      : Number(rawCustomerTaskLevelSource);
    const normalizedCustomerTaskLevel = Number.isFinite(rawCustomerTaskLevel) && rawCustomerTaskLevel >= 0
      ? Math.floor(rawCustomerTaskLevel)
      : defaultSettings.customerTaskLevel;

    if (normalizedCustomerTaskLevel !== rawCustomerTaskLevel) {
      messages.push(`${index} 件目の settings.customerTaskLevel が不正なため、「${normalizedCustomerTaskLevel}」を適用しました。`);
    }

    const rawQuarterStartMonth = typeof settingsRecord['quarterStartMonth'] === 'number'
      ? settingsRecord['quarterStartMonth']
      : Number(settingsRecord['quarterStartMonth']);
    const normalizedQuarterStartMonth = Number.isInteger(rawQuarterStartMonth) && rawQuarterStartMonth >= 1 && rawQuarterStartMonth <= 12
      ? rawQuarterStartMonth
      : defaultSettings.quarterStartMonth;

    if (normalizedQuarterStartMonth !== rawQuarterStartMonth) {
      messages.push(`${index} 件目の settings.quarterStartMonth が不正なため、「${normalizedQuarterStartMonth}」を適用しました。`);
    }

    const rawBaseDate = typeof settingsRecord['baseDate'] === 'string' ? settingsRecord['baseDate'].trim() : '';
    const normalizedBaseDate = this.isValidDateText(rawBaseDate) ? rawBaseDate : defaultSettings.baseDate;

    if (normalizedBaseDate !== rawBaseDate) {
      messages.push(`${index} 件目の settings.baseDate が不正なため、「${normalizedBaseDate}」を適用しました。`);
    }

    return {
      settings: {
        mode: normalizedMode,
        viewMode: normalizedViewMode,
        showDetailPanel: normalizedShowDetailPanel,
        customerTaskLevel: normalizedCustomerTaskLevel,
        quarterStartMonth: normalizedQuarterStartMonth,
        baseDate: normalizedBaseDate,
      },
      messages,
    };
  }

  /**
   * 画面初期表示で利用する組み込みの表示プリセット一覧を返します。
   *
   * @returns 組み込みの表示プリセット一覧
   */
  private createBuiltInViewPresetDefinitions(): ViewPresetDefinition[] {
    const defaultSettings = this.createDefaultViewPresetSettings();

    return [
      {
        id: BUILT_IN_VIEW_PRESET_IDS.management,
        name: 'すべて表示',
        settings: {
          ...defaultSettings,
          mode: 'management',
        },
      },
      {
        id: BUILT_IN_VIEW_PRESET_IDS.customer,
        name: '階層で絞り込み',
        settings: {
          ...defaultSettings,
          mode: 'customer',
        },
      },
    ];
  }

  /**
   * 表示プリセット未指定時に使う既定値を組み立てます。
   *
   * @returns 既定の表示プリセット設定値
   */
  private createDefaultViewPresetSettings(): ViewPresetSettings {
    return {
      mode: 'management',
      viewMode: 'Day',
      showDetailPanel: false,
      customerTaskLevel: 0,
      quarterStartMonth: 1,
      baseDate: this.getCurrentJstDateString(),
    };
  }

  /**
   * 表示粒度を画面状態へ反映し、必要に応じて選択中プリセットと描画済みチャートを同期します。
   *
   * @param viewMode 反映する表示粒度
   * @param options 同期方法の指定
   */
  private setCurrentViewMode(
    viewMode: GanttViewMode,
    options: { readonly synchronizeSelectedPreset: boolean; readonly refreshRenderedChart: boolean },
  ): void {
    // 現在の画面状態を更新します。
    this.currentViewMode.set(viewMode);

    // 表示プリセットが選択されている場合は、その表示粒度も同じ値へ更新します。
    if (options.synchronizeSelectedPreset) {
      this.synchronizeSelectedViewPresetViewMode(viewMode);
    }

    // 既に描画済みのガントチャートがある場合だけ、描画中インスタンスへも反映します。
    if (options.refreshRenderedChart) {
      // 表示粒度変更後にイナズマ線や基準日線が古い描画座標を参照しないよう、
      // 表示粒度切り替え時はガント全体を描き直します。
      this.renderGantt();
    }
  }

  /**
   * 選択中の表示プリセットに保持している表示粒度を現在値へ同期します。
   *
   * @param viewMode 同期する表示粒度
   */
  private synchronizeSelectedViewPresetViewMode(viewMode: GanttViewMode): void {
    const selectedPresetId = this.selectedViewPresetId().trim();

    // 表示プリセット未選択なら同期対象がないため、そのまま終了します。
    if (!selectedPresetId) {
      return;
    }

    const currentPresets = this.viewPresetDefinitions();
    let hasUpdatedPreset = false;
    const synchronizedPresets = currentPresets.map((preset: ViewPresetDefinition) => {
      // 選択中プリセット以外は変更しません。
      if (preset.id !== selectedPresetId) {
        return preset;
      }

      // 既に同じ表示粒度なら再生成しません。
      if (preset.settings.viewMode === viewMode) {
        return preset;
      }

      hasUpdatedPreset = true;
      return {
        ...preset,
        settings: {
          ...preset.settings,
          viewMode,
        },
      };
    });

    // 実際に変化があった場合のみ signal を更新します。
    if (hasUpdatedPreset) {
      this.viewPresetDefinitions.set(synchronizedPresets);
    }
  }


  /**
   * 選択中の表示プリセットに保持している表示モードを現在値へ同期します。
   *
   * @param mode 同期する表示モード
   */
  private synchronizeSelectedViewPresetTaskPresentationMode(mode: TaskPresentationMode): void {
    const selectedPresetId = this.selectedViewPresetId().trim();

    // 表示プリセット未選択なら同期対象がないため、そのまま終了します。
    if (!selectedPresetId) {
      return;
    }

    const currentPresets = this.viewPresetDefinitions();
    let hasUpdatedPreset = false;
    const synchronizedPresets = currentPresets.map((preset: ViewPresetDefinition) => {
      // 選択中プリセット以外は変更しません。
      if (preset.id !== selectedPresetId) {
        return preset;
      }

      // 既に同じ表示モードなら再生成しません。
      if (preset.settings.mode === mode) {
        return preset;
      }

      hasUpdatedPreset = true;
      return {
        ...preset,
        settings: {
          ...preset.settings,
          mode,
        },
      };
    });

    // 実際に変化があった場合のみ signal を更新します。
    if (hasUpdatedPreset) {
      this.viewPresetDefinitions.set(synchronizedPresets);
    }
  }

  /**
   * 表示プリセットを画面へ適用します。
   *
   * @param preset 適用対象プリセット
   */
  private applyViewPresetDefinition(preset: ViewPresetDefinition): void {
    // プリセットの各設定値を画面状態へ反映します。
    this.taskPresentationMode.set(preset.settings.mode);
    this.setCurrentViewMode(preset.settings.viewMode, { synchronizeSelectedPreset: false, refreshRenderedChart: false });
    this.showTaskDetailBar.set(preset.settings.showDetailPanel);
    this.customerVisibleTaskLevel.set(preset.settings.customerTaskLevel);
    this.quarterStartMonth.set(preset.settings.quarterStartMonth);
    this.referenceDate.set(preset.settings.baseDate);
    this.syncSelectionWithCurrentTaskPresentationMode();

    // タスク表示中のみ、ガントチャートを 1 回だけ再描画します。
    if (this.hasTasks()) {
      this.renderGantt();
    }
  }

  /**
   * 既定プリセット ID を安全に解決します。
   *
   * @param requestedPresetId JSON 側で要求された既定プリセット ID
   * @param presets 利用可能なプリセット一覧
   * @returns 実際に適用するプリセット ID
   */
  private resolveDefaultViewPresetId(requestedPresetId: string | undefined, presets: readonly ViewPresetDefinition[]): string {
    const normalizedRequestedId = requestedPresetId?.trim() ?? '';

    if (normalizedRequestedId && presets.some((preset: ViewPresetDefinition) => preset.id === normalizedRequestedId)) {
      return normalizedRequestedId;
    }

    return presets[0]?.id ?? '';
  }

  /**
   * 表示プリセット名から安全なプリセット ID を生成します。
   *
   * @param value 元になる表示プリセット名
   * @returns 識別子として使える ID
   */
  private toViewPresetId(value: string): string {
    const normalizedValue = value
      .trim()
      .toLowerCase()
      .replace(/[^a-z0-9._-]+/g, '-')
      .replace(/-+/g, '-')
      .replace(/^-|-$/g, '');

    return normalizedValue || 'view-preset';
  }

  /**
   * 使用済み一覧を見ながら、一意な表示プリセット ID を生成します。
   *
   * @param baseId 元になるプリセット ID
   * @param usedPresetIds 既に使用済みのプリセット ID 一覧
   * @returns 一意化済みのプリセット ID
   */
  private ensureUniqueViewPresetId(baseId: string, usedPresetIds: Set<string>): string {
    const normalizedBaseId = baseId.trim() || 'view-preset';

    if (!usedPresetIds.has(normalizedBaseId)) {
      usedPresetIds.add(normalizedBaseId);
      return normalizedBaseId;
    }

    let suffix = 2;
    let candidateId = `${normalizedBaseId}-${suffix}`;

    // 未使用 ID が見つかるまで連番を付けます。
    while (usedPresetIds.has(candidateId)) {
      suffix += 1;
      candidateId = `${normalizedBaseId}-${suffix}`;
    }

    usedPresetIds.add(candidateId);
    return candidateId;
  }

  /**
   * 比較用に表示プリセット名を正規化します。
   *
   * @param value 元の表示プリセット名
   * @returns 比較用の正規化済み名前
   */
  private normalizeViewPresetName(value: string): string {
    return normalizeViewPresetNameUtil(value);
  }

  /**
   * 同名の表示プリセットが既に存在するか判定します。
   *
   * @param name 判定対象の表示プリセット名
   * @param excludePresetId 自身を除外したい場合のプリセット ID
   * @returns 同名プリセットが存在する場合 true
   */
  private hasOtherViewPresetWithSameName(name: string, excludePresetId = ''): boolean {
    const normalizedName = this.normalizeViewPresetName(name);
    const normalizedExcludePresetId = excludePresetId.trim();

    // 空文字は重複判定対象にしません。
    if (!normalizedName) {
      return false;
    }

    return hasOtherViewPresetWithSameNameUtil(
      this.viewPresetDefinitions(),
      normalizedName,
      normalizedExcludePresetId,
    );
  }

  /**
   * 未知値を object record として扱えるか判定し、扱える場合だけ返します。
   *
   * @param value 判定対象値
   * @returns object record として扱える場合はその値
   */
  private toObjectRecord(value: unknown): Record<string, unknown> | null {
    if (value == null || typeof value !== 'object' || Array.isArray(value)) {
      return null;
    }

    return value as Record<string, unknown>;
  }

  /**
   * 値がサポート対象の表示粒度かどうかを判定します。
   *
   * @param value 判定対象値
   * @returns サポート対象の表示粒度なら true
   */
  private isGanttViewMode(value: unknown): value is GanttViewMode {
    return value === 'Day'
      || value === 'Week'
      || value === 'TwoWeek'
      || value === 'Month'
      || value === 'Quarter'
      || value === 'Year';
  }

  /**
   * 複数ファイルから取り込んだソース一覧を解析して画面状態へ反映します。
   * 複数ファイルが指定された場合は、最上位タスク単位で 1 つのガントチャートへまとめます。
   *
   * @param sources 読み込み元ソース一覧
   * @param importWarnings 取り込み段階の補足メッセージ一覧
   */
  private applyImportedSources(sources: ReadonlyArray<ImportedTaskSource>, importWarnings: ReadonlyArray<string> = []): void {
    const mergedTasks: GuanttScopeTask[] = [];
    const errorMessages: string[] = [];
    const warningMessages = [...importWarnings];
    const sourceNames: string[] = [];

    // 各入力ソースを順番に解析し、最上位タスク単位で結合できる形へ正規化します。
    sources.forEach((source) => {
      const result = this.guanttScopeService.parse(source.csvText);
      const normalizedTasks = this.normalizeTasksForProjectView(result.tasks, source.sourceName);

      mergedTasks.push(...normalizedTasks);
      sourceNames.push(source.sourceName);
      errorMessages.push(...result.errors.map((error) => `${source.sourceName} / ${error.rowNumber} 行目: ${error.message}`));
      warningMessages.push(...result.warnings.map((message) => `${source.sourceName}: ${message}`));
    });

    // 画面表示用の状態を更新します。
    const normalizedMergedTasks = this.normalizeTaskCollection(mergedTasks);
    this.selectedFileName.set(this.buildLoadedSourceLabel(sourceNames));
    this.setTasksState(normalizedMergedTasks);
    this.errorMessages.set(errorMessages);
    this.warningMessages.set(warningMessages);
    this.loadedAt.set(new Date());
    this.selectedTaskId.set(null);
    this.selectedSectionName.set(null);
    this.sectionEditDrawerOpen.set(false);
    this.sectionEditErrorMessages.set([]);
    this.taskEditDrawerOpen.set(false);
    this.taskEditErrorMessages.set([]);
    this.taskAddDrawerOpen.set(false);
    this.taskAddErrorMessages.set([]);
    this.sectionAddDrawerOpen.set(false);
    this.sectionAddErrorMessages.set([]);
    this.requestWindowTitleSync();

    // 有効なタスクがあれば初期表示期間を設定して描画し、なければクリアします。
    if (normalizedMergedTasks.length > 0) {
      const editableTasks = normalizedMergedTasks.filter((task) => this.isEditableTask(task));
      const defaultRange = this.getDefaultTaskRange(editableTasks);
      this.displayStartDate.set(defaultRange.start);
      this.displayEndDate.set(defaultRange.end);
      this.dateControlErrorMessage.set('');
      this.renderGantt();
    } else {
      this.clearGantt();
    }
  }

  /**
   * 読み込んだファイル一覧の表示ラベルを組み立てます。
   *
   * @param sourceNames 読み込んだファイル名一覧
   * @returns 画面表示用ラベル
   */
  private buildLoadedSourceLabel(sourceNames: readonly string[]): string {
    if (sourceNames.length === 0) {
      return '';
    }

    if (sourceNames.length === 1) {
      return sourceNames[0];
    }

    return `${sourceNames[0]} ほか ${sourceNames.length - 1} 件`;
  }

  /**
   * タスク一覧へ最上位タスク名と一意 ID を補完し、複数最上位タスクを同時表示しやすい形へ正規化します。
   *
   * @param tasks CSV から読み込んだ元タスク一覧
   * @param sourceName 読み込み元ファイル名
   * @returns 最上位タスク表示向けに正規化したタスク一覧
   */
  private normalizeTasksForProjectView(tasks: readonly GuanttScopeTask[], sourceName: string): GuanttScopeTask[] {
    const fallbackProjectName = this.toProjectNameFromSource(sourceName);
    const scopeIdMaps = new Map<string, Map<string, string>>();
    const scopedProjectTasks = new Map<string, GuanttScopeTask[]>();

    // 最上位タスク単位の ID マップを先に構築し、最上位タスクごとの ID 重複を吸収します。
    tasks.forEach((task) => {
      const projectName = task.project?.trim() || fallbackProjectName;
      const scopeKey = this.buildProjectScopeKey(sourceName, projectName);
      const idMap = scopeIdMaps.get(scopeKey) ?? new Map<string, string>();
      const projectTasks = scopedProjectTasks.get(scopeKey) ?? [];

      idMap.set(task.id, this.buildScopedTaskId(scopeKey, task.id));
      projectTasks.push(task);
      scopeIdMaps.set(scopeKey, idMap);
      scopedProjectTasks.set(scopeKey, projectTasks);
    });

    return tasks.map((task) => {
      const projectName = task.project?.trim() || fallbackProjectName;
      const scopeKey = this.buildProjectScopeKey(sourceName, projectName);
      const idMap = scopeIdMaps.get(scopeKey) ?? new Map<string, string>();
      const projectTasks = scopedProjectTasks.get(scopeKey) ?? [];

      return {
        ...task,
        id: idMap.get(task.id) ?? this.buildScopedTaskId(scopeKey, task.id),
        project: projectName,
        parentId: task.parentId ? (idMap.get(task.parentId) ?? task.parentId) : undefined,
        dependencies: this.normalizeScopedDependencies(task.dependencies, idMap, projectTasks),
      };
    });
  }


  /**
   * 画面状態へ反映する前に、階層情報とプレースホルダー行を正規化します。
   *
   * @param tasks 正規化対象タスク一覧
   * @returns 正規化後タスク一覧
   */
  private normalizeTaskCollection(tasks: readonly GuanttScopeTask[]): GuanttScopeTask[] {
    const normalizedGroupingTasks = this.normalizeRootTaskGrouping(tasks);
    const groupedTasks = new Map<string, {
      editableTasks: GuanttScopeTask[];
      placeholderTasks: GuanttScopeTask[];
      headerTasks: GuanttScopeTask[];
      firstAppearanceIndex: number;
    }>();

    normalizedGroupingTasks.forEach((task, index) => {
      const projectName = task.project?.trim() || '最上位タスク未設定';
      let currentGroup = groupedTasks.get(projectName);

      if (!currentGroup) {
        currentGroup = {
          editableTasks: [],
          placeholderTasks: [],
          headerTasks: [],
          firstAppearanceIndex: index,
        };
        groupedTasks.set(projectName, currentGroup);
      }

      if (this.isProjectHeaderTask(task)) {
        currentGroup.headerTasks.push(task);
        return;
      }

      if (this.isSectionPlaceholderTask(task)) {
        currentGroup.placeholderTasks.push(task);
        return;
      }

      currentGroup.editableTasks.push(task);
    });

    const orderedProjectNames = Array.from(groupedTasks.entries())
      .sort(([leftProjectName, leftGroup], [rightProjectName, rightGroup]) => {
        const leftRepresentative = this.resolveProjectOrderRepresentativeTask(leftGroup.editableTasks);
        const rightRepresentative = this.resolveProjectOrderRepresentativeTask(rightGroup.editableTasks);
        const leftSortOrder = leftRepresentative?.task.sortOrder;
        const rightSortOrder = rightRepresentative?.task.sortOrder;

        if (typeof leftSortOrder === 'number' && typeof rightSortOrder === 'number' && leftSortOrder !== rightSortOrder) {
          return leftSortOrder - rightSortOrder;
        }

        if (leftRepresentative && !rightRepresentative) {
          return -1;
        }

        if (!leftRepresentative && rightRepresentative) {
          return 1;
        }

        if (leftGroup.firstAppearanceIndex !== rightGroup.firstAppearanceIndex) {
          return leftGroup.firstAppearanceIndex - rightGroup.firstAppearanceIndex;
        }

        return leftProjectName.localeCompare(rightProjectName, 'ja');
      })
      .map(([projectName]) => projectName);

    const normalizedTasks: GuanttScopeTask[] = [];

    orderedProjectNames.forEach((projectName) => {
      const currentGroup = groupedTasks.get(projectName);

      if (!currentGroup) {
        return;
      }

      normalizedTasks.push(...currentGroup.headerTasks);
      normalizedTasks.push(...this.normalizeProjectHierarchyTasks(currentGroup.editableTasks));
      normalizedTasks.push(...currentGroup.placeholderTasks);
    });

    return this.ensureMinimumSectionRows(normalizedTasks);
  }

  /**
   * セクション並び順の基準となる代表タスクを返します。
   *
   * 最上位タスク単位でセクションを並べているため、
   * ルートタスクの sortOrder をセクション順にも反映できるようにします。
   *
   * @param tasks 同一セクションに属する編集対象タスク一覧
   * @returns 並び順判定に使う代表タスク。見つからない場合は null
   */
  private resolveProjectOrderRepresentativeTask(
    tasks: readonly GuanttScopeTask[],
  ): { readonly task: GuanttScopeTask; readonly originalIndex: number } | null {
    if (tasks.length === 0) {
      return null;
    }

    const taskEntries = tasks.map((task, index) => ({ task, originalIndex: index }));
    const taskMap = new Map(taskEntries.map((entry) => [entry.task.id, entry] as const));
    const rootEntries = taskEntries
      .filter((entry) => !this.resolveValidParentTaskId(entry.task, taskMap))
      .sort((left, right) => this.compareTaskSortOrder(left.task, right.task, left.originalIndex, right.originalIndex));

    return rootEntries[0] ?? taskEntries[0] ?? null;
  }

  /**
   * タスク状態を一括更新する共通ヘルパーです。
   *
   * @param nextTasks 更新後タスク一覧
   */
  private setTasksState(nextTasks: readonly GuanttScopeTask[]): void {
    this.tasks.set(this.normalizeTaskCollection(nextTasks));
  }

  /**
   * タスク状態更新関数を適用し、階層情報も含めて再正規化します。
   *
   * @param updater 更新関数
   */
  private updateTasksState(updater: (currentTasks: readonly GuanttScopeTask[]) => readonly GuanttScopeTask[]): void {
    this.tasks.update((currentTasks) => this.normalizeTaskCollection(updater(currentTasks)));
  }

  /**
   * 1 セクション内のタスクを親子関係と表示順に沿って並び替え、親期間を自動計算します。
   *
   * @param tasks 対象タスク一覧
   * @returns 正規化後タスク一覧
   */
  private normalizeProjectHierarchyTasks(tasks: readonly GuanttScopeTask[]): GuanttScopeTask[] {
    const taskEntries = tasks.map((task, index) => ({ task, originalIndex: index }));
    const taskMap = new Map(taskEntries.map((entry) => [entry.task.id, entry]));
    const childTaskMap = new Map<string, typeof taskEntries>();
    const normalizedTaskMap = new Map<string, GuanttScopeTask>();
    const visitingTaskIds = new Set<string>();

    taskEntries.forEach((entry) => {
      const parentTaskId = this.resolveValidParentTaskId(entry.task, taskMap);

      if (!parentTaskId) {
        return;
      }

      const childEntries = childTaskMap.get(parentTaskId) ?? [];
      childEntries.push(entry);
      childTaskMap.set(parentTaskId, childEntries);
    });

    const sortEntries = (entries: readonly { readonly task: GuanttScopeTask; readonly originalIndex: number }[]) => [...entries].sort((left, right) => (
      this.compareTaskSortOrder(left.task, right.task, left.originalIndex, right.originalIndex)
    ));

    const normalizeTask = (taskId: string): GuanttScopeTask => {
      const cachedTask = normalizedTaskMap.get(taskId);

      if (cachedTask) {
        return cachedTask;
      }

      const currentEntry = taskMap.get(taskId);

      if (!currentEntry) {
        throw new Error(`タスクが見つかりません: ${taskId}`);
      }

      if (visitingTaskIds.has(taskId)) {
        return {
          ...currentEntry.task,
          parentId: undefined,
          end: this.isMilestoneTask(currentEntry.task) ? currentEntry.task.start : currentEntry.task.end,
          isExpanded: currentEntry.task.isExpanded !== false,
        };
      }

      visitingTaskIds.add(taskId);
      const childTasks = sortEntries(childTaskMap.get(taskId) ?? []).map((entry) => normalizeTask(entry.task.id));
      const normalizedParentTaskId = this.resolveValidParentTaskId(currentEntry.task, taskMap);
      const nextTask: GuanttScopeTask = {
        ...currentEntry.task,
        parentId: normalizedParentTaskId,
        sortOrder: currentEntry.task.sortOrder ?? ((currentEntry.originalIndex + 1) * 10),
        type: childTasks.length > 0 ? 'task' : this.normalizeTaskType(currentEntry.task.type),
        progress: currentEntry.task.progress,
        isExpanded: currentEntry.task.isExpanded !== false,
      };

      const normalizedTask = childTasks.length > 0
        ? {
            ...nextTask,
            start: childTasks.reduce((minimumValue, childTask) => childTask.start < minimumValue ? childTask.start : minimumValue, childTasks[0].start),
            end: childTasks.reduce((maximumValue, childTask) => childTask.end > maximumValue ? childTask.end : maximumValue, childTasks[0].end),
          }
        : {
            ...nextTask,
            end: this.isMilestoneTask(nextTask) ? nextTask.start : nextTask.end,
          };

      visitingTaskIds.delete(taskId);
      normalizedTaskMap.set(taskId, normalizedTask);
      return normalizedTask;
    };

    const rootEntries = sortEntries(taskEntries.filter((entry) => !this.resolveValidParentTaskId(entry.task, taskMap)));
    const normalizedTasks: GuanttScopeTask[] = [];
    const emittedTaskIds = new Set<string>();

    const appendTaskTree = (task: GuanttScopeTask): void => {
      if (emittedTaskIds.has(task.id)) {
        return;
      }

      normalizedTasks.push(task);
      emittedTaskIds.add(task.id);

      sortEntries(childTaskMap.get(task.id) ?? []).forEach((childEntry) => appendTaskTree(normalizeTask(childEntry.task.id)));
    };

    rootEntries.forEach((entry) => appendTaskTree(normalizeTask(entry.task.id)));

    sortEntries(taskEntries).forEach((entry) => appendTaskTree(normalizeTask(entry.task.id)));

    return normalizedTasks;
  }

  /**
   * 親タスク参照として有効な内部タスク ID を返します。
   *
   * @param task 判定対象タスク
   * @param taskMap 同一セクション内タスクマップ
   * @returns 有効な親タスク ID
   */
  private resolveValidParentTaskId(
    task: GuanttScopeTask,
    taskMap: ReadonlyMap<string, { readonly task: GuanttScopeTask; readonly originalIndex: number }>,
  ): string | undefined {
    const parentTaskId = task.parentId?.trim();

    if (!parentTaskId || parentTaskId === task.id) {
      return undefined;
    }

    const parentTask = taskMap.get(parentTaskId)?.task;

    if (!parentTask || this.isMilestoneTask(parentTask)) {
      return undefined;
    }

    return parentTaskId;
  }

  /**
   * タスク同士を表示順優先で比較します。
   *
   * @param leftTask 左側タスク
   * @param rightTask 右側タスク
   * @param leftFallbackIndex 左側の既定順序
   * @param rightFallbackIndex 右側の既定順序
   * @returns 比較結果
   */
  private compareTaskSortOrder(
    leftTask: GuanttScopeTask | undefined,
    rightTask: GuanttScopeTask | undefined,
    leftFallbackIndex = 0,
    rightFallbackIndex = 0,
  ): number {
    const leftSortOrder = leftTask?.sortOrder ?? ((leftFallbackIndex + 1) * 10);
    const rightSortOrder = rightTask?.sortOrder ?? ((rightFallbackIndex + 1) * 10);

    if (leftSortOrder !== rightSortOrder) {
      return leftSortOrder - rightSortOrder;
    }

    if (leftFallbackIndex !== rightFallbackIndex) {
      return leftFallbackIndex - rightFallbackIndex;
    }

    const leftName = leftTask?.name ?? '';
    const rightName = rightTask?.name ?? '';

    if (leftName !== rightName) {
      return leftName.localeCompare(rightName, 'ja');
    }

    return (leftTask?.id ?? '').localeCompare(rightTask?.id ?? '', 'ja');
  }

  /**
   * 左ペイン上のドラッグ並び替えが可能かどうかを返します。
   *
   * 表示順変更は同一最上位タスクかつ同一親配下の兄弟タスク間に限定します。
   *
   * @param draggedTaskId ドラッグ中タスク ID
   * @param targetTaskId ドロップ先タスク ID
   * @returns 並び替え可能な場合 true
   */
  private canReorderLeftTreeTask(draggedTaskId: string | null | undefined, targetTaskId: string | null | undefined): boolean {
    const normalizedDraggedTaskId = draggedTaskId?.trim() ?? '';
    const normalizedTargetTaskId = targetTaskId?.trim() ?? '';

    if (!normalizedDraggedTaskId || !normalizedTargetTaskId || normalizedDraggedTaskId === normalizedTargetTaskId) {
      return false;
    }

    const draggedTask = this.tasks().find((task) => task.id === normalizedDraggedTaskId);
    const targetTask = this.tasks().find((task) => task.id === normalizedTargetTaskId);

    if (!draggedTask || !targetTask || !this.isEditableTask(draggedTask) || !this.isEditableTask(targetTask)) {
      return false;
    }

    return (draggedTask.project?.trim() || '最上位タスク未設定') === (targetTask.project?.trim() || '最上位タスク未設定')
      && (draggedTask.parentId?.trim() || '') === (targetTask.parentId?.trim() || '');
  }

  /**
   * 左ペイン上のドラッグ結果に応じて、同一親配下の表示順を更新します。
   *
   * @param draggedTaskId ドラッグしたタスク ID
   * @param targetTaskId ドロップ先タスク ID
   */
  private reorderTaskWithinSameParent(draggedTaskId: string, targetTaskId: string): void {
    if (!this.canReorderLeftTreeTask(draggedTaskId, targetTaskId)) {
      return;
    }

    const currentTasks = this.tasks();
    const draggedTask = currentTasks.find((task) => task.id === draggedTaskId);
    const targetTask = currentTasks.find((task) => task.id === targetTaskId);

    if (!draggedTask || !targetTask) {
      return;
    }

    const siblingTasks = currentTasks
      .filter((task) => (
        this.isEditableTask(task)
        && (task.project?.trim() || '最上位タスク未設定') === (draggedTask.project?.trim() || '最上位タスク未設定')
        && (task.parentId?.trim() || '') === (draggedTask.parentId?.trim() || '')
      ))
      .sort((leftTask, rightTask) => this.compareTaskSortOrder(leftTask, rightTask));

    const draggedIndex = siblingTasks.findIndex((task) => task.id === draggedTaskId);
    const targetIndex = siblingTasks.findIndex((task) => task.id === targetTaskId);

    if (draggedIndex < 0 || targetIndex < 0) {
      return;
    }

    const reorderedSiblings = [...siblingTasks];
    const [removedTask] = reorderedSiblings.splice(draggedIndex, 1);

    if (!removedTask) {
      return;
    }

    const nextTargetIndex = reorderedSiblings.findIndex((task) => task.id === targetTaskId);
    reorderedSiblings.splice(nextTargetIndex < 0 ? reorderedSiblings.length : nextTargetIndex, 0, removedTask);

    const nextSortOrderMap = new Map<string, number>(
      reorderedSiblings.map((task, index) => [task.id, (index + 1) * 10] as const),
    );

    this.updateTasksState((existingTasks) => existingTasks.map((task) => {
      const nextSortOrder = nextSortOrderMap.get(task.id);

      if (nextSortOrder === undefined) {
        return task;
      }

      return {
        ...task,
        sortOrder: nextSortOrder,
      };
    }));

    this.renderGantt();
    this.selectTaskRow(draggedTaskId);
  }

  /**
   * 指定タスクが子タスクを持つかどうかを返します。
   *
   * @param taskId 判定対象タスク ID
   * @returns 子タスクがある場合 true
   */
  private hasChildTasks(taskId: string): boolean {
    return this.tasks().some((task) => this.isEditableTask(task) && (task.parentId ?? '') === taskId);
  }


  /**
   * 指定タスクの階層深さを返します。
   *
   * @param task 判定対象タスク
   * @param taskMap 編集対象タスク一覧の参照マップ
   * @returns ルートを 0 とした階層深さ
   */
  private resolveTaskHierarchyDepth(
    task: GuanttScopeTask,
    taskMap: ReadonlyMap<string, GuanttScopeTask> = new Map(
      this.tasks()
        .filter((currentTask) => this.isEditableTask(currentTask))
        .map((currentTask) => [currentTask.id, currentTask] as const),
    ),
  ): number {
    let depth = 0;
    let parentTaskId = task.parentId?.trim() ?? '';
    const visitedTaskIds = new Set<string>();

    while (parentTaskId) {
      if (visitedTaskIds.has(parentTaskId)) {
        break;
      }

      visitedTaskIds.add(parentTaskId);
      const parentTask = taskMap.get(parentTaskId);

      if (!parentTask) {
        break;
      }

      depth += 1;
      parentTaskId = parentTask.parentId?.trim() ?? '';
    }

    return depth;
  }

  /**
   * 祖先タスクの展開状態を考慮して、そのタスクを表示対象へ含めるか判定します。
   *
   * @param task 判定対象タスク
   * @param taskMap 編集対象タスク一覧の参照マップ
   * @returns 表示対象の場合は true
   */
  private isTaskVisibleInExpandedState(
    task: GuanttScopeTask,
    taskMap: ReadonlyMap<string, GuanttScopeTask> = new Map(
      this.tasks()
        .filter((currentTask) => this.isEditableTask(currentTask))
        .map((currentTask) => [currentTask.id, currentTask] as const),
    ),
  ): boolean {
    let parentTaskId = task.parentId?.trim() ?? '';
    const visitedTaskIds = new Set<string>();

    while (parentTaskId) {
      if (visitedTaskIds.has(parentTaskId)) {
        break;
      }

      visitedTaskIds.add(parentTaskId);
      const parentTask = taskMap.get(parentTaskId);

      if (!parentTask) {
        break;
      }

      if (parentTask.isExpanded === false) {
        return false;
      }

      parentTaskId = parentTask.parentId?.trim() ?? '';
    }

    return true;
  }

  /**
   * 非表示になったタスクに対して、現在表示中のもっとも近い祖先タスクを返します。
   *
   * @param task 起点タスク
   * @param visibleTaskIds 現在表示中タスク ID 集合
   * @returns 表示中の祖先タスク
   */
  private findNearestVisibleAncestorTask(task: GuanttScopeTask, visibleTaskIds: ReadonlySet<string>): GuanttScopeTask | null {
    const editableTaskMap = new Map<string, GuanttScopeTask>(
      this.tasks()
        .filter((currentTask) => this.isEditableTask(currentTask))
        .map((currentTask) => [currentTask.id, currentTask] as const),
    );
    let parentTaskId = task.parentId?.trim() ?? '';
    const visitedTaskIds = new Set<string>();

    while (parentTaskId) {
      if (visitedTaskIds.has(parentTaskId)) {
        break;
      }

      visitedTaskIds.add(parentTaskId);
      const parentTask = editableTaskMap.get(parentTaskId) ?? null;

      if (!parentTask) {
        break;
      }

      if (visibleTaskIds.has(parentTask.id)) {
        return parentTask;
      }

      parentTaskId = parentTask.parentId?.trim() ?? '';
    }

    return null;
  }

  /**
   * 指定タスク配下の子孫タスク ID 一覧を返します。
   *
   * @param taskId 起点タスク ID
   * @returns 子孫タスク ID 集合
   */
  private collectDescendantTaskIds(taskId: string): ReadonlySet<string> {
    const descendantTaskIds = new Set<string>();
    const pendingTaskIds = [taskId];

    while (pendingTaskIds.length > 0) {
      const currentTaskId = pendingTaskIds.pop();

      if (!currentTaskId) {
        continue;
      }

      this.tasks().forEach((task) => {
        if (!this.isEditableTask(task) || (task.parentId ?? '') !== currentTaskId || descendantTaskIds.has(task.id)) {
          return;
        }

        descendantTaskIds.add(task.id);
        pendingTaskIds.push(task.id);
      });
    }

    return descendantTaskIds;
  }

  /**
   * 現在の表示モードで、そのタスクを表示対象に含めるか判定します。
   *
   * @param task 判定対象タスク
   * @returns 表示対象の場合は true
   */
  private isTaskVisibleInCurrentMode(task: GuanttScopeTask, taskMap: ReadonlyMap<string, GuanttScopeTask>): boolean {
    if (this.taskPresentationMode() === 'management') {
      return true;
    }

    if (this.isMilestoneTask(task)) {
      return true;
    }

    return this.resolveTaskHierarchyDepth(task, taskMap) <= this.customerVisibleTaskLevel();
  }

  /**
   * 現在の表示条件で非表示となるタスクが選択されていた場合、見えている祖先へ選択を寄せます。
   */
  private syncSelectionWithCurrentTaskPresentationMode(): void {
    const selectedTask = this.selectedTask();

    if (!selectedTask) {
      return;
    }

    const visibleTaskIds = new Set(
      this.visibleChartTasks()
        .filter((task) => this.isEditableTask(task))
        .map((task) => task.id),
    );

    if (visibleTaskIds.has(selectedTask.id)) {
      return;
    }

    const fallbackTask = this.findNearestVisibleAncestorTask(selectedTask, visibleTaskIds);

    if (fallbackTask) {
      this.cancelInlineTaskNameEdit();
      this.taskEditDrawerOpen.set(false);
      this.taskEditErrorMessages.set([]);
      this.selectedSectionName.set(null);
      this.selectedTaskId.set(fallbackTask.id);
      this.hideBuiltInGanttPopup();
      this.applySelectedTaskVisualState();
      return;
    }

    this.taskEditDrawerOpen.set(false);
    this.taskEditErrorMessages.set([]);
    this.clearTaskSelection();
  }

  /**
   * 読み込み元ファイル名から既定の最上位タスク名を生成します。
   *
   * @param sourceName ファイル名
   * @returns 最上位タスク名
   */
  private toProjectNameFromSource(sourceName: string): string {
    const trimmed = sourceName.trim().replace(/\.[^.]+$/, '');
    return trimmed || '最上位タスク未設定';
  }

  /**
   * 最上位タスクスコープを一意に識別する内部キーを生成します。
   *
   * @param sourceName ファイル名
   * @param projectName 最上位タスク名
   * @returns 内部キー
   */
  private buildProjectScopeKey(sourceName: string, projectName: string): string {
    const normalizedSourceName = sourceName.trim().replace(/\.[^.]+$/, '');

    return `${normalizedSourceName}__${projectName}`;
  }

  /**
   * 最上位タスク単位で一意となる内部タスク ID を生成します。
   *
   * @param scopeKey 最上位タスクスコープキー
   * @param originalId 元のタスク ID
   * @returns 内部タスク ID
   */
  private buildScopedTaskId(scopeKey: string, originalId: string): string {
    return `${this.toSafeIdentifier(scopeKey)}__${originalId}`;
  }

  /**
   * 依存関係を最上位タスク内の一意 ID へ変換します。
   *
   * @param dependencies 元の依存関係文字列
   * @param idMap 最上位タスク内 ID マップ
   * @returns 正規化済み依存関係文字列
   */
  private normalizeScopedDependencies(
    dependencies: string | undefined,
    idMap: ReadonlyMap<string, string>,
    projectTasks: readonly GuanttScopeTask[] = [],
  ): string | undefined {
    const dependencyAliasMap = this.buildProjectDependencyAliasMap(projectTasks, idMap);
    const normalized = this.parseDependencyValue(dependencies)
      .map((dependencyId) => idMap.get(dependencyId) ?? dependencyAliasMap.get(dependencyId) ?? dependencyId)
      .filter((dependencyId, index, dependencyIds) => dependencyIds.indexOf(dependencyId) === index)
      .join(',');

    return normalized || undefined;
  }

  /**
   * 最上位タスク配下で利用できる依存関係エイリアス一覧を構築します。
   *
   * Lv 形式では依存タスク列へ「タスク名」や「階層パス」が入るため、
   * それらを内部の一意 ID へ解決できるようにします。
   * 同名タスクが複数ある場合は曖昧になるため、単独名の別名は登録しません。
   *
   * @param projectTasks 同一最上位タスク配下のタスク一覧
   * @param idMap 元 ID と内部 ID の対応表
   * @returns 依存関係解決用の別名マップ
   */
  private buildProjectDependencyAliasMap(
    projectTasks: readonly GuanttScopeTask[],
    idMap: ReadonlyMap<string, string>,
  ): ReadonlyMap<string, string> {
    const aliasMap = new Map<string, string>();
    const duplicateTaskNames = new Set<string>();

    projectTasks.forEach((task) => {
      const scopedTaskId = idMap.get(task.id) ?? task.id;
      const hierarchyPath = this.toOriginalTaskId(task.id);
      const normalizedTaskName = task.name.trim();

      aliasMap.set(task.id, scopedTaskId);
      aliasMap.set(hierarchyPath, scopedTaskId);

      if (!normalizedTaskName) {
        return;
      }

      if (aliasMap.has(normalizedTaskName) && aliasMap.get(normalizedTaskName) !== scopedTaskId) {
        duplicateTaskNames.add(normalizedTaskName);
        aliasMap.delete(normalizedTaskName);
        return;
      }

      if (!duplicateTaskNames.has(normalizedTaskName)) {
        aliasMap.set(normalizedTaskName, scopedTaskId);
      }
    });

    return aliasMap;
  }

  /**
   * 現在表示中のタスクだけを参照する依存関係へ整形します。
   *
   * Frappe Gantt は非表示タスクや未解決依存先を含むと、ドラッグ時に
   * 内部バー参照が取れず例外になることがあるため、描画直前に絞り込みます。
   *
   * @param tasks 現在表示する編集対象タスク一覧
   * @returns 描画用に依存関係を正規化したタスク一覧
   */
  private normalizeVisibleTaskDependencies(tasks: readonly GuanttScopeTask[]): GuanttScopeTask[] {
    const visibleTaskIds = new Set(tasks.map((task) => task.id));

    return tasks.map((task) => {
      const normalizedDependencies = this.parseDependencyValue(task.dependencies)
        .filter((dependencyId) => visibleTaskIds.has(dependencyId))
        .join(',');

      return normalizedDependencies === (task.dependencies ?? '')
        ? task
        : {
            ...task,
            dependencies: normalizedDependencies || undefined,
          };
    });
  }

  /**
   * 任意文字列を内部 ID に利用しやすい形式へ正規化します。
   *
   * @param value 元文字列
   * @returns 正規化済み文字列
   */
  private toSafeIdentifier(value: string): string {
    const normalized = value
      .normalize('NFKC')
      .replace(/[^a-zA-Z0-9一-龠ぁ-んァ-ヶ._-]+/g, '-');

    return normalized.replace(/-+/g, '-').replace(/^-|-$/g, '') || 'project';
  }

  /**
   * CSV から読み込んだタスク一覧を、最上位タスク見出し行付きの表示用タスク一覧へ変換します。
   * 同じ最上位タスク名のタスクは 1 か所へまとめて表示します。
   *
   * @param tasks CSV から読み込んだ元タスク一覧
   * @returns 画面表示用タスク一覧
   */
  private buildTasksForDisplay(tasks: GuanttScopeTask[]): GuanttScopeTask[] {
    const orderedProjects = new Map<string, GuanttScopeTask[]>();

    // 最上位タスクごとにタスクを束ね、最初に登場した順序を保持します。
    tasks.forEach((task) => {
      const projectName = task.project?.trim() || '最上位タスク未設定';
      const projectTasks = orderedProjects.get(projectName) ?? [];

      projectTasks.push(task);
      orderedProjects.set(projectName, projectTasks);
    });

    const displayTasks: GuanttScopeTask[] = [];
    let projectIndex = 0;

    orderedProjects.forEach((projectTasks, projectName) => {
      displayTasks.push(this.createProjectHeaderTask(projectName, projectTasks, projectIndex));
      displayTasks.push(...projectTasks);
      projectIndex += 1;
    });

    return displayTasks;
  }

  /**
   * 最上位タスク見出しとして表示する疑似タスクを生成します。
   *
   * @param projectName 最上位タスク名
   * @param projectTasks 最上位タスク配下のタスク一覧
   * @param projectIndex 最上位タスクの通番
   * @returns 最上位タスク見出し用タスク
   */
  private createProjectHeaderTask(projectName: string, projectTasks: GuanttScopeTask[], projectIndex: number): GuanttScopeTask {
    const range = this.getDefaultTaskRange(projectTasks);

    return {
      id: `__project__${projectIndex}`,
      name: projectName,
      start: range.start,
      end: range.end,
      progress: 100,
      custom_class: 'project-header',
      project: projectName,
    };
  }

  /**
   * 現在のタスク一覧からガントチャートを再描画します。
   */
  private renderGantt(): void {
    const hostElement = this.ganttHost?.nativeElement;

    // 描画先が存在しない場合は何もしません。
    if (!hostElement) {
      return;
    }

    // 既存描画を破棄する前に、マイルストーン用の属性監視を解除します。
    this.disconnectMilestoneMutationObservers();

    // 既存描画をクリアしてから新しいインスタンスを生成します。
    const chartTasks = this.visibleChartTasks();

    this.clearElementChildren(hostElement);

    if (chartTasks.length === 0) {
      this.ganttInstance = null;
      this.renderedSectionMetrics.set({});
      this.renderedSectionBodyHeight.set(0);
      return;
    }

    // 折り畳み直後は前回描画時のセクション高さが残っていることがあるため、
    // 新しい表示件数に基づくフォールバック値へ先に戻してから再描画します。
    this.renderedSectionMetrics.set({});
    this.renderedSectionBodyHeight.set(this.projectSections().reduce((sum, section) => sum + section.heightPx, 0));

    this.ganttInstance = new Gantt(hostElement, chartTasks, this.buildGanttOptions());

    // 初回描画時はライブラリ既定の日表示になる場合があるため、選択中の表示粒度を明示的に再適用します。
    (this.ganttInstance as ExtendedGanttInstance | null)?.change_view_mode?.(this.currentViewMode() as ViewMode, true);

    // 入力された表示期間と基準日マーカーを適用します。
    this.applyViewportAndMarker();

    // 描画完了後に左側セクション列の高さを同期します。
    this.scheduleSectionPanelLayoutSync();
  }

  /**
   * ガントチャート上でタスク日付が変更された際に、画面保持中のタスク一覧へ反映します。
   *
   * @param taskId 内部タスク ID
   * @param startDate 変更後の開始日
   * @param endDate 変更後の終了日
   */
  private handleTaskDateChange(taskId: string, startDate: Date, endDate: Date): void {
    const normalizedStartDate = this.toDateText(this.atStartOfDay(startDate));
    const normalizedEndDate = this.toDateText(this.atStartOfDay(endDate));

    this.updateTasksState((currentTasks) => currentTasks.map((task) => (
      task.id === taskId
        ? {
            ...task,
            start: normalizedStartDate,
            end: this.isMilestoneTask(task) ? normalizedStartDate : normalizedEndDate,
          }
        : task
    )));

    // ドラッグ後の見た目を最新位置へ合わせたうえで、関連表示を更新します。
    requestAnimationFrame(() => {
      this.applyTaskCustomClassVisualState();
      this.applySelectedTaskVisualState();
      this.updateReferenceDateMarker();
    });
  }

  /**
   * ガントチャート上で進捗率が変更された際に、画面保持中のタスク一覧へ反映します。
   *
   * @param taskId 内部タスク ID
   * @param progress 変更後の進捗率
   */
  private handleTaskProgressChange(taskId: string, progress: number): void {
    const normalizedProgress = Math.max(0, Math.min(100, Math.round(progress)));
    const targetTask = this.tasks().find((task) => task.id === taskId) ?? null;

    if (!targetTask || this.isRootTask(targetTask)) {
      return;
    }

    this.updateTasksState((currentTasks) => currentTasks.map((task) => (
      task.id === taskId
        ? {
            ...task,
            progress: normalizedProgress,
          }
        : task
    )));

    // 進捗ひし形の大きさも含めて見た目を更新します。
    requestAnimationFrame(() => {
      this.applyTaskCustomClassVisualState();
      this.applySelectedTaskVisualState();
      this.updateReferenceDateMarker();
    });
  }

  /**
   * Frappe Gantt に渡すオプションを構築します。
   *
   * @returns ガントチャートオプション
   */
  private buildGanttOptions(): AppGanttOptions {
    // 画面状態から現在のオプションを組み立てます。
    return {
      view_mode: this.currentViewMode() as ViewMode,
      view_modes: this.buildViewModes(),
      language: 'ja',
      readonly: this.readonlyMode(),
      readonly_dates: this.readonlyMode(),
      readonly_progress: this.readonlyMode(),
      view_mode_select: false,
      today_button: false,
      scroll_to: 'start',
      date_format: 'YYYY-MM-DD',
      column_width: this.dayColumnWidth,
      bar_height: this.taskBarHeight,
      padding: this.taskRowPadding,
      upper_header_height: this.upperHeaderHeight,
      lower_header_height: this.lowerHeaderHeight,
      lines: 'both',
      container_height: 'auto',
      infinite_padding: false,
      on_date_change: (task: { id?: string } | undefined, startDate: Date, endDate: Date) => {
        const taskId = task?.id?.trim();

        if (!taskId) {
          return;
        }

        this.handleTaskDateChange(taskId, startDate, endDate);
      },
      on_progress_change: (task: { id?: string } | undefined, progress: number) => {
        const taskId = task?.id?.trim();

        if (!taskId) {
          return;
        }

        this.handleTaskProgressChange(taskId, progress);
      },
    };
  }

  /**
   * Frappe Gantt の表示粒度定義を構築します。
   *
   * @returns 表示粒度定義一覧
   */
  private buildViewModes(): GanttViewModeOption[] {
    return [
      {
        name: 'Day',
        padding: '7d',
        step: '1d',
        date_format: 'YYYY-MM-DD',
        column_width: this.dayColumnWidth,
        lower_text: (currentDate, previousDate) => {
          if (!previousDate || currentDate.getDate() !== previousDate.getDate()) {
            return this.formatHeaderDate(currentDate, { day: 'numeric' });
          }

          return '';
        },
        upper_text: (currentDate, previousDate) => {
          if (!previousDate || currentDate.getMonth() !== previousDate.getMonth()) {
            return this.formatHeaderDate(currentDate, { month: 'long' });
          }

          return '';
        },
        thick_line: (currentDate) => currentDate.getDay() === this.weekStartsOn,
      },
      {
        name: 'Week',
        padding: '0d',
        step: '7d',
        date_format: 'YYYY-MM-DD',
        column_width: this.weekColumnWidth,
        lower_text: (currentDate) => this.formatHeaderDate(this.startOfWeek(currentDate), { month: 'numeric', day: 'numeric' }),
        upper_text: (currentDate, previousDate) => {
          if (!previousDate || currentDate.getMonth() !== previousDate.getMonth()) {
            return this.formatHeaderDate(currentDate, { month: 'long' });
          }

          return '';
        },
        upper_text_frequency: 4,
        thick_line: () => true,
      },
      {
        name: 'TwoWeek',
        padding: '0d',
        step: '14d',
        date_format: 'YYYY-MM-DD',
        column_width: this.twoWeekColumnWidth,
        lower_text: (currentDate) => {
          const rangeStart = this.startOfWeek(currentDate);

          // 2 週間表示の下段ヘッダーは期間の終了日を並べず、開始日のみを表示します。
          return this.formatHeaderDate(rangeStart, { month: 'numeric', day: 'numeric' });
        },
        upper_text: (currentDate, previousDate) => {
          const currentRangeStart = this.startOfWeek(currentDate);
          const previousRangeStart = previousDate ? this.startOfWeek(previousDate) : undefined;

          if (!previousRangeStart || currentRangeStart.getMonth() !== previousRangeStart.getMonth()) {
            return this.formatHeaderDate(currentRangeStart, { month: 'long' });
          }

          return '';
        },
        upper_text_frequency: 2,
        thick_line: () => true,
      },
      {
        name: 'Month',
        padding: '0d',
        step: '1m',
        column_width: this.monthColumnWidth,
        date_format: 'YYYY-MM',
        lower_text: (currentDate) => this.formatHeaderDate(currentDate, { month: 'long' }),
        upper_text: (currentDate, previousDate) => {
          if (!previousDate || currentDate.getFullYear() !== previousDate.getFullYear()) {
            return this.formatHeaderDate(currentDate, { year: 'numeric' });
          }

          return '';
        },
        thick_line: (currentDate) => currentDate.getMonth() % 3 === 0,
        snap_at: '7d',
      },
      {
        name: 'Quarter',
        padding: '0d',
        step: '3m',
        column_width: this.quarterColumnWidth,
        date_format: 'YYYY-MM',
        lower_text: (currentDate) => this.formatQuarterLabel(currentDate),
        upper_text: (currentDate, previousDate) => {
          const currentFiscalYear = this.getQuarterFiscalYear(currentDate);
          const previousFiscalYear = previousDate ? this.getQuarterFiscalYear(previousDate) : Number.NaN;

          if (!previousDate || currentFiscalYear !== previousFiscalYear) {
            return this.formatQuarterFiscalYearLabel(currentDate);
          }

          return '';
        },
        upper_text_frequency: 4,
        thick_line: (currentDate) => this.getQuarterNumber(currentDate) === 1,
        snap_at: '30d',
      },
      {
        name: 'Year',
        padding: '0d',
        step: '1y',
        column_width: this.yearColumnWidth,
        date_format: 'YYYY',
        upper_text: (currentDate, previousDate) => {
          const currentDecade = currentDate.getFullYear() - (currentDate.getFullYear() % 10);
          const previousDecade = previousDate
            ? previousDate.getFullYear() - (previousDate.getFullYear() % 10)
            : Number.NaN;

          if (!previousDate || currentDecade !== previousDecade) {
            return `${currentDecade}`;
          }

          return '';
        },
        lower_text: (currentDate) => this.formatHeaderDate(currentDate, { year: 'numeric' }),
        snap_at: '30d',
      },
    ];
  }

  /**
   * 入力された表示期間と基準日マーカーをまとめて適用します。
   */
  private applyViewportAndMarker(): void {
    // 日付入力が不正な場合は適用しません。
    if (this.validateDateControls()) {
      return;
    }

    this.applyVisibleDateRange();
    this.scheduleSectionPanelLayoutSync();
  }


  /**
   * ガントチャート描画後に、左側セクション列のヘッダー高さと行高さを同期します。
   */
  private scheduleSectionPanelLayoutSync(): void {
    requestAnimationFrame(() => {
      // 高さ補正は最新の描画結果を読んだあとに行わないと、
      // 折り畳み前の行数をもとにした古い高さが一瞬残ってしまいます。
      this.syncSectionPanelLayout();
      this.adjustGanttContainerHeightForHorizontalScrollbar();
      this.enhanceResizeHandles();
      this.clearBuiltInCurrentDateHighlight();
      this.updateReferenceDateMarker();

      // 初回読込直後はレイアウト計算が 1 フレーム遅れることがあるため、
      // 次フレームでもう一度だけ基準日マーカーを描き直して位置と高さを安定させます。
      requestAnimationFrame(() => {
        this.syncSectionPanelLayout();
        this.adjustGanttContainerHeightForHorizontalScrollbar();
        this.enhanceResizeHandles();
        this.clearBuiltInCurrentDateHighlight();
        this.updateReferenceDateMarker();
        this.bindTaskSelectionInteractions();
        this.bindChartBackgroundInteraction();
        this.applyTaskCustomClassVisualState();
        this.applySelectedTaskVisualState();
        this.hideBuiltInGanttPopup();
      });
    });
  }

  /**
   * ガント内部の水平スクロールバーぶんだけ、描画コンテナーの高さを補正します。
   *
   * Frappe Gantt は .gantt-container に高さを直接設定しますが、表示粒度が「日」などで
   * 水平スクロールバーが出る場合、その高さぶんが考慮されず縦スクロールバーが現れることがあります。
   * そのため、実描画された SVG 高さへ水平スクロールバー分を加算して補正します。
   */
  /**
   * 開始日・終了日調整用ハンドルの当たり判定を広げます。
   *
   * Frappe Gantt 標準の左右ハンドルは幅 3px とかなり細く、行高を詰めた状態では
   * つかみにくくなります。そのため、描画後に左右ハンドルの幅と高さを広げて、
   * バーの端を確実にドラッグしやすくします。
   */
  private enhanceResizeHandles(): void {
    const hostElement = this.ganttHost?.nativeElement;

    // 描画先がない場合、または読み取り専用時は処理不要です。
    if (!hostElement || this.readonlyMode()) {
      return;
    }

    const handleSelector = [
      '.bar-wrapper:not(.project-header):not(.section-header):not(.section-placeholder) .handle.left',
      '.bar-wrapper:not(.project-header):not(.section-header):not(.section-placeholder) .handle.right',
    ].join(', ');

    hostElement.querySelectorAll<SVGRectElement>(handleSelector).forEach((handleElement) => {
      const currentWidth = Number(handleElement.getAttribute('width') ?? '0');
      const currentHeight = Number(handleElement.getAttribute('height') ?? '0');
      const currentX = Number(handleElement.getAttribute('x') ?? '0');
      const currentY = Number(handleElement.getAttribute('y') ?? '0');

      // 数値として取得できない場合は補正できないため、そのままにします。
      if ([currentWidth, currentHeight, currentX, currentY].some((value) => !Number.isFinite(value))) {
        return;
      }

      const nextWidth = Math.max(currentWidth, this.resizeHandleWidth);
      const nextHeight = Math.max(currentHeight, this.resizeHandleMinHeight);
      const nextX = currentX - ((nextWidth - currentWidth) / 2);
      const nextY = currentY - ((nextHeight - currentHeight) / 2);

      handleElement.setAttribute('x', `${nextX}`);
      handleElement.setAttribute('y', `${nextY}`);
      handleElement.setAttribute('width', `${nextWidth}`);
      handleElement.setAttribute('height', `${nextHeight}`);
      handleElement.setAttribute('rx', '3');
      handleElement.setAttribute('ry', '3');
      handleElement.style.pointerEvents = 'all';
    });

    // 進捗ハンドルも少しだけ大きくし、誤って左右ハンドルへ吸われにくくします。
    hostElement.querySelectorAll<SVGCircleElement>('.bar-wrapper:not(.project-header):not(.section-header):not(.section-placeholder) .handle.progress').forEach((handleElement) => {
      handleElement.setAttribute('r', '6');
      handleElement.style.pointerEvents = 'all';
    });
  }

  /**
   * ガント上の各タスク要素へ選択・編集用のイベントを関連付けます。
   */
  private bindTaskSelectionInteractions(): void {
    const hostElement = this.ganttHost?.nativeElement;
    const currentTasks = this.visibleChartTasks();

    // 描画先がない場合は関連付けできません。
    if (!hostElement || currentTasks.length === 0) {
      return;
    }

    const barWrapperElements = Array.from(hostElement.querySelectorAll('.bar-wrapper')) as SVGGElement[];
    const gridRowElements = Array.from(hostElement.querySelectorAll('.grid-row')) as SVGGraphicsElement[];

    // タスクバー側へ選択イベントを設定します。
    barWrapperElements.forEach((barWrapperElement, index) => {
      const task = this.resolveTaskFromBarWrapper(barWrapperElement, index, currentTasks);

      if (!task || barWrapperElement.dataset['selectionBound'] === 'true') {
        return;
      }

      if (!this.isEditableTask(task)) {
        barWrapperElement.style.cursor = 'default';
        return;
      }

      barWrapperElement.dataset['selectionBound'] = 'true';
      barWrapperElement.style.cursor = 'pointer';
      barWrapperElement.addEventListener('click', (event: MouseEvent) => {
        event.stopPropagation();
        this.selectTaskRow(task.id);
      });
      barWrapperElement.addEventListener('dblclick', (event: MouseEvent) => {
        event.stopPropagation();
        this.selectTaskRow(task.id);
        this.openTaskEditDrawer();
      });
    });

    // 背景行側でも同様に選択できるようにします。
    gridRowElements.forEach((gridRowElement, index) => {
      const task = currentTasks[index];

      if (!task || gridRowElement.dataset['selectionBound'] === 'true') {
        return;
      }

      if (!this.isEditableTask(task)) {
        gridRowElement.style.cursor = 'default';
        return;
      }

      gridRowElement.dataset['selectionBound'] = 'true';
      gridRowElement.style.cursor = 'pointer';
      gridRowElement.addEventListener('click', (event: MouseEvent) => {
        event.stopPropagation();
        this.selectTaskRow(task.id);
      });
      gridRowElement.addEventListener('dblclick', (event: MouseEvent) => {
        event.stopPropagation();
        this.selectTaskRow(task.id);
        this.openTaskEditDrawer();
      });
    });
  }

  /**
   * ガントチャート背景クリック時に選択解除するイベントを関連付けます。
   */
  private bindChartBackgroundInteraction(): void {
    const hostElement = this.ganttHost?.nativeElement;

    // 描画先がない場合は関連付けできません。
    if (!hostElement) {
      return;
    }

    if (hostElement.dataset['selectionClearBound'] !== 'true') {
      hostElement.dataset['selectionClearBound'] = 'true';
      hostElement.addEventListener('pointerdown', () => {
        this.hideBuiltInGanttPopup();
      });
      hostElement.addEventListener('click', (event: MouseEvent) => {
        const targetElement = event.target as Element | null;

        if (!targetElement) {
          return;
        }

        if (targetElement.closest('.bar-wrapper') || targetElement.closest('.grid-row')) {
          return;
        }

        this.clearTaskSelection();
      });
    }
  }

  /**
   * Frappe Gantt 標準のポップアップを非表示にします。
   *
   * クリック後も残留してハンドル操作の邪魔になるため、画面側では固定の詳細バーへ置き換えます。
   */
  private hideBuiltInGanttPopup(): void {
    document.querySelectorAll<HTMLElement>('.popup-wrapper, .gantt-popup').forEach((popupElement) => {
      popupElement.style.display = 'none';
      popupElement.style.visibility = 'hidden';
      popupElement.style.pointerEvents = 'none';
      popupElement.style.opacity = '0';
    });
  }

  /**
   * ガント上のバー要素から対応するタスクを解決します。
   *
   * Frappe Gantt の内部描画順がタスク配列と完全一致しない場合があるため、
   * 可能な限り data-id を優先して対応付けます。
   * data-id を取得できない場合のみ、従来どおり描画順で補完します。
   *
   * @param barWrapperElement バーラッパー要素
   * @param fallbackIndex data-id を取得できない場合の代替インデックス
   * @param currentTasks 現在の表示用タスク一覧
   * @returns 対応するタスク。見つからない場合は undefined
   */
  private resolveTaskFromBarWrapper(
    barWrapperElement: SVGGElement,
    fallbackIndex: number,
    currentTasks: GuanttScopeTask[],
  ): GuanttScopeTask | undefined {
    const taskId =
      barWrapperElement.dataset['id']
      || barWrapperElement.dataset['taskId']
      || barWrapperElement.getAttribute('data-id')
      || barWrapperElement.getAttribute('data-task-id')
      || undefined;

    if (taskId) {
      const matchedTask = currentTasks.find((task) => task.id === taskId);

      if (matchedTask) {
        return matchedTask;
      }
    }

    return currentTasks[fallbackIndex];
  }

  /**
   * 各タスクの表示クラスに応じた色分けをガントへ反映します。
   *
   * CSS が未定義の任意クラスでも視覚的な差が出るよう、クラス名から色を決定します。
   */
  private applyTaskCustomClassVisualState(): void {
    const hostElement = this.ganttHost?.nativeElement;
    const currentTasks = this.visibleChartTasks();

    // 描画先がない場合は反映できません。
    if (!hostElement) {
      return;
    }

    const barWrapperElements = Array.from(hostElement.querySelectorAll('.bar-wrapper')) as SVGGElement[];

    barWrapperElements.forEach((barWrapperElement, index) => {
      const task = this.resolveTaskFromBarWrapper(barWrapperElement, index, currentTasks);
      this.applyTaskClassAppearanceToBar(barWrapperElement, task);
    });

    this.decorateMilestoneBars();
  }

  /**
   * 1 本のタスクバーへ表示クラス由来の見た目を適用します。
   *
   * @param barWrapperElement 対象のタスクバー要素
   * @param task 対応するタスク
   */
  private applyTaskClassAppearanceToBar(barWrapperElement: SVGGElement, task: GuanttScopeTask | undefined): void {
    const barElement = barWrapperElement.querySelector<SVGGraphicsElement>('.bar');
    const progressElement = barWrapperElement.querySelector<SVGGraphicsElement>('.bar-progress');
    const labelElement = barWrapperElement.querySelector<SVGTextElement>('.bar-label');
    const progressHandleElement = barWrapperElement.querySelector<SVGCircleElement>('.handle.progress');
    const appearance = this.resolveTaskClassAppearance(task?.custom_class);

    if (task && this.isSectionPlaceholderTask(task)) {
      // セクション高さ合わせ用のプレースホルダーは行だけ残し、バー本体は完全に非表示にします。
      // grid-row は別要素として描画されるため、wrapper を隠しても行高さは維持されます。
      barWrapperElement.style.pointerEvents = 'none';
      barWrapperElement.style.display = 'none';
      barElement?.style.setProperty('fill', 'transparent');
      progressElement?.style.setProperty('fill', 'transparent');
      labelElement?.style.setProperty('fill', 'transparent');
      labelElement?.style.setProperty('opacity', '0');
      return;
    }

    barWrapperElement.style.removeProperty('pointer-events');
    barWrapperElement.style.removeProperty('display');
    labelElement?.style.removeProperty('opacity');

    if (progressHandleElement) {
      if (this.readonlyMode() || this.isRootTask(task)) {
        progressHandleElement.style.setProperty('display', 'none');
        progressHandleElement.style.setProperty('pointer-events', 'none');
      } else {
        progressHandleElement.style.removeProperty('display');
        progressHandleElement.style.setProperty('pointer-events', 'all');
      }
    }

    if (!appearance) {
      const normalizedCustomClass = this.normalizeDisplayClassSelectionValue(task?.custom_class);
      const defaultLabelFill = normalizedCustomClass === 'project-header' || normalizedCustomClass === 'section-header'
        ? '#ffffff'
        : '#0f172a';

      barElement?.style.removeProperty('fill');
      barElement?.style.removeProperty('stroke');
      barElement?.style.removeProperty('stroke-width');
      progressElement?.style.removeProperty('fill');
      progressElement?.style.removeProperty('stroke');
      progressElement?.style.removeProperty('stroke-width');

      if (labelElement) {
        labelElement.style.fill = defaultLabelFill;
        labelElement.style.stroke = 'none';
        labelElement.style.strokeWidth = '0';
        labelElement.style.removeProperty('paint-order');
        labelElement.setAttribute('fill', defaultLabelFill);
        labelElement.setAttribute('stroke', 'none');
      }

      return;
    }

    if (barElement) {
      barElement.style.fill = appearance.barFill;
      barElement.style.stroke = 'none';
      barElement.style.strokeWidth = '0';
    }

    if (progressElement) {
      progressElement.style.fill = appearance.progressFill;
      progressElement.style.stroke = appearance.progressStroke;
      progressElement.style.strokeWidth = '1';
    }

    if (labelElement) {
      labelElement.style.fill = appearance.labelFill;
      labelElement.style.stroke = 'none';
      labelElement.style.strokeWidth = '0';
      labelElement.style.removeProperty('paint-order');
      labelElement.setAttribute('fill', appearance.labelFill);
      labelElement.setAttribute('stroke', 'none');
    }
  }

  /**
   * マイルストーンの見た目をガント上へ反映します。
   *
   * 通常タスクと同じバー要素をドラッグ判定として残しつつ、
   * 表示だけをひし形へ置き換えることで、移動時の座標ずれを防ぎます。
   */
  private decorateMilestoneBars(): void {
    const hostElement = this.ganttHost?.nativeElement;
    const currentTasks = this.visibleChartTasks();

    if (!hostElement) {
      return;
    }

    const barWrapperElements = Array.from(hostElement.querySelectorAll('.bar-wrapper')) as SVGGElement[];

    barWrapperElements.forEach((barWrapperElement, index) => {
      const task = this.resolveTaskFromBarWrapper(barWrapperElement, index, currentTasks);
      this.applyMilestoneAppearanceToBar(barWrapperElement, task);
    });
  }

  /**
   * 個々のバーに対してマイルストーン表現を適用します。
   *
   * @param barWrapperElement 対象バー要素
   * @param task 対応するタスク
   */
  private applyMilestoneAppearanceToBar(barWrapperElement: SVGGElement, task: GuanttScopeTask | undefined): void {
    const barElement = barWrapperElement.querySelector<SVGGraphicsElement>('.bar');
    const progressElement = barWrapperElement.querySelector<SVGGraphicsElement>('.bar-progress');
    const labelElement = barWrapperElement.querySelector<SVGTextElement>('.bar-label');

    if (!task || !this.isMilestoneTask(task) || !barElement) {
      barWrapperElement.querySelectorAll<SVGPolygonElement>('.milestone-diamond, .milestone-progress').forEach((element) => element.remove());
      this.disconnectMilestoneMutationObserver(barWrapperElement);
      this.restoreMilestoneElementState(barElement, progressElement, labelElement, barWrapperElement);

      // 通常タスクへ戻る場合は、表示色と文字色を必ず再適用します。
      // マイルストーン解除処理の影響を受けず、通常バーが確実に着色されるようにします。
      if (task && !this.isMilestoneTask(task)) {
        this.applyTaskClassAppearanceToBar(barWrapperElement, task);
      }

      return;
    }

    this.captureMilestoneLabelBaseState(labelElement);
    this.syncMilestoneAppearanceToBar(barWrapperElement, task, barElement, progressElement, labelElement);
    this.connectMilestoneMutationObserver(barWrapperElement, task.id, barElement, progressElement);
  }

  /**
   * マイルストーン用ひし形とラベル位置を現在のバー位置へ同期します。
   *
   * @param barWrapperElement 対象バー要素
   * @param task 対応するタスク
   * @param barElement バー本体
   * @param progressElement 進捗バー
   * @param labelElement ラベル
   */
  private syncMilestoneAppearanceToBar(
    barWrapperElement: SVGGElement,
    task: GuanttScopeTask,
    barElement: SVGGraphicsElement,
    progressElement: SVGGraphicsElement | null,
    labelElement: SVGTextElement | null,
  ): void {
    const outerDiamondElement = this.getOrCreateMilestonePolygon(barWrapperElement, 'milestone-diamond');
    const progressDiamondElement = this.getOrCreateMilestonePolygon(barWrapperElement, 'milestone-progress');
    const box = barElement.getBBox();
    const centerX = box.x + (box.width / 2);
    const centerY = box.y + (box.height / 2);
    const halfSize = Math.max(7, Math.min(box.height * 0.48, 10));
    const progressScale = Math.max(0, Math.min(task.progress, 100)) / 100;
    const progressHalfSize = halfSize * progressScale;
    const appearance = this.resolveTaskClassAppearance(task.custom_class);
    const outerFill = appearance?.barFill ?? '#d1d5db';
    const outerStroke = appearance?.progressStroke ?? appearance?.progressFill ?? '#64748b';
    const progressFill = appearance?.progressFill ?? '#475569';

    // 元のバーはドラッグ判定に利用し続けるため残しつつ、
    // 見た目だけをマイルストーン専用ラッパーとして扱います。
    barWrapperElement.classList.add('milestone-wrapper');

    outerDiamondElement.setAttribute('points', this.buildMilestonePolygonPoints(centerX, centerY, halfSize));
    outerDiamondElement.setAttribute('fill', outerFill);
    outerDiamondElement.setAttribute('stroke', outerStroke);
    outerDiamondElement.setAttribute('stroke-width', '1.25');
    outerDiamondElement.setAttribute('pointer-events', 'none');
    outerDiamondElement.dataset['baseStroke'] = outerStroke;
    outerDiamondElement.dataset['baseStrokeWidth'] = '1.25';

    if (progressScale > 0.01) {
      progressDiamondElement.setAttribute('points', this.buildMilestonePolygonPoints(centerX, centerY, progressHalfSize));
      progressDiamondElement.setAttribute('fill', progressFill);
      progressDiamondElement.setAttribute('stroke', 'none');
      progressDiamondElement.setAttribute('pointer-events', 'none');
      progressDiamondElement.style.display = '';
    } else {
      progressDiamondElement.style.display = 'none';
    }

    // 元バーはドラッグ座標の基準として残しますが、見た目は完全に隠します。
    // opacity を 0 にするだけでは環境差で薄い矩形が残ることがあるため、
    // SVG の visibility も hidden にして描画そのものを止めます。
    // ドラッグ操作は bar-wrapper 側で維持するため、バー本体は不可視でも問題ありません。
    barElement.style.fill = 'transparent';
    barElement.style.stroke = 'transparent';
    barElement.style.fillOpacity = '0';
    barElement.style.strokeOpacity = '0';
    barElement.style.opacity = '0';
    barElement.style.visibility = 'hidden';
    barElement.setAttribute('fill', 'transparent');
    barElement.setAttribute('stroke', 'transparent');
    barElement.setAttribute('fill-opacity', '0');
    barElement.setAttribute('stroke-opacity', '0');
    barElement.setAttribute('opacity', '0');
    barElement.setAttribute('visibility', 'hidden');
    barElement.setAttribute('stroke-width', '0');

    if (progressElement) {
      progressElement.style.fill = 'transparent';
      progressElement.style.stroke = 'transparent';
      progressElement.style.fillOpacity = '0';
      progressElement.style.strokeOpacity = '0';
      progressElement.style.opacity = '0';
      progressElement.style.visibility = 'hidden';
      progressElement.setAttribute('fill', 'transparent');
      progressElement.setAttribute('stroke', 'transparent');
      progressElement.setAttribute('fill-opacity', '0');
      progressElement.setAttribute('stroke-opacity', '0');
      progressElement.setAttribute('opacity', '0');
      progressElement.setAttribute('visibility', 'hidden');
      progressElement.setAttribute('stroke-width', '0');
    }

    barWrapperElement.querySelectorAll<SVGGraphicsElement>('.handle.left, .handle.right, .handle.progress').forEach((handleElement) => {
      handleElement.style.display = 'none';
    });

    if (labelElement) {
      labelElement.setAttribute('x', `${centerX + halfSize + 8}`);
      labelElement.setAttribute('y', `${centerY + 1}`);
      labelElement.style.textAnchor = 'start';
      labelElement.setAttribute('dominant-baseline', 'middle');
      labelElement.style.fill = '#0f172a';
      labelElement.style.pointerEvents = 'none';
      labelElement.setAttribute('fill', '#0f172a');
      labelElement.setAttribute('stroke', 'none');
    }
  }

  /**
   * マイルストーン用の属性監視を関連付けます。
   *
   * @param barWrapperElement 対象バー要素
   * @param taskId 対応するタスク ID
   * @param barElement バー本体
   * @param progressElement 進捗バー
   */
  private connectMilestoneMutationObserver(
    barWrapperElement: SVGGElement,
    taskId: string,
    barElement: SVGGraphicsElement,
    progressElement: SVGGraphicsElement | null,
  ): void {
    if (this.milestoneMutationObservers.has(barWrapperElement)) {
      return;
    }

    const syncAppearance = (): void => {
      const latestTask = this.tasks().find((candidateTask) => candidateTask.id === taskId);
      const latestLabelElement = barWrapperElement.querySelector<SVGTextElement>('.bar-label');
      const latestBarElement = barWrapperElement.querySelector<SVGGraphicsElement>('.bar');
      const latestProgressElement = barWrapperElement.querySelector<SVGGraphicsElement>('.bar-progress');

      if (!latestTask || !this.isMilestoneTask(latestTask) || !latestBarElement) {
        return;
      }

      this.syncMilestoneAppearanceToBar(barWrapperElement, latestTask, latestBarElement, latestProgressElement, latestLabelElement);
    };

    let frameId = 0;
    const scheduleSync = (): void => {
      if (frameId) {
        return;
      }

      frameId = requestAnimationFrame(() => {
        frameId = 0;
        syncAppearance();
      });
    };

    const observer = new MutationObserver(() => {
      scheduleSync();
    });

    observer.observe(barElement, {
      attributes: true,
      attributeFilter: ['x', 'y', 'width', 'height', 'rx', 'ry', 'transform'],
    });

    if (progressElement) {
      observer.observe(progressElement, {
        attributes: true,
        attributeFilter: ['x', 'y', 'width', 'height', 'rx', 'ry', 'transform'],
      });
    }

    this.milestoneMutationObservers.set(barWrapperElement, observer);
  }

  /**
   * 個別のマイルストーン監視を解除します。
   *
   * @param barWrapperElement 対象バー要素
   */
  private disconnectMilestoneMutationObserver(barWrapperElement: SVGGElement): void {
    const observer = this.milestoneMutationObservers.get(barWrapperElement);

    if (!observer) {
      return;
    }

    observer.disconnect();
    this.milestoneMutationObservers.delete(barWrapperElement);
  }

  /**
   * すべてのマイルストーン監視を解除します。
   */
  private disconnectMilestoneMutationObservers(): void {
    this.milestoneMutationObservers.forEach((observer) => observer.disconnect());
    this.milestoneMutationObservers.clear();
  }

  /**
   * マイルストーン用ポリゴン要素を取得または生成します。
   *
   * @param barWrapperElement 親バー要素
   * @param className 生成するクラス名
   * @returns ポリゴン要素
   */
  private getOrCreateMilestonePolygon(barWrapperElement: SVGGElement, className: string): SVGPolygonElement {
    const existingElement = barWrapperElement.querySelector<SVGPolygonElement>(`.${className}`);

    if (existingElement) {
      return existingElement;
    }

    const polygonElement = document.createElementNS('http://www.w3.org/2000/svg', 'polygon');
    polygonElement.classList.add(className);

    const labelElement = barWrapperElement.querySelector<SVGTextElement>('.bar-label');

    if (labelElement?.parentNode) {
      labelElement.parentNode.insertBefore(polygonElement, labelElement);
    } else {
      barWrapperElement.appendChild(polygonElement);
    }

    return polygonElement;
  }

  /**
   * マイルストーン用のひし形座標文字列を生成します。
   *
   * @param centerX 中心 X 座標
   * @param centerY 中心 Y 座標
   * @param halfSize 中心から各頂点までの距離
   * @returns SVG polygon 用の points 属性値
   */
  private buildMilestonePolygonPoints(centerX: number, centerY: number, halfSize: number): string {
    return [
      `${centerX},${centerY - halfSize}`,
      `${centerX + halfSize},${centerY}`,
      `${centerX},${centerY + halfSize}`,
      `${centerX - halfSize},${centerY}`,
    ].join(' ');
  }

  /**
   * マイルストーン表示を解除し、通常タスク向けの見た目へ戻します。
   *
   * @param barElement バー本体
   * @param progressElement 進捗バー
   * @param labelElement ラベル
   * @param barWrapperElement バーラッパー
   */
  private restoreMilestoneElementState(
    barElement: SVGGraphicsElement | null,
    progressElement: SVGGraphicsElement | null,
    labelElement: SVGTextElement | null,
    barWrapperElement: SVGGElement,
  ): void {
    // マイルストーン専用のラッパークラスを解除し、通常タスク向けの CSS を再び有効にします。
    barWrapperElement.classList.remove('milestone-wrapper');

    // 通常タスクの色分けは applyTaskClassAppearanceToBar 側で設定済みのため、
    // ここではマイルストーン表示のために追加した透明化だけを元へ戻します。
    // fill / stroke 自体を消してしまうと、通常タスクの色が失われるため触りません。
    barElement?.style.removeProperty('opacity');
    barElement?.style.removeProperty('fill-opacity');
    barElement?.style.removeProperty('stroke-opacity');
    barElement?.style.removeProperty('visibility');
    barElement?.removeAttribute('opacity');
    barElement?.removeAttribute('fill-opacity');
    barElement?.removeAttribute('stroke-opacity');
    barElement?.removeAttribute('visibility');
    progressElement?.style.removeProperty('opacity');
    progressElement?.style.removeProperty('fill-opacity');
    progressElement?.style.removeProperty('stroke-opacity');
    progressElement?.style.removeProperty('visibility');
    progressElement?.removeAttribute('opacity');
    progressElement?.removeAttribute('fill-opacity');
    progressElement?.removeAttribute('stroke-opacity');
    progressElement?.removeAttribute('visibility');

    barWrapperElement.querySelectorAll<SVGGraphicsElement>('.handle.left, .handle.right, .handle.progress').forEach((handleElement) => {
      handleElement.style.removeProperty('display');
    });

    if (labelElement) {
      const baseX = labelElement.dataset['milestoneBaseX'];
      const baseY = labelElement.dataset['milestoneBaseY'];
      const baseAnchor = labelElement.dataset['milestoneBaseAnchor'];

      if (baseX) {
        labelElement.setAttribute('x', baseX);
      }

      if (baseY) {
        labelElement.setAttribute('y', baseY);
      }

      if (baseAnchor) {
        labelElement.style.textAnchor = baseAnchor;
      } else {
        labelElement.style.removeProperty('text-anchor');
      }

      labelElement.removeAttribute('dominant-baseline');

      // 通常タスク側で適用済みの文字色は保持しつつ、
      // マイルストーン専用に付けた操作抑止だけ解除します。
      labelElement.style.removeProperty('pointer-events');
    }
  }

  /**
   * ラベルの元の配置情報を保持します。
   *
   * @param labelElement 対象ラベル
   */
  private captureMilestoneLabelBaseState(labelElement: SVGTextElement | null): void {
    if (!labelElement || labelElement.dataset['milestoneBaseCaptured'] === 'true') {
      return;
    }

    labelElement.dataset['milestoneBaseCaptured'] = 'true';
    labelElement.dataset['milestoneBaseX'] = labelElement.getAttribute('x') ?? '';
    labelElement.dataset['milestoneBaseY'] = labelElement.getAttribute('y') ?? '';
    labelElement.dataset['milestoneBaseAnchor'] = labelElement.style.textAnchor ?? '';
  }

  /**
   * 表示クラス名からバーの配色を決定します。
   *
   * @param customClass 表示クラス名
   * @returns 表示用の配色。適用不要な場合は null
   */
  private resolveTaskClassAppearance(customClass: string | undefined): TaskClassAppearance | null {
    const normalizedClass = this.normalizeDisplayClassSelectionValue(customClass);

    if (!normalizedClass || normalizedClass === 'project-header' || normalizedClass === 'section-header') {
      return null;
    }

    const presetAppearanceMap: Record<string, TaskClassAppearance> = {
      'color-slate': {
        barFill: '#94a3b8',
        barStroke: 'transparent',
        progressFill: '#475569',
        progressStroke: '#334155',
        labelFill: '#f8fafc',
        labelStroke: 'transparent',
      },
      'color-blue': {
        barFill: '#60a5fa',
        barStroke: 'transparent',
        progressFill: '#1d4ed8',
        progressStroke: '#1e40af',
        labelFill: '#f8fafc',
        labelStroke: 'transparent',
      },
      'color-sky': {
        barFill: '#38bdf8',
        barStroke: 'transparent',
        progressFill: '#0284c7',
        progressStroke: '#0369a1',
        labelFill: '#f8fafc',
        labelStroke: 'transparent',
      },
      'color-teal': {
        barFill: '#2dd4bf',
        barStroke: 'transparent',
        progressFill: '#0f766e',
        progressStroke: '#115e59',
        labelFill: '#f8fafc',
        labelStroke: 'transparent',
      },
      'color-green': {
        barFill: '#4ade80',
        barStroke: 'transparent',
        progressFill: '#15803d',
        progressStroke: '#166534',
        labelFill: '#f8fafc',
        labelStroke: 'transparent',
      },
      'color-lime': {
        barFill: '#a3e635',
        barStroke: 'transparent',
        progressFill: '#4d7c0f',
        progressStroke: '#3f6212',
        labelFill: '#f8fafc',
        labelStroke: 'transparent',
      },
      'color-yellow': {
        barFill: '#facc15',
        barStroke: 'transparent',
        progressFill: '#a16207',
        progressStroke: '#854d0e',
        labelFill: '#ffffff',
        labelStroke: 'transparent',
      },
      'color-amber': {
        barFill: '#fbbf24',
        barStroke: 'transparent',
        progressFill: '#b45309',
        progressStroke: '#92400e',
        labelFill: '#ffffff',
        labelStroke: 'transparent',
      },
      'color-orange': {
        barFill: '#fb923c',
        barStroke: 'transparent',
        progressFill: '#c2410c',
        progressStroke: '#9a3412',
        labelFill: '#f8fafc',
        labelStroke: 'transparent',
      },
      'color-red': {
        barFill: '#f87171',
        barStroke: 'transparent',
        progressFill: '#b91c1c',
        progressStroke: '#991b1b',
        labelFill: '#f8fafc',
        labelStroke: 'transparent',
      },
      'color-rose': {
        barFill: '#fb7185',
        barStroke: 'transparent',
        progressFill: '#be123c',
        progressStroke: '#9f1239',
        labelFill: '#f8fafc',
        labelStroke: 'transparent',
      },
      'color-purple': {
        barFill: '#a78bfa',
        barStroke: 'transparent',
        progressFill: '#6d28d9',
        progressStroke: '#5b21b6',
        labelFill: '#f8fafc',
        labelStroke: 'transparent',
      },
      'color-violet': {
        barFill: '#8b5cf6',
        barStroke: 'transparent',
        progressFill: '#5b21b6',
        progressStroke: '#4c1d95',
        labelFill: '#f8fafc',
        labelStroke: 'transparent',
      },
    };

    const presetAppearance = presetAppearanceMap[normalizedClass];

    if (presetAppearance) {
      return presetAppearance;
    }

    const hue = this.calculateDisplayClassHue(normalizedClass);

    return {
      barFill: this.toHslColor(hue, 62, 56),
      barStroke: 'transparent',
      progressFill: this.toHslColor(hue, 70, 38),
      progressStroke: this.toHslColor(hue, 74, 30),
      labelFill: '#f8fafc',
      labelStroke: 'transparent',
    };
  }

  /**
   * タスク種別を正規化します。
   *
   * @param value 元のタスク種別
   * @returns 正規化済みタスク種別
   */
  private normalizeTaskType(value: GuanttScopeTaskType | string | undefined | null): GuanttScopeTaskType {
    return value === 'milestone' ? 'milestone' : 'task';
  }

  /**
   * 指定タスクがマイルストーンかどうかを判定します。
   *
   * @param task 判定対象タスク
   * @returns マイルストーンの場合は true
   */
  private isMilestoneTask(task: GuanttScopeTask | undefined | null): boolean {
    return this.normalizeTaskType(task?.type) === 'milestone';
  }

  /**
   * 画面表示用のタスク種別ラベルを返します。
   *
   * @param taskType タスク種別
   * @returns 表示ラベル
   */
  private getTaskTypeLabel(taskType: GuanttScopeTaskType | string | undefined | null): string {
    return this.normalizeTaskType(taskType) === 'milestone' ? 'マイルストーン' : '通常タスク';
  }

  /**
   * 画面表示用の日付文字列へ整形します。
   *
   * @param value YYYY-MM-DD 形式の日付文字列
   * @returns YYYY/MM/DD 形式の表示文字列
   */
  private formatTaskDateText(value: string): string {
    return value.trim().replace(/-/g, '/');
  }

  /**
   * 表示クラスの画面表示ラベルを返します。
   *
   * @param customClass 表示クラス名
   * @returns 画面表示用ラベル
   */
  private getTaskDisplayClassLabel(customClass: string | undefined): string {
    const normalizedClass = this.normalizeDisplayClassSelectionValue(customClass);

    if (!normalizedClass) {
      return '未設定';
    }

    const matchedOption = this.baseTaskDisplayClassOptions.find((option) => option.value === normalizedClass);
    return matchedOption?.label ?? normalizedClass;
  }

  /**
   * ダウンロード用の背景色文字列を返します。
   *
   * @param customClass 表示クラス名
   * @returns 利用者向けの背景色文字列
   */
  private getTaskDisplayClassLabelForExport(customClass: string | undefined): string {
    const label = this.getTaskDisplayClassLabel(customClass);
    return label === '未設定' ? '' : label;
  }

  /**
   * 表示色プルダウン用の値を正規化します。
   *
   * 旧来の phase-* 値は色選択値へ寄せ、空値は空文字へそろえます。
   * 想定外の値は trim したうえでそのまま返し、既存データを壊さないようにします。
   *
   * @param rawValue 元の表示クラス値
   * @returns 正規化後の表示クラス値
   */
  private normalizeDisplayClassSelectionValue(rawValue: string | undefined | null): string {
    const trimmedValue = rawValue?.trim() ?? '';

    if (!trimmedValue) {
      return '';
    }

    const aliasValue = this.legacyDisplayClassAliasMap[trimmedValue];

    if (aliasValue) {
      return aliasValue;
    }

    return trimmedValue;
  }

  /**
   * 表示クラス名から再現性のある色相を計算します。
   *
   * @param value 表示クラス名
   * @returns 0〜359 の色相
   */
  private calculateDisplayClassHue(value: string): number {
    let hashValue = 0;

    for (const character of value) {
      hashValue = ((hashValue * 31) + character.charCodeAt(0)) % 3600;
    }

    return hashValue % 360;
  }

  /**
   * HSL 色を CSS 文字列へ変換します。
   *
   * @param hue 色相
   * @param saturation 彩度
   * @param lightness 明度
   * @returns CSS の hsl(...) 文字列
   */
  private toHslColor(hue: number, saturation: number, lightness: number): string {
    return `hsl(${hue} ${saturation}% ${lightness}%)`;
  }

  /**
   * 選択中タスクの強調表示をガントへ反映します。
   */
  private applySelectedTaskVisualState(): void {
    const hostElement = this.ganttHost?.nativeElement;
    const selectedTaskId = this.selectedTaskId();
    const currentTasks = this.visibleChartTasks();

    // 描画先がない場合は反映できません。
    if (!hostElement) {
      return;
    }

    const barWrapperElements = Array.from(hostElement.querySelectorAll('.bar-wrapper')) as SVGGElement[];
    const gridRowElements = Array.from(hostElement.querySelectorAll('.grid-row')) as SVGGraphicsElement[];

    barWrapperElements.forEach((barWrapperElement, index) => {
      const task = this.resolveTaskFromBarWrapper(barWrapperElement, index, currentTasks);
      const isSelected = !!selectedTaskId && task?.id === selectedTaskId;
      this.updateBarWrapperSelectionStyle(barWrapperElement, isSelected);
    });

    gridRowElements.forEach((gridRowElement, index) => {
      const task = currentTasks[index];
      const isSelected = !!selectedTaskId && task?.id === selectedTaskId;
      this.updateGridRowSelectionStyle(gridRowElement, isSelected);
    });
  }

  /**
   * タスクバーの選択見た目を更新します。
   *
   * @param barWrapperElement 対象のタスクバー要素
   * @param isSelected 選択状態かどうか
   */
  private updateBarWrapperSelectionStyle(barWrapperElement: SVGGElement, isSelected: boolean): void {
    const barElement = barWrapperElement.querySelector<SVGGraphicsElement>('.bar');
    const progressElement = barWrapperElement.querySelector<SVGGraphicsElement>('.bar-progress');
    const labelElement = barWrapperElement.querySelector<SVGTextElement>('.bar-label');
    const milestoneDiamondElement = barWrapperElement.querySelector<SVGPolygonElement>('.milestone-diamond');

    // マイルストーン時は元バーを透明化しているため、通常タスクのときだけ輪郭を切り替えます。
    if (barElement && !milestoneDiamondElement) {
      if (isSelected) {
        barElement.setAttribute('stroke', '#2563eb');
        barElement.setAttribute('stroke-width', '2');
      } else {
        barElement.removeAttribute('stroke');
        barElement.removeAttribute('stroke-width');
      }
    }

    if (milestoneDiamondElement) {
      if (isSelected) {
        milestoneDiamondElement.setAttribute('stroke', '#2563eb');
        milestoneDiamondElement.setAttribute('stroke-width', '2');
      } else {
        milestoneDiamondElement.setAttribute('stroke', milestoneDiamondElement.dataset['baseStroke'] ?? '#64748b');
        milestoneDiamondElement.setAttribute('stroke-width', milestoneDiamondElement.dataset['baseStrokeWidth'] ?? '1.25');
      }
    }

    // 進捗バー輪郭は通常タスクのみへ適用します。
    if (progressElement && !milestoneDiamondElement) {
      if (isSelected) {
        progressElement.setAttribute('stroke', '#1d4ed8');
        progressElement.setAttribute('stroke-width', '1.5');
      } else {
        progressElement.removeAttribute('stroke');
        progressElement.removeAttribute('stroke-width');
      }
    }

    // ラベルは太字化し、必要に応じて元へ戻します。
    if (labelElement) {
      labelElement.style.fontWeight = isSelected ? '700' : '';
    }
  }

  /**
   * 背景行の選択見た目を更新します。
   *
   * @param gridRowElement 対象の背景行要素
   * @param isSelected 選択状態かどうか
   */
  private updateGridRowSelectionStyle(gridRowElement: SVGGraphicsElement, isSelected: boolean): void {
    const rowFillElement = gridRowElement.querySelector<SVGGraphicsElement>('rect');

    // 背景矩形が存在しない場合は何もしません。
    if (!rowFillElement) {
      return;
    }

    if (isSelected) {
      rowFillElement.setAttribute('fill', '#dbeafe');
      rowFillElement.setAttribute('fill-opacity', '0.7');
    } else {
      rowFillElement.removeAttribute('fill');
      rowFillElement.removeAttribute('fill-opacity');
    }
  }

  /**
   * 行編集フォームの初期値を返します。
   *
   * @returns 初期化済みフォーム値
   */
  private createEmptyTaskEditFormValue(): TaskEditFormValue {
    return {
      project: '',
      taskId: '',
      dependencies: '',
      taskType: 'task',
      name: '',
      start: '',
      end: '',
      progress: 0,
      effort: '',
      assignee: '',
      parentTaskId: '',
      sortOrder: '',
      note: '',
      customClass: '',
    };
  }

  /**
   * タスク追加フォームの初期値を返します。
   *
   * @param projectName 初期選択するセクション名
   * @returns 初期化済みフォーム値
   */
  private createEmptyTaskAddFormValue(projectName = '', taskType: GuanttScopeTaskType = 'task'): TaskAddFormValue {
    const candidateDateTexts = [this.referenceDate(), this.displayStartDate(), this.getCurrentJstDateString()];
    const initialDateText = candidateDateTexts.find((value) => value && this.isValidDateText(value)) ?? this.getCurrentJstDateString();
    const defaultParentTaskId = this.buildDefaultTaskAddParentDisplayId(projectName);
    const defaultEndDate = taskType === 'milestone'
      ? initialDateText
      : this.buildDefaultTaskAddEndDate(initialDateText);

    return {
      project: projectName,
      taskId: this.buildNextTaskDisplayId(projectName),
      taskType,
      name: '',
      start: initialDateText,
      end: defaultEndDate,
      progress: 0,
      effort: '',
      assignee: '',
      parentTaskId: defaultParentTaskId,
      sortOrder: `${this.buildNextTaskSortOrder(projectName, defaultParentTaskId)}`,
      note: '',
      dependencies: '',
      customClass: '',
    };
  }

  /**
   * タスク追加ドロワーで既定表示する終了日を返します。
   *
   * 開始日を含めて 6 日間の作業期間になるよう、開始日の 5 日後を既定値にします。
   * 入力値が不正な場合は、そのまま返します。
   *
   * @param startDateText 開始日
   * @returns 既定の終了日
   */
  private buildDefaultTaskAddEndDate(startDateText: string): string {
    if (!this.isValidDateText(startDateText)) {
      return startDateText;
    }

    return this.toDateText(this.addDays(this.parseDate(startDateText), 5));
  }

  /**
   * セクション追加フォームの初期値を生成します。
   *
   * @returns 初期フォーム値
   */
  private createEmptySectionAddFormValue(): SectionAddFormValue {
    return {
      name: '',
    };
  }

  /**
   * セクション編集フォームの初期値を生成します。
   *
   * @returns 初期フォーム値
   */
  private createEmptySectionEditFormValue(): SectionEditFormValue {
    return {
      originalName: '',
      name: '',
    };
  }

  /**
   * セクション追加フォームの入力値を検証します。
   *
   * @param formValue 検証対象フォーム値
   * @returns エラーメッセージ一覧
   */
  private validateSectionAddFormValue(formValue: SectionAddFormValue): string[] {
    const validationMessages: string[] = [];
    const normalizedSectionName = formValue.name.trim();

    if (!normalizedSectionName) {
      validationMessages.push('セクション名を入力してください。');
    }

    const exists = this.tasks().some((task) => (task.project?.trim() ?? '') === normalizedSectionName);

    if (exists) {
      validationMessages.push('同じ名前のセクションが既に存在します。');
    }

    return validationMessages;
  }

  /**
   * 空のセクション表示に使用するプレースホルダー行を生成します。
   *
   * @param sectionName セクション名
   * @returns プレースホルダー行
   */
  /**
   * セクション編集フォームの入力値を検証します。
   *
   * @param formValue 検証対象フォーム値
   * @returns エラーメッセージ一覧
   */
  private validateSectionEditFormValue(formValue: SectionEditFormValue): string[] {
    const validationMessages: string[] = [];
    const originalName = formValue.originalName.trim();
    const normalizedSectionName = formValue.name.trim();

    if (!normalizedSectionName) {
      validationMessages.push('最上位タスク名を入力してください。');
    }

    const exists = this.tasks().some((task) => {
      const projectName = task.project?.trim() ?? '';
      return projectName === normalizedSectionName && projectName !== originalName;
    });

    if (exists) {
      validationMessages.push('同じ最上位タスク名が既に存在します。');
    }

    return validationMessages;
  }

  /**
   * 空のセクション表示に使用するプレースホルダー行を生成します。
   *
   * @param sectionName セクション名
   * @returns プレースホルダー行
   */
  private createSectionPlaceholderTask(sectionName: string): GuanttScopeTask {
    this.sectionPlaceholderSequence += 1;
    const anchorDate = this.getSectionPlaceholderAnchorDate();

    return {
      id: `__section_placeholder__${this.sectionPlaceholderSequence}`,
      name: '',
      start: anchorDate,
      end: anchorDate,
      progress: 0,
      custom_class: 'section-placeholder',
      project: sectionName,
    };
  }


  /**
   * セクションごとの見た目を安定させるため、実タスク数に応じてプレースホルダー行を補正します。
   * 実タスクが 0 件のときは空セクション用に 1 行、1 件のときは高さを 2 行ぶん確保するため 1 行を補完します。
   * 2 件以上あるセクションでは余分なプレースホルダーを除去します。
   *
   * @param tasks 補正対象タスク一覧
   * @returns プレースホルダー補正後タスク一覧
   */
  private ensureMinimumSectionRows(tasks: readonly GuanttScopeTask[]): GuanttScopeTask[] {
    const groupedTasks = new Map<string, { editableTasks: GuanttScopeTask[]; placeholderTasks: GuanttScopeTask[] }>();
    const orderedProjectNames: string[] = [];

    tasks.forEach((task) => {
      const projectName = task.project?.trim() || '最上位タスク未設定';
      let currentGroup = groupedTasks.get(projectName);

      if (!currentGroup) {
        currentGroup = { editableTasks: [], placeholderTasks: [] };
        groupedTasks.set(projectName, currentGroup);
        orderedProjectNames.push(projectName);
      }

      if (this.isSectionPlaceholderTask(task)) {
        currentGroup.placeholderTasks.push(task);
        return;
      }

      currentGroup.editableTasks.push(task);
    });

    const normalizedTasks: GuanttScopeTask[] = [];

    orderedProjectNames.forEach((projectName) => {
      const currentGroup = groupedTasks.get(projectName);

      if (!currentGroup) {
        return;
      }

      normalizedTasks.push(...currentGroup.editableTasks);

      // セクションは 1 件以下のときでも見た目上 2 行ぶん確保します。
      // そのため、実タスク 0 件なら 2 行、1 件なら 1 行のプレースホルダーを補完します。
      const requiredPlaceholderCount = Math.max(2 - currentGroup.editableTasks.length, 0);

      for (let index = 0; index < requiredPlaceholderCount; index += 1) {
        normalizedTasks.push(currentGroup.placeholderTasks[index] ?? this.createSectionPlaceholderTask(projectName));
      }
    });

    return normalizedTasks;
  }

  /**
   * 空セクション用プレースホルダーの配置日を返します。
   *
   * @returns 配置基準日
   */
  private getSectionPlaceholderAnchorDate(): string {
    const candidates = [this.displayStartDate(), this.referenceDate(), this.getCurrentJstDateString()];

    for (const candidate of candidates) {
      if (candidate && this.isValidDateText(candidate)) {
        return candidate;
      }
    }

    return this.getCurrentJstDateString();
  }

  /**
   * タスク追加フォームの入力値を検証します。
   *
   * @param formValue 検証対象フォーム値
   * @returns エラーメッセージ一覧
   */
  private validateTaskAddFormValue(formValue: TaskAddFormValue): string[] {
    const validationMessages: string[] = [];
    const normalizedProjectName = this.resolveTaskAddProjectName(formValue.parentTaskId, formValue.name);
    const normalizedTaskId = formValue.taskId.trim();
    const normalizedTaskName = formValue.name.trim();

    if (!normalizedTaskId) {
      validationMessages.push('タスク ID を入力してください。');
    }

    if (!normalizedTaskName) {
      validationMessages.push('名称を入力してください。');
    }

    if (!formValue.start || !formValue.end) {
      validationMessages.push('開始日と終了日を入力してください。');
    }

    if (formValue.start && !this.isValidDateText(formValue.start)) {
      validationMessages.push('開始日は YYYY-MM-DD 形式で入力してください。');
    }

    if (formValue.end && !this.isValidDateText(formValue.end)) {
      validationMessages.push('終了日は YYYY-MM-DD 形式で入力してください。');
    }

    if (formValue.start && formValue.end && formValue.start > formValue.end) {
      validationMessages.push('終了日は開始日以降の日付を入力してください。');
    }

    if (!Number.isFinite(Number(formValue.progress)) || Number(formValue.progress) < 0 || Number(formValue.progress) > 100) {
      validationMessages.push('進捗率は 0 から 100 の範囲で入力してください。');
    }

    if (!this.isValidOptionalEffortInput(formValue.effort)) {
      validationMessages.push('工数は 0 以上の数値で入力してください。');
    }

    if (!this.isValidOptionalSortOrderInput(formValue.sortOrder)) {
      validationMessages.push('表示順は 0 以上の整数で入力してください。');
    }

    const existingTaskIdSet = new Set(
      this.tasks()
        .filter((task) => this.isEditableTask(task))
        .map((task) => this.toOriginalTaskId(task.id)),
    );

    if (normalizedTaskId && existingTaskIdSet.has(normalizedTaskId)) {
      validationMessages.push('同じタスク ID が既に存在します。');
    }


    const normalizedParentTaskId = formValue.parentTaskId.trim();
    const availableParentTaskMap = this.buildAvailableParentTaskMapForProject('');

    if (normalizedParentTaskId && !availableParentTaskMap.has(normalizedParentTaskId)) {
      validationMessages.push('親タスクには通常タスクを指定してください。');
    }

    const dependencyIds = this.parseTaskEditDependencyIds(formValue.dependencies);

    if (normalizedTaskId && dependencyIds.includes(normalizedTaskId)) {
      validationMessages.push('依存タスクに自分自身のタスク ID は指定できません。');
    }

    const availableDependencyMap = this.buildAvailableDependencyMapForProject('');
    const missingDependencyIds = dependencyIds.filter((dependencyId) => !availableDependencyMap.has(dependencyId));

    if (missingDependencyIds.length > 0) {
      validationMessages.push(`依存タスクに存在しないタスク ID が含まれています: ${missingDependencyIds.join(', ')}`);
    }

    return validationMessages;
  }

  /**
   * 新規追加時に既定で選択する親タスクの表示用 ID を返します。
   *
   * @returns 既定の親タスク表示用 ID
   */
  private getDefaultParentTaskDisplayIdForNewTask(): string {
    const selectedTask = this.selectedTask();

    if (!selectedTask) {
      return '';
    }

    if (!this.isMilestoneTask(selectedTask)) {
      return this.toOriginalTaskId(selectedTask.id);
    }

    return selectedTask.parentId ? this.toOriginalTaskId(selectedTask.parentId) : '';
  }

  /**
   * タスク追加フォームの内部グループ名を解決します。
   *
   * @param parentDisplayTaskId 親タスクの表示用 ID
   * @param fallbackName 親なし時の代替名称
   * @returns 内部保持用のグループ名
   */
  private resolveTaskAddProjectName(parentDisplayTaskId: string, fallbackName: string): string {
    const normalizedParentTaskId = parentDisplayTaskId.trim();

    if (!normalizedParentTaskId) {
      return fallbackName.trim();
    }

    const parentTaskId = this.buildAvailableParentTaskMapForProject('').get(normalizedParentTaskId);
    const parentTask = this.tasks().find((task) => task.id === parentTaskId);

    return parentTask ? this.getRootTaskName(parentTask) : fallbackName.trim();
  }

  /**
   * タスク追加時に既定で選択する親タスクの表示用 ID を返します。
   * 1 セクションに代表となる親タスクが 1 件だけ存在する場合、その配下へ追加しやすくするため自動選択します。
   *
   * @param projectName 対象セクション名
   * @returns 既定親タスクの表示用 ID。候補が一意に決まらない場合は空文字
   */
  private buildDefaultTaskAddParentDisplayId(projectName: string): string {
    const normalizedProjectName = projectName.trim();

    if (!normalizedProjectName) {
      return '';
    }

    const rootTasks = this.tasks().filter((task) => (
      this.isEditableTask(task)
      && !this.isMilestoneTask(task)
      && (task.project?.trim() ?? '') === normalizedProjectName
      && !(task.parentId?.trim())
    ));

    if (rootTasks.length !== 1) {
      return '';
    }

    return this.toOriginalTaskId(rootTasks[0].id);
  }

  /**
   * 指定したセクション内で選択可能な依存タスク候補一覧を返します。
   *
   * @param projectName 対象セクション名
   * @returns 元タスク ID から内部タスク ID を引けるマップ
   */
  private buildAvailableDependencyMapForProject(projectName: string): Map<string, string> {
    const normalizedProjectName = projectName.trim();
    const dependencyMap = new Map<string, string>();

    this.tasks().forEach((task) => {
      if (!this.isEditableTask(task)) {
        return;
      }

      if (normalizedProjectName && (task.project?.trim() ?? '') !== normalizedProjectName) {
        return;
      }

      dependencyMap.set(this.toOriginalTaskId(task.id), task.id);
    });

    return dependencyMap;
  }


  /**
   * 指定したセクション内で選択可能な親タスク候補一覧を返します。
   *
   * @param projectName 対象セクション名
   * @param excludedTaskId 候補から除外する内部タスク ID
   * @param excludedDescendantIds 候補から除外する配下タスク ID 一覧
   * @returns 元タスク ID から内部タスク ID を引けるマップ
   */
  private buildAvailableParentTaskMapForProject(
    projectName: string,
    excludedTaskId?: string,
    excludedDescendantIds?: ReadonlySet<string>,
  ): Map<string, string> {
    const normalizedProjectName = projectName.trim();
    const parentTaskMap = new Map<string, string>();

    this.tasks().forEach((task) => {
      if (!this.isEditableTask(task) || this.isMilestoneTask(task)) {
        return;
      }

      if (normalizedProjectName && (task.project?.trim() ?? '') !== normalizedProjectName) {
        return;
      }

      if (excludedTaskId && task.id === excludedTaskId) {
        return;
      }

      if (excludedDescendantIds?.has(task.id)) {
        return;
      }

      parentTaskMap.set(this.toOriginalTaskId(task.id), task.id);
    });

    return parentTaskMap;
  }

  /**
   * 親タスク選択肢の表示用一覧を返します。
   *
   * @param projectName 対象セクション名
   * @param excludedTaskId 候補から除外する内部タスク ID
   * @param excludedDescendantIds 候補から除外する配下タスク ID 一覧
   * @returns 表示用選択肢一覧
   */
  private buildParentTaskOptions(
    projectName: string,
    excludedTaskId?: string,
    excludedDescendantIds?: ReadonlySet<string>,
  ): readonly { readonly value: string; readonly label: string }[] {
    const parentTaskMap = this.buildAvailableParentTaskMapForProject(projectName, excludedTaskId, excludedDescendantIds);

    return [...parentTaskMap.entries()]
      .sort((left, right) => {
        const leftTask = this.tasks().find((task) => task.id === left[1]);
        const rightTask = this.tasks().find((task) => task.id === right[1]);

        return this.compareTaskSortOrder(leftTask, rightTask);
      })
      .map(([displayTaskId, internalTaskId]) => {
        const task = this.tasks().find((currentTask) => currentTask.id === internalTaskId);
        const taskName = task?.name?.trim() ?? '';

        return {
          value: displayTaskId,
          label: taskName ? `${displayTaskId} / ${taskName}` : displayTaskId,
        };
      });
  }

  /**
   * タスク追加で入力された親タスク ID を、内部保持用 ID へ変換します。
   *
   * @param projectName 追加先セクション名
   * @param value 入力値
   * @returns 内部保持用の親タスク ID
   */
  private normalizeTaskAddParentId(projectName: string, value: string): string | undefined {
    const normalizedValue = value.trim();

    if (!normalizedValue) {
      return undefined;
    }

    return this.buildAvailableParentTaskMapForProject(projectName).get(normalizedValue);
  }

  /**
   * タスク編集で入力された親タスク ID を、内部保持用 ID へ変換します。
   *
   * @param value 入力値
   * @param targetTask 編集対象タスク
   * @returns 内部保持用の親タスク ID
   */
  private normalizeTaskEditParentId(value: string, targetTask: GuanttScopeTask): string | undefined {
    const normalizedValue = value.trim();

    if (!normalizedValue) {
      return undefined;
    }

    return this.buildAvailableParentTaskMapForProject(
      '',
      targetTask.id,
      this.collectDescendantTaskIds(targetTask.id),
    ).get(normalizedValue);
  }

  /**
   * 指定セクション・親タスク配下で次に使用する表示順を返します。
   *
   * @param projectName 対象セクション名
   * @param parentDisplayTaskId 親タスクの表示用 ID
   * @param excludedTaskId 集計から除外する内部タスク ID
   * @returns 次に使用する表示順
   */
  private buildNextTaskSortOrder(projectName: string, parentDisplayTaskId = '', excludedTaskId?: string): number {
    const normalizedProjectName = projectName.trim();
    const normalizedParentTaskId = parentDisplayTaskId.trim();
    const parentTaskId = normalizedParentTaskId
      ? this.buildAvailableParentTaskMapForProject(normalizedProjectName, excludedTaskId).get(normalizedParentTaskId)
      : undefined;
    const siblingTasks = this.tasks().filter((task) => {
      if (!this.isEditableTask(task)) {
        return false;
      }

      if (normalizedProjectName && (task.project?.trim() ?? '') !== normalizedProjectName) {
        return false;
      }

      if (excludedTaskId && task.id === excludedTaskId) {
        return false;
      }

      return (task.parentId ?? '') === (parentTaskId ?? '');
    });

    if (siblingTasks.length === 0) {
      return 10;
    }

    const maximumSortOrder = siblingTasks.reduce((maxValue, task, index) => (
      Math.max(maxValue, task.sortOrder ?? ((index + 1) * 10))
    ), 0);

    return maximumSortOrder + 10;
  }

  /**
   * タスク追加で入力された依存タスク ID 群を、内部保持用の依存関係文字列へ変換します。
   *
   * @param projectName 追加先セクション名
   * @param value 入力値
   * @returns 内部保持用の依存関係文字列
   */
  private normalizeTaskAddDependencies(projectName: string, value: string): string | undefined {
    const dependencyIds = this.parseTaskEditDependencyIds(value);

    if (dependencyIds.length === 0) {
      return undefined;
    }

    const availableDependencyMap = this.buildAvailableDependencyMapForProject('');
    const normalizedDependencyIds = dependencyIds
      .map((dependencyId) => availableDependencyMap.get(dependencyId))
      .filter((dependencyId): dependencyId is string => !!dependencyId);

    return normalizedDependencyIds.length > 0 ? normalizedDependencyIds.join(',') : undefined;
  }

  /**
   * タスク追加フォームの入力値から新規タスクを生成します。
   *
   * @param formValue 入力済みフォーム値
   * @returns 追加用タスク
   */
  private createTaskFromAddFormValue(formValue: TaskAddFormValue): GuanttScopeTask {
    const normalizedTaskName = formValue.name.trim();
    const normalizedTaskId = formValue.taskId.trim();
    const normalizedParentId = this.normalizeTaskAddParentId(formValue.project, formValue.parentTaskId);
    const normalizedTaskType = this.normalizeTaskType(formValue.taskType);
    const normalizedProjectName = normalizedParentId
      ? this.getRootTaskName(this.tasks().find((task) => task.id === normalizedParentId) ?? null)
      : normalizedTaskName;
    const normalizedEffort = this.parseOptionalEffortInput(formValue.effort);
    const normalizedAssignee = this.normalizeOptionalText(formValue.assignee);
    const normalizedProgress = Math.max(0, Math.min(100, Math.round(Number(formValue.progress))));
    const normalizedSortOrder = this.parseOptionalSortOrderInput(formValue.sortOrder)
      ?? this.buildNextTaskSortOrder(normalizedProjectName, formValue.parentTaskId.trim());
    const normalizedNote = this.normalizeOptionalText(formValue.note);
    const normalizedCustomClass = this.normalizeDisplayClassSelectionValue(formValue.customClass);

    return {
      id: this.buildTaskIdForProject(normalizedProjectName, normalizedTaskId),
      project: normalizedProjectName,
      name: normalizedTaskName,
      start: formValue.start,
      end: normalizedTaskType === 'milestone' ? formValue.start : formValue.end,
      progress: normalizedProgress,
      effort: normalizedEffort,
      assignee: normalizedAssignee,
      parentId: normalizedParentId,
      sortOrder: normalizedSortOrder,
      note: normalizedNote,
      dependencies: this.normalizeTaskAddDependencies(normalizedProjectName, formValue.dependencies),
      custom_class: normalizedCustomClass || undefined,
      type: normalizedTaskType,
      isExpanded: true,
    };
  }

  /**
   * 追加タスクを対象最上位タスクの末尾へ挿入します。
   *
   * @param currentTasks 現在のタスク一覧
   * @param newTask 追加するタスク
   * @returns 更新後タスク一覧
   */
  private insertTaskIntoProject(currentTasks: readonly GuanttScopeTask[], newTask: GuanttScopeTask): GuanttScopeTask[] {
    const projectName = newTask.project?.trim() ?? '';
    const nextTasks = [...currentTasks];
    let insertIndex = -1;

    nextTasks.forEach((task, index) => {
      if ((task.project?.trim() ?? '') === projectName) {
        insertIndex = index;
      }
    });

    if (insertIndex >= 0) {
      nextTasks.splice(insertIndex + 1, 0, newTask);
      return this.normalizeTaskCollection(nextTasks);
    }

    nextTasks.push(newTask);
    return this.normalizeTaskCollection(nextTasks);
  }


  /**
   * 指定したタスクを一覧から削除し、依存関係と空セクション状態を整えます。
   *
   * @param currentTasks 現在のタスク一覧
   * @param targetTask 削除対象タスク
   * @returns 更新後タスク一覧
   */
  private removeTaskFromCollection(currentTasks: readonly GuanttScopeTask[], targetTask: GuanttScopeTask): GuanttScopeTask[] {
    const targetProjectName = targetTask.project?.trim() ?? '';
    const nextTasks: GuanttScopeTask[] = [];
    let insertPlaceholderIndex = -1;

    currentTasks.forEach((task) => {
      if (task.id === targetTask.id) {
        insertPlaceholderIndex = nextTasks.length;
        return;
      }

      nextTasks.push(this.removeDependencyReference(task, targetTask.id));
    });

    // 同じセクションに実タスクが残っていない場合は、空セクション表示を維持するためプレースホルダーを補完します。
    const hasRemainingEditableTask = nextTasks.some((task) => this.isEditableTask(task) && (task.project?.trim() ?? '') === targetProjectName);
    const hasSectionPlaceholder = nextTasks.some((task) => this.isSectionPlaceholderTask(task) && (task.project?.trim() ?? '') === targetProjectName);

    if (!hasRemainingEditableTask && !hasSectionPlaceholder && targetProjectName) {
      nextTasks.splice(Math.max(insertPlaceholderIndex, 0), 0, this.createSectionPlaceholderTask(targetProjectName));
    }

    return nextTasks;
  }


  /**
   * 指定したセクションを一覧から削除し、他タスクの依存関係も整えます。
   *
   * @param currentTasks 現在のタスク一覧
   * @param targetSectionName 削除対象セクション名
   * @returns 更新後タスク一覧
   */
  private removeSectionFromCollection(currentTasks: readonly GuanttScopeTask[], targetSectionName: string): GuanttScopeTask[] {
    const normalizedTargetSectionName = targetSectionName.trim();

    if (!normalizedTargetSectionName) {
      return [...currentTasks];
    }

    const deletedTaskIds = new Set(
      currentTasks
        .filter((task) => this.isEditableTask(task) && (task.project?.trim() ?? '') === normalizedTargetSectionName)
        .map((task) => task.id),
    );

    return currentTasks
      .filter((task) => (task.project?.trim() ?? '') !== normalizedTargetSectionName)
      .map((task) => {
        let nextTask = { ...task };

        deletedTaskIds.forEach((deletedTaskId) => {
          nextTask = this.removeDependencyReference(nextTask, deletedTaskId);
        });

        return nextTask;
      });
  }

  /**
   * 指定した依存先タスク ID を、対象タスクの依存関係から取り除きます。
   *
   * @param task 更新対象タスク
   * @param deletedTaskId 削除されたタスクの内部 ID
   * @returns 更新後タスク
   */
  private removeDependencyReference(task: GuanttScopeTask, deletedTaskId: string): GuanttScopeTask {
    const currentDependencyIds = this.parseDependencyValue(task.dependencies);

    // 削除対象を参照していない場合はそのまま返します。
    if (!currentDependencyIds.includes(deletedTaskId)) {
      return task;
    }

    const nextDependencyIds = currentDependencyIds.filter((dependencyId) => dependencyId !== deletedTaskId);

    return {
      ...task,
      dependencies: nextDependencyIds.length > 0 ? nextDependencyIds.join(',') : undefined,
    };
  }

  /**
   * 指定セクションへ追加する新規タスクの内部 ID を生成します。
   *
   * @param projectName セクション名
   * @param originalTaskId 元タスク ID
   * @returns 内部タスク ID
   */
  private buildTaskIdForProject(projectName: string, originalTaskId: string): string {
    return `${this.resolveProjectScopePrefix(projectName)}__${originalTaskId}`;
  }

  /**
   * 指定セクションの内部スコープ接頭辞を返します。
   * 既存タスクがない手動追加セクションでは、手動追加用の接頭辞を生成します。
   *
   * @param projectName セクション名
   * @returns 内部スコープ接頭辞
   */
  private resolveProjectScopePrefix(projectName: string): string {
    const existingTask = this.tasks().find((task) => this.isEditableTask(task) && (task.project?.trim() ?? '') === projectName);

    if (existingTask) {
      return this.getTaskScopePrefix(existingTask.id);
    }

    return this.buildManualProjectScopePrefix(projectName);
  }

  /**
   * 手動追加セクションで使用する内部スコープ接頭辞を生成します。
   *
   * @param projectName セクション名
   * @returns 手動追加用の内部スコープ接頭辞
   */
  private buildManualProjectScopePrefix(projectName: string): string {
    return `manual__${this.toSafeIdentifier(projectName)}`;
  }

  /**
   * 指定セクション内で使用する次の表示用タスク ID を自動採番します。
   * 末尾が数値の既存 ID がある場合は、その接頭辞と最大番号を引き継いで 1 つ進めます。
   * 数値付き ID が存在しない場合は、T1 形式で採番します。
   *
   * @param projectName セクション名
   * @returns 次に使用する表示用タスク ID
   */
  private buildNextTaskDisplayId(projectName: string, fallbackPrefix = 'T'): string {
    const normalizedProjectName = projectName.trim();
    const projectTaskIds = this.tasks()
      .filter((task) => this.isEditableTask(task) && (task.project?.trim() ?? '') === normalizedProjectName)
      .map((task) => this.toOriginalTaskId(task.id));
    const existingTaskIdSet = new Set(
      this.tasks()
        .filter((task) => this.isEditableTask(task))
        .map((task) => this.toOriginalTaskId(task.id)),
    );
    const prefixSummaryMap = new Map<string, { count: number; maxNumber: number }>();

    projectTaskIds.forEach((taskId) => {
      const matchedResult = /^(.*?)(\d+)$/.exec(taskId.trim());

      if (!matchedResult) {
        return;
      }

      const prefix = matchedResult[1] || fallbackPrefix;
      const numericValue = Number.parseInt(matchedResult[2], 10);
      const currentSummary = prefixSummaryMap.get(prefix) ?? { count: 0, maxNumber: 0 };

      prefixSummaryMap.set(prefix, {
        count: currentSummary.count + 1,
        maxNumber: Math.max(currentSummary.maxNumber, numericValue),
      });
    });

    let selectedPrefix = fallbackPrefix;
    let nextNumber = 1;

    prefixSummaryMap.forEach((summary, prefix) => {
      const selectedSummary = prefixSummaryMap.get(selectedPrefix) ?? { count: 0, maxNumber: 0 };
      const shouldSelect = summary.count > 0
        && (
          summary.count > selectedSummary.count
          || (summary.count === selectedSummary.count && summary.maxNumber > selectedSummary.maxNumber)
        );

      if (shouldSelect) {
        selectedPrefix = prefix;
        nextNumber = summary.maxNumber + 1;
      }
    });

    if (!prefixSummaryMap.has(selectedPrefix)) {
      selectedPrefix = fallbackPrefix;
      nextNumber = 1;
    }

    let generatedTaskId = `${selectedPrefix}${nextNumber}`;

    while (existingTaskIdSet.has(generatedTaskId)) {
      nextNumber += 1;
      generatedTaskId = `${selectedPrefix}${nextNumber}`;
    }

    return generatedTaskId;
  }

  /**
   * 次に使用する最上位タスク用の表示 ID を返します。
   *
   * @returns 最上位タスク用の表示 ID
   */
  private buildNextRootTaskDisplayId(): string {
    return this.buildNextTaskDisplayId('', 'P');
  }


  /**
   * タスク名インライン編集用入力へフォーカスします。
   */
  private focusInlineTaskNameInput(): void {
    window.setTimeout(() => {
      const inputElement = this.inlineTaskNameInput?.nativeElement;

      if (!inputElement) {
        return;
      }

      inputElement.focus();
      inputElement.select();
    }, 0);
  }

  /**
   * セクション名インライン編集用入力へフォーカスします。
   *
   * セクション行は絶対配置で再描画されるため、描画直後の 1 回だけでは
   * フォーカスが外れる場合があります。
   * そのため、次フレームでもう一度フォーカスを試みます。
   */
  /**
   * セクション名インライン編集ポップオーバーの表示位置を更新します。
   *
   * @param triggerElement 編集開始時にダブルクリックされた要素
   * @param projectName 編集対象セクション名
   */
  private updateInlineSectionEditorViewport(triggerElement: HTMLElement | null | undefined, projectName: string): void {
    const anchorElement = triggerElement ?? this.findSectionButtonElement(projectName);

    if (!anchorElement) {
      this.inlineSectionEditorViewportTop.set(120);
      this.inlineSectionEditorViewportLeft.set(24);
      this.inlineSectionEditorViewportWidth.set(280);
      return;
    }

    const anchorRect = anchorElement.getBoundingClientRect();
    const viewportPadding = 12;
    const desiredWidth = Math.max(anchorRect.width - 16, 220);
    const maxAvailableWidth = Math.max(window.innerWidth - viewportPadding * 2, 220);
    const resolvedWidth = Math.min(desiredWidth, maxAvailableWidth);
    const resolvedLeft = Math.min(
      Math.max(anchorRect.left + 8, viewportPadding),
      Math.max(window.innerWidth - resolvedWidth - viewportPadding, viewportPadding),
    );
    const resolvedTop = Math.min(
      Math.max(anchorRect.top, viewportPadding),
      Math.max(window.innerHeight - 120, viewportPadding),
    );

    this.inlineSectionEditorViewportTop.set(resolvedTop);
    this.inlineSectionEditorViewportLeft.set(resolvedLeft);
    this.inlineSectionEditorViewportWidth.set(resolvedWidth);
  }

  /**
   * 現在編集中のセクション名に紐づくボタン要素を検索します。
   *
   * @param projectName 検索対象セクション名
   * @returns セクションボタン要素
   */
  private findSectionButtonElement(projectName: string): HTMLElement | null {
    const normalizedProjectName = projectName.trim();

    if (!normalizedProjectName) {
      return null;
    }

    const escapedProjectName = this.escapeAttributeSelectorValue(normalizedProjectName);
    return this.hostElement.nativeElement.querySelector(`[data-section-name="${escapedProjectName}"]`) as HTMLElement | null;
  }

  /**
   * 属性セレクターで使用する文字列をエスケープします。
   *
   * @param value エスケープ対象文字列
   * @returns エスケープ済み文字列
   */
  private escapeAttributeSelectorValue(value: string): string {
    return value.replace(/\\/g, '\\\\').replace(/"/g, '\\"');
  }

  /**
   * セクション名インライン編集ポップオーバーの表示位置を再計算します。
   */
  private refreshInlineSectionEditorViewport(): void {
    const editingSectionName = this.inlineSectionNameEditTarget()?.trim() ?? '';

    if (!editingSectionName) {
      return;
    }

    this.updateInlineSectionEditorViewport(null, editingSectionName);
  }

  /**
   * セクション名インライン編集用入力へフォーカスします。
   */
  private focusInlineSectionNameInput(): void {
    window.setTimeout(() => {
      this.refreshInlineSectionEditorViewport();
      const inputElement = this.inlineSectionNameInput?.nativeElement;

      if (!inputElement) {
        return;
      }

      inputElement.focus();
      inputElement.select();

      window.requestAnimationFrame(() => {
        this.refreshInlineSectionEditorViewport();
        const refreshedInputElement = this.inlineSectionNameInput?.nativeElement;

        if (!refreshedInputElement) {
          return;
        }

        refreshedInputElement.focus();
        refreshedInputElement.select();
      });
    }, 0);
  }

  /**
   * 行編集フォームの入力値を検証します。
   *
   * @param formValue 検証対象フォーム値
   * @param selectedTask 現在編集中のタスク
   * @returns エラーメッセージ一覧
   */
  private validateTaskEditFormValue(formValue: TaskEditFormValue, selectedTask: GuanttScopeTask): string[] {
    const validationMessages: string[] = [];

    // 必須項目を確認します。
    if (!formValue.name.trim()) {
      validationMessages.push('タスク名を入力してください。');
    }

    if (!formValue.start || !formValue.end) {
      validationMessages.push('開始日と終了日を入力してください。');
    }

    // 日付形式と期間逆転を確認します。
    if (formValue.start && !this.isValidDateText(formValue.start)) {
      validationMessages.push('開始日は YYYY-MM-DD 形式で入力してください。');
    }

    if (formValue.end && !this.isValidDateText(formValue.end)) {
      validationMessages.push('終了日は YYYY-MM-DD 形式で入力してください。');
    }

    if (formValue.start && formValue.end && formValue.start > formValue.end) {
      validationMessages.push('終了日は開始日以降の日付を入力してください。');
    }

    // 進捗率の範囲を確認します。
    if (!Number.isFinite(Number(formValue.progress)) || Number(formValue.progress) < 0 || Number(formValue.progress) > 100) {
      validationMessages.push('進捗率は 0 から 100 の範囲で入力してください。');
    }

    if (!this.isValidOptionalEffortInput(formValue.effort)) {
      validationMessages.push('工数は 0 以上の数値で入力してください。');
    }

    if (!this.isValidOptionalSortOrderInput(formValue.sortOrder)) {
      validationMessages.push('表示順は 0 以上の整数で入力してください。');
    }

    const normalizedParentTaskId = formValue.parentTaskId.trim();

    if (this.hasChildTasks(selectedTask.id) && this.normalizeTaskType(formValue.taskType) === 'milestone') {
      validationMessages.push('子タスクを持つタスクはマイルストーンへ変更できません。');
    }

    const descendantTaskIds = this.collectDescendantTaskIds(selectedTask.id);
    const availableParentTaskMap = this.buildAvailableParentTaskMapForProject(
      '',
      selectedTask.id,
      descendantTaskIds,
    );

    if (normalizedParentTaskId && !availableParentTaskMap.has(normalizedParentTaskId)) {
      validationMessages.push('親タスクには自分自身・配下タスク・マイルストーン以外の通常タスクを指定してください。');
    }

    const dependencyIds = this.parseTaskEditDependencyIds(formValue.dependencies);
    const currentTaskId = this.toOriginalTaskId(selectedTask.id);

    // 自分自身への依存は循環の起点となるため禁止します。
    if (dependencyIds.includes(currentTaskId)) {
      validationMessages.push('依存タスクに自分自身のタスク ID は指定できません。');
    }

    const availableDependencyMap = this.buildAvailableDependencyMap(selectedTask);
    const missingDependencyIds = dependencyIds.filter((dependencyId) => !availableDependencyMap.has(dependencyId));

    // 同一最上位タスクスコープ内に存在しないタスク ID は受け付けません。
    if (missingDependencyIds.length > 0) {
      validationMessages.push(`依存タスクに存在しないタスク ID が含まれています: ${missingDependencyIds.join(', ')}`);
    }

    const predecessorTaskIds = this.parseDependencyValue(selectedTask.dependencies)
      .map((dependencyId) => this.toOriginalTaskId(dependencyId));
    const conflictingDependencyIds = dependencyIds.filter((dependencyId) => predecessorTaskIds.includes(dependencyId));

    // 選択中タスクが既に依存している前提タスクを後続タスクへ設定すると、相互依存になります。
    if (conflictingDependencyIds.length > 0) {
      validationMessages.push(`依存タスクに相互依存となるタスクは指定できません: ${conflictingDependencyIds.join(', ')}`);
    }

    return validationMessages;
  }

  /**
   * 行編集で入力された依存タスク ID 群を配列へ変換します。
   *
   * @param value 入力値
   * @returns 正規化済みの依存タスク ID 配列
   */
  private parseTaskEditDependencyIds(value: string): string[] {
    return value
      .split(',')
      .map((dependencyId) => dependencyId.trim())
      .filter((dependencyId) => dependencyId.length > 0)
      .filter((dependencyId, index, dependencyIds) => dependencyIds.indexOf(dependencyId) === index);
  }

  /**
   * 工数入力が空欄または 0 以上の数値かどうかを判定します。
   *
   * @param value 入力値
   * @returns 妥当なら true
   */
  private isValidOptionalEffortInput(value: string): boolean {
    if (!value.trim()) {
      return true;
    }

    const effort = Number(value);

    return Number.isFinite(effort) && effort >= 0;
  }

  /**
   * 工数入力を内部保持用の数値へ変換します。
   *
   * @param value 入力値
   * @returns 数値化した工数、または未指定
   */
  private parseOptionalEffortInput(value: string): number | undefined {
    if (!value.trim()) {
      return undefined;
    }

    return Number(value);
  }


  /**
   * 表示順入力が空欄または 0 以上の整数かどうかを判定します。
   *
   * @param value 入力値
   * @returns 妥当なら true
   */
  private isValidOptionalSortOrderInput(value: string): boolean {
    if (!value.trim()) {
      return true;
    }

    const sortOrder = Number(value);

    return Number.isFinite(sortOrder) && Number.isInteger(sortOrder) && sortOrder >= 0;
  }

  /**
   * 表示順入力を内部保持用の数値へ変換します。
   *
   * @param value 入力値
   * @returns 数値化した表示順、または未指定
   */
  private parseOptionalSortOrderInput(value: string): number | undefined {
    if (!value.trim()) {
      return undefined;
    }

    return Number(value);
  }

  /**
   * 任意入力テキストを前後トリムし、空欄なら undefined へ変換します。
   *
   * @param value 入力値
   * @returns 正規化済み文字列
   */
  private normalizeOptionalText(value: string): string | undefined {
    const normalizedValue = value.trim();

    return normalizedValue ? normalizedValue : undefined;
  }

  /**
   * 編集対象と同じ最上位タスクスコープに属する依存タスク候補一覧を返します。
   *
   * @param targetTask 編集対象タスク
   * @returns 元タスク ID から内部タスク ID を引けるマップ
   */
  private buildAvailableDependencyMap(targetTask: GuanttScopeTask): Map<string, string> {
    const targetScopePrefix = this.getTaskScopePrefix(targetTask.id);
    const dependencyMap = new Map<string, string>();

    this.tasks().forEach((task) => {
      if (!this.isEditableTask(task) || task.id === targetTask.id) {
        return;
      }

      if (this.getTaskScopePrefix(task.id) !== targetScopePrefix) {
        return;
      }

      dependencyMap.set(this.toOriginalTaskId(task.id), task.id);
    });

    return dependencyMap;
  }

  /**
   * 行編集で入力された依存タスク ID 群を、内部保持用の依存関係文字列へ変換します。
   *
   * @param value 入力値
   * @param targetTask 編集対象タスク
   * @returns 内部保持用の依存関係文字列
   */
  private normalizeTaskEditDependencies(value: string, targetTask: GuanttScopeTask): string[] {
    const dependencyIds = this.parseTaskEditDependencyIds(value);

    if (dependencyIds.length === 0) {
      return [];
    }

    const availableDependencyMap = this.buildAvailableDependencyMap(targetTask);
    const normalizedDependencyIds = dependencyIds
      .map((dependencyId) => availableDependencyMap.get(dependencyId))
      .filter((dependencyId): dependencyId is string => !!dependencyId);

    return normalizedDependencyIds;
  }

  /**
   * 選択中タスクに対する後続タスクの選択結果を、各タスクの依存関係へ反映します。
   *
   * @param task 更新対象タスク
   * @param selectedTaskId 編集対象タスクの内部 ID
   * @param dependentTaskIds 選択された後続タスクの内部 ID 一覧
   * @returns 更新後タスク
   */
  private applyTaskDependencySelection(task: GuanttScopeTask, selectedTaskId: string, dependentTaskIds: readonly string[]): GuanttScopeTask {
    const targetScopePrefix = this.getTaskScopePrefix(selectedTaskId);

    if (this.getTaskScopePrefix(task.id) !== targetScopePrefix) {
      return task;
    }

    const currentDependencyIds = this.parseDependencyValue(task.dependencies)
      .filter((dependencyId) => dependencyId !== selectedTaskId);

    if (!dependentTaskIds.includes(task.id)) {
      return {
        ...task,
        dependencies: currentDependencyIds.length > 0 ? currentDependencyIds.join(',') : undefined,
      };
    }

    const updatedDependencyIds = [...currentDependencyIds, selectedTaskId]
      .filter((dependencyId, index, dependencyIds) => dependencyIds.indexOf(dependencyId) === index);

    return {
      ...task,
      dependencies: updatedDependencyIds.join(','),
    };
  }

  /**
   * 内部タスク ID から最上位タスクスコープ部分を取り出します。
   *
   * @param taskId 内部タスク ID
   * @returns 最上位タスクスコープ部分
   */
  private getTaskScopePrefix(taskId: string): string {
    const separatorIndex = taskId.lastIndexOf('__');

    if (separatorIndex < 0) {
      return '';
    }

    return taskId.slice(0, separatorIndex);
  }

  /**
   * 行一覧へ表示するタスク ID を返します。
   *
   * @param task 表示対象タスク
   * @returns 元タスク ID
   */
  protected getTaskDisplayId(task: GuanttScopeTask): string {
    return this.resolveUserVisibleTaskId(task);
  }

  /**
   * タスク一覧行のツールチップ文字列を返します。
   *
   * @param task 表示対象タスク
   * @returns 最上位タスク名・タスク ID・タスク名を含む説明文字列
   */
  protected getTaskRowTooltip(task: GuanttScopeTask): string {
    const taskId = this.getTaskDisplayId(task);
    const projectName = task.project?.trim() || task.section?.trim();

    if (projectName) {
      return `${projectName} / ${taskId} / ${task.name}`;
    }

    return `${taskId} / ${task.name}`;
  }

  private adjustGanttContainerHeightForHorizontalScrollbar(): void {
    const hostElement = this.ganttHost?.nativeElement;

    // 描画先がない場合は補正できません。
    if (!hostElement) {
      return;
    }

    const containerElement = hostElement.querySelector('.gantt-container');

    if (!(containerElement instanceof HTMLElement)) {
      return;
    }

    // 前回の補正済み高さをいったん外し、コンテンツ本来の高さを測定します。
    // これを行わないと、既に加算済みのスクロールバー高さを再度ベース高さとして拾ってしまい、
    // チェックボックス操作のたびに高さが増えていきます。
    containerElement.style.height = '';

    const svgElement = containerElement.querySelector('svg');
    const svgHeight = svgElement instanceof SVGGraphicsElement
      ? svgElement.getBoundingClientRect().height
      : 0;
    const contentHeight = containerElement.scrollHeight || 0;
    const sectionBodyHeight = this.resolveSectionBodyHeight();
    const baseHeight = Math.ceil(Math.max(svgHeight, contentHeight, sectionBodyHeight, 0));

    // コンテナーまたは親ビューポートで横スクロールが必要な場合のみ、その高さを加算します。
    const needsHorizontalScrollbar = (containerElement.scrollWidth - containerElement.clientWidth) > 1
      || (hostElement.scrollWidth - hostElement.clientWidth) > 1;
    const scrollbarHeight = needsHorizontalScrollbar ? this.getHorizontalScrollbarThickness() : 0;
    const safeScrollbarReserve = needsHorizontalScrollbar ? Math.max(scrollbarHeight + 4, 18) : 0;
    const adjustedHeight = `${baseHeight + safeScrollbarReserve}px`;

    hostElement.style.setProperty('--gantt-scrollbar-reserve', `${safeScrollbarReserve}px`);
    this.horizontalScrollbarReservePx.set(safeScrollbarReserve);

    // CSS 側で gantt-container に height:auto !important を与えているため、
    // ここでも !important 付きで高さを上書きしないと、空セクション追加後に
    // スクロールバーが最終行の手前へ食い込むことがあります。
    containerElement.style.setProperty('height', adjustedHeight, 'important');
    containerElement.style.setProperty('min-height', adjustedHeight, 'important');
  }

  /**
   * ブラウザーで使用される水平スクロールバーの高さを返します。
   *
   * overlay scrollbar 環境では 0 になるため、その場合は一般的な 15px をフォールバック値として使用します。
   *
   * @returns 水平スクロールバーの高さ
   */
  private getHorizontalScrollbarThickness(): number {
    const outerElement = document.createElement('div');
    outerElement.style.position = 'absolute';
    outerElement.style.visibility = 'hidden';
    outerElement.style.overflow = 'scroll';
    outerElement.style.width = '120px';
    outerElement.style.height = '120px';

    const innerElement = document.createElement('div');
    innerElement.style.width = '100%';
    innerElement.style.height = '100%';
    outerElement.appendChild(innerElement);
    document.body.appendChild(outerElement);

    const thickness = outerElement.offsetHeight - outerElement.clientHeight;
    outerElement.remove();

    return thickness > 0 ? thickness : 15;
  }

  /**
   * 実際に描画されたガントチャートの寸法を読み取り、左側セクション列へ反映します。
   */
  private syncSectionPanelLayout(): void {
    const hostElement = this.ganttHost?.nativeElement;

    // 描画先が未生成の場合でも、空セクション選択に必要な最低行高は維持します。
    if (!hostElement) {
      this.syncedSectionRowHeight.set(Math.max(this.syncedSectionRowHeight(), this.taskRowHeight));
      this.renderedSectionMetrics.set({});
      this.renderedSectionBodyHeight.set(this.projectSections().reduce((sum, section) => sum + section.heightPx, 0));
      return;
    }

    const headerElement = hostElement.querySelector('.grid-header');

    // ガントチャートのヘッダー高さを、そのまま左側ヘッダー高さへ反映します。
    if (headerElement instanceof HTMLElement && headerElement.offsetHeight > 0) {
      this.syncedSectionHeaderHeight.set(headerElement.offsetHeight);
    }

    const gridRowElements = Array.from(hostElement.querySelectorAll<SVGGraphicsElement>('.grid-row'));
    const resolvedRowHeight = this.resolveRenderedSectionRowHeight(hostElement, gridRowElements);

    // 画面上で実際に描画された行間から、左側セクション列の基準行高を補正します。
    this.syncedSectionRowHeight.set(Math.max(resolvedRowHeight || this.syncedSectionRowHeight(), this.taskRowHeight));
    this.applyRenderedSectionGroupHeights(hostElement);
  }

  /**
   * 画面上で実際に見えている grid-row の行間から、セクション列の基準行高を求めます。
   *
   * SVG の getBBox() は削除直後の再描画で想定より大きい値を返すことがあり、
   * それをそのまま使うと左側セクション列だけが過大な高さになるため、
   * ブラウザ上の実座標を優先して行間を求めます。
   *
   * @param hostElement ガントチャート描画先要素
   * @param gridRowElements 描画済み行要素一覧
   * @returns セクション列へ同期する行高
   */
  private resolveRenderedSectionRowHeight(hostElement: HTMLElement, gridRowElements: SVGGraphicsElement[]): number {
    const fallbackRowHeight = Math.max(this.syncedSectionRowHeight(), this.taskRowHeight);

    if (gridRowElements.length === 0) {
      return fallbackRowHeight;
    }

    const hostRect = hostElement.getBoundingClientRect();
    const rowTops = gridRowElements
      .map((gridRowElement) => this.resolveRenderedGridRowTop(gridRowElement, hostRect))
      .filter((top) => Number.isFinite(top));

    if (rowTops.length >= 2) {
      const firstRowGap = rowTops[1] - rowTops[0];

      if (firstRowGap > 0) {
        return Math.max(firstRowGap, fallbackRowHeight);
      }
    }

    const firstRowRect = gridRowElements[0].getBoundingClientRect();

    if (firstRowRect.height > 0) {
      return Math.max(firstRowRect.height, fallbackRowHeight);
    }

    return fallbackRowHeight;
  }

  /**
   * 実際に描画された行の位置から、各セクションの上端位置と高さを再計算します。
   *
   * セクション列を単純な縦積みで表現すると、タスク削除直後の再描画タイミングによっては
   * 一部の最上位タスクだけ高さが余分に残り、下の最上位タスクタスクが上の最上位タスク配下に見えてしまいます。
   * そのため、ここでは実際に描画された各行の top / bottom を最上位タスクごとに集計し、
   * 左側セクション列を絶対配置で重ねるための位置情報として保持します。
   *
   * @param hostElement ガントチャート描画先要素
   */
  private applyRenderedSectionGroupHeights(hostElement: HTMLElement): void {
    const gridRowElements = Array.from(hostElement.querySelectorAll<SVGGraphicsElement>('.grid-row'));
    const currentTasks = this.visibleChartTasks();
    const renderedRowCount = Math.min(gridRowElements.length, currentTasks.length);
    const fallbackRowHeight = Math.max(this.syncedSectionRowHeight(), this.taskRowHeight);

    const nextMetrics: Record<string, SectionRenderMetric> = {};
    let maxBottom = 0;

    if (renderedRowCount > 0) {
      const hostRect = hostElement.getBoundingClientRect();

      for (let index = 0; index < renderedRowCount; index += 1) {
        const task = currentTasks[index];
        const projectName = task?.project?.trim() || '最上位タスク未設定';
        const rowElement = gridRowElements[index];
        const rowTop = this.resolveRenderedGridRowTop(rowElement, hostRect);
        const rowHeight = this.resolveRenderedGridRowHeight(index, gridRowElements, hostRect, fallbackRowHeight);
        const rowBottom = rowTop + rowHeight;
        const currentMetric = nextMetrics[projectName];

        if (currentMetric) {
          nextMetrics[projectName] = {
            topPx: Math.min(currentMetric.topPx, rowTop),
            heightPx: Math.max(currentMetric.topPx + currentMetric.heightPx, rowBottom) - Math.min(currentMetric.topPx, rowTop),
          };
        } else {
          nextMetrics[projectName] = {
            topPx: rowTop,
            heightPx: rowHeight,
          };
        }

        maxBottom = Math.max(maxBottom, rowBottom);
      }
    }

    // 空セクションや描画直後の未計測状態でも最低限の表示を保つため、フォールバック位置を補います。
    let fallbackTop = 0;
    this.projectSections().forEach((section) => {
      const existingMetric = nextMetrics[section.projectName];

      if (!existingMetric) {
        nextMetrics[section.projectName] = {
          topPx: fallbackTop,
          heightPx: Math.max(section.heightPx, fallbackRowHeight),
        };
      }

      const resolvedMetric = nextMetrics[section.projectName];
      fallbackTop = resolvedMetric.topPx + resolvedMetric.heightPx;
      maxBottom = Math.max(maxBottom, fallbackTop);
    });

    this.renderedSectionMetrics.set(nextMetrics);
    this.renderedSectionBodyHeight.set(Math.max(maxBottom, fallbackRowHeight));
  }

  /**
   * 描画済み grid-row の高さを、隣接行との間隔を優先して算出します。
   *
   * @param index 行番号
   * @param gridRowElements 行要素一覧
   * @param hostRect ガント描画領域の矩形
   * @param fallbackRowHeight 既定行高
   * @returns 行高さ
   */
  private resolveRenderedGridRowHeight(
    index: number,
    gridRowElements: SVGGraphicsElement[],
    hostRect: DOMRect,
    fallbackRowHeight: number,
  ): number {
    const currentTop = this.resolveRenderedGridRowTop(gridRowElements[index], hostRect);
    const nextTop = this.resolveRenderedGridRowTop(gridRowElements[index + 1], hostRect);

    if (Number.isFinite(nextTop) && nextTop > currentTop) {
      return Math.max(nextTop - currentTop, fallbackRowHeight);
    }

    const currentRect = gridRowElements[index]?.getBoundingClientRect();

    if (currentRect && currentRect.height > 0) {
      return Math.max(currentRect.height, fallbackRowHeight);
    }

    return fallbackRowHeight;
  }

  /**
   * 描画済み grid-row の上端位置を、ガント描画領域内の相対座標で返します。
   *
   * @param gridRowElement 行要素
   * @param hostRect ガント描画領域の矩形
   * @returns 行上端の相対座標
   */
  private resolveRenderedGridRowTop(gridRowElement: SVGGraphicsElement | undefined, hostRect: DOMRect): number {
    if (!gridRowElement) {
      return 0;
    }

    // 左側セクション本体はヘッダーの下から始まるため、grid-row の Y 座標も
    // ガント全体ではなく「ヘッダーを除いた本体領域」基準へ変換します。
    // ここを補正しないと、サンプル読込直後からセクション全体がヘッダーぶん下へずれてしまいます。
    const sectionBodyOffset = this.syncedSectionHeaderHeight();
    const rowRect = gridRowElement.getBoundingClientRect();

    if (rowRect.height > 0) {
      return Math.max(rowRect.top - hostRect.top - sectionBodyOffset, 0);
    }

    const bboxY = gridRowElement.getBBox().y;

    if (Number.isFinite(bboxY)) {
      return Math.max(bboxY - sectionBodyOffset, 0);
    }

    if (gridRowElement instanceof SVGElement) {
      const rawY = Number.parseFloat(gridRowElement.getAttribute('y') ?? '0');

      if (Number.isFinite(rawY)) {
        return Math.max(rawY - sectionBodyOffset, 0);
      }
    }

    return 0;
  }

  /**
   * 入力された日付条件の妥当性を検証します。
   *
   * @returns エラーがある場合はそのメッセージ
   */
  private validateDateControls(): string {
    const startDateText = this.displayStartDate();
    const endDateText = this.displayEndDate();
    const referenceDateText = this.referenceDate();

    // 表示開始日と表示終了日は両方必須とします。
    if (!startDateText || !endDateText) {
      return '表示開始日と表示終了日を入力してください。';
    }

    // 基準日は必須とします。
    if (!referenceDateText) {
      return '基準日を入力してください。';
    }

    // 日付文字列の書式を確認します。
    if (!this.isValidDateText(startDateText) || !this.isValidDateText(endDateText) || !this.isValidDateText(referenceDateText)) {
      return '日付は YYYY-MM-DD 形式で入力してください。';
    }

    // 期間逆転は許容しません。
    if (startDateText > endDateText) {
      return '表示終了日は表示開始日以降の日付を入力してください。';
    }

    return '';
  }

  /**
   * 画面入力された表示期間をガントチャートへ適用します。
   */
  private applyVisibleDateRange(): void {
    const instance = this.ganttInstance as ExtendedGanttInstance | null;
    const visibleRange = this.buildVisibleDateRange();

    // インスタンスまたは表示期間がない場合は何もしません。
    if (!instance || !visibleRange) {
      return;
    }

    // Frappe Gantt の内部開始日・終了日を直接置き換えます。
    instance.gantt_start = visibleRange.start;
    instance.gantt_end = visibleRange.end;
    instance.setup_date_values?.();
    instance.render?.();

    // 画面上の左端は常に入力された表示開始日に合わせます。
    this.scrollChartToDate(this.displayStartDate());
  }

  /**
   * 指定した日付が、左側セクション列の直後から見えるようにスクロール位置を補正します。
   *
   * @param dateText スクロール先の日付文字列
   */
  private scrollChartToDate(dateText: string): void {
    const hostElement = this.ganttHost?.nativeElement;
    const instance = this.ganttInstance as ExtendedGanttInstance | null;

    // 必要な情報が揃わない場合は補正できません。
    if (!hostElement || !instance || !dateText || !this.isValidDateText(dateText)) {
      return;
    }

    const viewportElement = this.getGanttHorizontalScrollViewport();

    // 現在のレイアウトでは、ガント表示領域そのものを横スクロールのビューポートとして扱います。
    if (!(viewportElement instanceof HTMLElement)) {
      return;
    }

    const targetDate = this.atStartOfDay(this.parseDate(dateText));
    const renderedRange = this.buildVisibleDateRange();

    if (!renderedRange) {
      return;
    }

    const rangeStart = this.getRenderedRangeStart(renderedRange);
    const targetLeft = this.calculateScrollLeftForDate(instance, rangeStart, targetDate);
    const maxScrollLeft = Math.max(viewportElement.scrollWidth - viewportElement.clientWidth, 0);
    const normalizedLeft = Math.min(Math.max(targetLeft, 0), maxScrollLeft);

    viewportElement.scrollTo({
      left: normalizedLeft,
      behavior: 'auto',
    });
  }

  /**
   * 現在の画面構成で、横スクロールを担当するビューポート要素を返します。
   *
   * @returns 横スクロール用の要素
   */
  private getGanttHorizontalScrollViewport(): HTMLElement | null {
    const hostElement = this.ganttHost?.nativeElement;

    if (!hostElement) {
      return null;
    }

    return hostElement;
  }

  /**
   * 指定日付を左端へ合わせるためのスクロール位置を算出します。
   *
   * @param instance ガントインスタンス
   * @param rangeStart 実際に描画されている開始日
   * @param targetDate 表示したい日付
   * @returns スクロール位置
   */
  private calculateScrollLeftForDate(instance: ExtendedGanttInstance, rangeStart: Date, targetDate: Date): number {
    const unit = instance.config?.unit;
    const step = instance.config?.step ?? 1;
    const columnWidth = instance.config?.column_width ?? this.getColumnWidthByViewMode(this.currentViewMode());

    // 内部設定が取得できない場合は日単位計算へフォールバックします。
    if (!unit) {
      return this.diffInDays(rangeStart, targetDate) * this.dayColumnWidth;
    }

    switch (unit) {
      case 'day':
      case 'days':
      case 'd':
        return (this.diffInDays(rangeStart, targetDate) / step) * columnWidth;
      case 'month':
      case 'months':
      case 'm':
        return (this.diffInMonths(rangeStart, targetDate) / step) * columnWidth;
      case 'year':
      case 'years':
      case 'y':
        return ((targetDate.getFullYear() - rangeStart.getFullYear()) / step) * columnWidth;
      default:
        return this.diffInDays(rangeStart, targetDate) * this.dayColumnWidth;
    }
  }

  /**
   * 現在の設定に応じて、基準日マーカーとイナズマ線の表示状態を更新します。
   */
  private updateReferenceDateMarker(): void {
    const hostElement = this.ganttHost?.nativeElement;

    // 描画先が存在しない場合は何もしません。
    if (!hostElement) {
      return;
    }

    const containerElement = hostElement.querySelector('.gantt-container');

    // マーカー描画先が見つからない場合は更新できません。
    if (!(containerElement instanceof HTMLElement)) {
      return;
    }

    this.clearReferenceDateMarker(containerElement);

    // どちらも非表示であれば削除だけ行って終了します。
    if (!this.showReferenceDateMarker() && !this.showProgressLine()) {
      return;
    }

    this.renderReferenceDateMarker();
    this.renderProgressLine();
  }

  /**
   * 青線で表す基準日マーカーを DOM 上へ描画します。
   */
  private renderReferenceDateMarker(): void {
    const hostElement = this.ganttHost?.nativeElement;
    const visibleRange = this.buildVisibleDateRange();
    const referenceDateText = this.referenceDate();
    const instance = this.ganttInstance as ExtendedGanttInstance | null;

    // 基準日表示が無効、または描画に必要な要素が揃っていない場合は何もしません。
    if (!this.showReferenceDateMarker() || !hostElement || !visibleRange || !referenceDateText || !this.isValidDateText(referenceDateText) || !instance) {
      return;
    }

    const containerElement = hostElement.querySelector('.gantt-container');

    // Frappe Gantt のコンテナーが未生成なら描画できません。
    if (!(containerElement instanceof HTMLElement)) {
      return;
    }

    // 既存マーカーがあれば消してから再描画します。
    this.clearReferenceDateMarker(containerElement);

    const markerLeft = this.calculateReferenceMarkerLeft(instance, this.parseDate(referenceDateText));
    const sourceSvgElement = containerElement.querySelector('svg');
    const contentWidth = Math.max(
      containerElement.scrollWidth,
      containerElement.offsetWidth,
      sourceSvgElement instanceof SVGSVGElement ? this.getSvgRenderedWidth(sourceSvgElement, sourceSvgElement) : 0,
    );

    // 表示範囲外の基準日はマーカーを描画しません。
    if (markerLeft < 0 || markerLeft > contentWidth) {
      return;
    }

    // 基準日線は、水平スクロールバー領域を含めず SVG の描画高さに合わせます。
    // gantt-container の高さにはスクロールバー分を加算しているため、
    // そのまま offsetHeight / scrollHeight を使うと 15px 前後長くなり、縦方向のはみ出しを招きます。
    const lineTop = 0;
    const lineHeight = Math.max(
      sourceSvgElement instanceof SVGSVGElement ? this.getSvgRenderedHeight(sourceSvgElement, sourceSvgElement) : 0,
      1,
    );

    // 本体側の基準日線を追加します。
    const lineElement = document.createElement('div');
    lineElement.className = 'reference-highlight';
    lineElement.style.position = 'absolute';
    lineElement.style.left = `${markerLeft}px`;
    lineElement.style.top = `${lineTop}px`;
    lineElement.style.height = `${lineHeight}px`;
    lineElement.style.width = '2px';
    lineElement.style.background = '#2563eb';
    lineElement.style.transform = 'translateX(-50%)';
    lineElement.style.pointerEvents = 'none';
    lineElement.style.zIndex = '40';
    containerElement.style.position = 'relative';
    containerElement.appendChild(lineElement);
  }




  /**
   * 進捗率から算出したイナズマ線を DOM 上へ描画します。
   *
   * 各タスクの開始日・終了日・進捗率から、その時点の進捗位置を算出し、
   * 行の中心点同士を折れ線で結びます。基準日縦線と見比べることで、
   * 前倒し / 遅延の傾向を視覚的に確認できます。
   */
  private renderProgressLine(): void {
    const hostElement = this.ganttHost?.nativeElement;
    const instance = this.ganttInstance as ExtendedGanttInstance | null;

    // イナズマ線表示が無効、または描画に必要な要素が揃わない場合は何もしません。
    if (!this.showProgressLine() || !hostElement || !instance) {
      return;
    }

    const containerElement = hostElement.querySelector('.gantt-container');
    const sourceSvgElement = containerElement?.querySelector('svg');

    if (!(containerElement instanceof HTMLElement) || !(sourceSvgElement instanceof SVGSVGElement)) {
      return;
    }

    const chartHeight = Math.max(this.getSvgRenderedHeight(sourceSvgElement, sourceSvgElement), 1);
    const chartWidth = Math.max(
      containerElement.scrollWidth,
      containerElement.offsetWidth,
      this.getSvgRenderedWidth(sourceSvgElement, sourceSvgElement),
      1,
    );
    const progressLineSegments = this.buildProgressLineSegments(instance, chartWidth);

    // 線として見える最小点数に満たない場合は描画しません。
    if (progressLineSegments.length === 0) {
      return;
    }

    const overlaySvgElement = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
    overlaySvgElement.classList.add('progress-line-overlay');
    overlaySvgElement.setAttribute('width', `${chartWidth}`);
    overlaySvgElement.setAttribute('height', `${chartHeight}`);
    overlaySvgElement.setAttribute('viewBox', `0 0 ${chartWidth} ${chartHeight}`);
    overlaySvgElement.style.position = 'absolute';
    overlaySvgElement.style.left = '0';
    overlaySvgElement.style.top = '0';
    overlaySvgElement.style.width = `${chartWidth}px`;
    overlaySvgElement.style.height = `${chartHeight}px`;
    overlaySvgElement.style.pointerEvents = 'none';
    overlaySvgElement.style.overflow = 'visible';
    // 基準日線より前面に重ねるため、基準日線より大きい z-index を設定します。
    overlaySvgElement.style.zIndex = '41';

    progressLineSegments.forEach((segmentPoints) => {
      const pointsAttribute = segmentPoints.map((point) => `${point.x},${point.y}`).join(' ');
      const lineElement = document.createElementNS('http://www.w3.org/2000/svg', 'polyline');
      lineElement.setAttribute('points', pointsAttribute);
      this.applyProgressLinePolylineStyle(lineElement, 'main');
      overlaySvgElement.appendChild(lineElement);
    });

    containerElement.style.position = 'relative';
    containerElement.appendChild(overlaySvgElement);
  }

  /**
   * イナズマ線のポリラインへ描画スタイルを適用します。
   *
   * @param element 対象ポリライン
   * @param styleType 線種別
   */
  private applyProgressLinePolylineStyle(element: SVGPolylineElement, styleType: 'main'): void {
    // Angular のコンポーネント CSS は動的生成した SVG 要素へ属性スコープが付かないため、
    // 線色や fill はここで直接指定します。
    element.setAttribute('fill', 'none');
    element.setAttribute('stroke-linejoin', 'round');
    element.setAttribute('stroke-linecap', 'round');
    element.setAttribute('stroke', '#dc2626');
    element.setAttribute('stroke-width', '3');
  }

  /**
   * イナズマ線の頂点座標を、表示中タスク全体を通した折れ線配列として作成します。
   *
   * このアプリでは、ユーザー要件に合わせて、各タスク行に置く点を次のルールで決めます。
   *
   * - 完了済みタスク: 基準日線上へ点を置く
   * - 未完了タスク: バー上の進捗位置へ点を置く
   *
   * そのうえで、同一セクション内の点を上から順に結ぶことで、
   * 「どこまで完了済みで、どこから未完了タスクの進捗位置へ移るか」を読み取れる
   * イナズマ線として描画します。
   *
   * @param instance ガントチャートインスタンス
   * @param chartWidth 描画領域の幅
   * @returns 表示中タスク全体の座標配列
   */
  private buildProgressLineSegments(instance: ExtendedGanttInstance, chartWidth: number): Array<Array<{ x: number; y: number }>> {
    const hostElement = this.ganttHost?.nativeElement;
    const currentTasks = this.visibleChartTasks();
    const referenceDateText = this.referenceDate();

    if (!hostElement || currentTasks.length === 0 || !referenceDateText || !this.isValidDateText(referenceDateText)) {
      return [];
    }

    const referenceDate = this.atStartOfDay(this.parseDate(referenceDateText));
    const referenceX = this.calculateReferenceMarkerLeft(instance, referenceDate);

    // 基準日が表示範囲外にある場合は、イナズマ線も描画しません。
    if (referenceX < 0 || referenceX > chartWidth) {
      return [];
    }

    const barWrapperElements = Array.from(hostElement.querySelectorAll('.bar-wrapper')) as SVGGElement[];
    const progressPoints: Array<{ x: number; y: number }> = [];

    barWrapperElements.forEach((barWrapperElement, index) => {
      const task = this.resolveTaskFromBarWrapper(barWrapperElement, index, currentTasks);

      if (!task || !this.isEditableTask(task) || !this.shouldIncludeTaskInProgressLine(task, referenceDate)) {
        return;
      }

      const barElement = barWrapperElement.querySelector<SVGGraphicsElement>('.bar');

      if (!(barElement instanceof SVGGraphicsElement)) {
        return;
      }

      const box = barElement.getBBox();

      if (box.width <= 0 || box.height <= 0) {
        return;
      }

      const pointX = this.calculateProgressLinePointX(box, task, referenceX, chartWidth);
      const centerY = box.y + (box.height / 2);
      progressPoints.push({ x: pointX, y: centerY });
    });

    return progressPoints.length >= 2
      ? [progressPoints.map((point) => ({ ...point }))]
      : [];
  }

  /**
   * 基準日時点で、そのタスクをイナズマ線へ含めるべきか判定します。
   *
   * このアプリでは、イナズマ線の対象タスクは原則としてすべて含めます。
   *
   * ユーザー要件では、
   * - 完了済みタスクは基準日線上へ点を置く
   * - 基準日より未来で未着手のタスクも基準日線上へ点を置く
   * - それ以外は進捗率位置へ点を置く
   * という扱いのため、描画対象から除外せず順番に線を結びます。
   *
   * @param task 判定対象タスク
   * @param referenceDate 基準日
   * @returns 含める場合は true
   */
  private shouldIncludeTaskInProgressLine(task: GuanttScopeTask, referenceDate: Date): boolean {
    void referenceDate;

    return this.isEditableTask(task) && !this.isRootTask(task);
  }

  /**
   * イナズマ線用の点の X 座標を求めます。
   *
   * ユーザー要件に合わせて、次のルールで座標を決めます。
   *
   * - 完了済みタスク: 基準日線上へ点を置く
   * - 基準日より未来で未着手のタスク: 基準日線上へ点を置く
   * - それ以外: バー上の進捗率位置を採用する
   *
   * これにより、例えば「てすと1 の進捗位置から、未来未着手の てすと2 の基準日位置へ結ぶ」
   * という線形状を表現できます。
   *
   * @param box バーの描画矩形
   * @param task 対象タスク
   * @param referenceX 基準日線の X 座標
   * @param chartWidth 描画領域の幅
   * @returns イナズマ線用の X 座標
   */
  private calculateProgressLinePointX(
    box: DOMRect,
    task: GuanttScopeTask,
    referenceX: number,
    chartWidth: number,
  ): number {
    const normalizedProgress = this.clampNumber(task.progress ?? 0, 0, 100);
    const startDate = this.atStartOfDay(this.parseDate(task.start));
    const referenceDate = this.atStartOfDay(this.parseDate(this.referenceDate()));

    if (normalizedProgress >= 100) {
      return this.clampNumber(referenceX, 0, chartWidth);
    }

    if (startDate > referenceDate && normalizedProgress <= 0) {
      return this.clampNumber(referenceX, 0, chartWidth);
    }

    return this.calculateTaskProgressX(box, task, chartWidth);
  }

  /**
   * 実際に描画されたバー座標から、進捗率に対応する X 座標を算出します。
   *
   * 日付差分から再計算するのではなく、画面上に描かれたバーの幅を基準に求めることで、
   * 表示粒度や日時計算差分によるズレを避けます。
   *
   * @param box バーの描画矩形
   * @param task 対象タスク
   * @param chartWidth 描画領域の幅
   * @returns 進捗点の X 座標
   */
  private calculateTaskProgressX(box: DOMRect, task: GuanttScopeTask, chartWidth: number): number {
    const normalizedProgress = this.clampNumber(task.progress ?? 0, 0, 100);
    const progressRatio = normalizedProgress / 100;

    return this.clampNumber(box.x + (box.width * progressRatio), 0, chartWidth);
  }

  /**
   * 数値を指定範囲へ丸め込みます。
   *
   * @param value 元の値
   * @param min 最小値
   * @param max 最大値
   * @returns 丸め込み後の値
   */
  private clampNumber(value: number, min: number, max: number): number {
    return Math.min(Math.max(value, min), max);
  }
  /**
   * Frappe Gantt が自動描画する本日ハイライトを削除します。
   */
  private clearBuiltInCurrentDateHighlight(): void {
    const hostElement = this.ganttHost?.nativeElement;

    // 描画先が存在しない場合は何もしません。
    if (!hostElement) {
      return;
    }

    // 本日線と本日マーカー要素を削除します。
    hostElement.querySelectorAll('.current-highlight, .current-ball-highlight').forEach((element) => {
      element.remove();
    });

    // 日付セルへ付与された本日ハイライト用クラスも取り除きます。
    hostElement.querySelectorAll('.current-date-highlight').forEach((element) => {
      element.classList.remove('current-date-highlight');
    });
  }

  /**
   * 既存の基準日マーカー要素を削除します。
   *
   * @param containerElement ガント全体コンテナー
   * @param headerElement ヘッダー要素
   */
  private clearReferenceDateMarker(containerElement: HTMLElement): void {
    containerElement.querySelector('.reference-highlight')?.remove();
    containerElement.querySelector('.progress-line-overlay')?.remove();
  }

  /**
   * Frappe Gantt 本体と同じ計算式で、基準日マーカーの left 座標を算出します。
   *
   * @param instance ガントチャートインスタンス
   * @param markerDate 基準日
   * @returns コンテナー左端からのピクセル位置
   */
  private calculateReferenceMarkerLeft(instance: ExtendedGanttInstance, markerDate: Date): number {
    const visibleRange = this.buildVisibleDateRange();
    const renderedRangeStart = this.getRenderedRangeStart(visibleRange ?? {
      start: this.atStartOfDay(markerDate),
      end: this.atStartOfDay(this.addDays(markerDate, 1)),
    });
    const unit = instance.config?.unit;
    const step = instance.config?.step ?? 1;
    const columnWidth = instance.config?.column_width ?? this.getColumnWidthByViewMode(this.currentViewMode());

    // ライブラリ内部設定が取得できない場合は、既存の表示粒度別計算へフォールバックします。
    if (!unit) {
      return this.calculateMarkerXPosition(renderedRangeStart, markerDate, this.currentViewMode());
    }

    // Frappe Gantt の highlight_current / set_scroll_position と同じ考え方で left を算出します。
    switch (unit) {
      case 'day':
      case 'days':
      case 'd':
        return ((this.diffInDays(renderedRangeStart, markerDate) + 0.5) / step) * columnWidth;
      case 'month':
      case 'months':
      case 'm':
        return ((this.diffInMonths(renderedRangeStart, markerDate) + 0.5) / step) * columnWidth;
      case 'year':
      case 'years':
      case 'y':
        return (((markerDate.getFullYear() - renderedRangeStart.getFullYear()) + 0.5) / step) * columnWidth;
      default:
        return this.calculateMarkerXPosition(renderedRangeStart, markerDate, this.currentViewMode());
    }
  }

  /**
   * 現在の入力値と表示粒度から、画面へ適用する表示期間を算出します。
   *
   * @returns 表示開始日と表示終了日
   */
  private buildVisibleDateRange(): VisibleDateRange | null {
    const startDateText = this.displayStartDate();
    const endDateText = this.displayEndDate();

    // 日付入力が不足している場合は表示期間を確定できません。
    if (!startDateText || !endDateText || !this.isValidDateText(startDateText) || !this.isValidDateText(endDateText)) {
      return null;
    }

    const startDate = this.atStartOfDay(this.parseDate(startDateText));
    const endDate = this.atStartOfDay(this.addDays(this.parseDate(endDateText), 1));

    // 2 週間表示では、週初め起点の 14 日ブロックへ揃えて表示期間を使用します。
    if (this.currentViewMode() === 'TwoWeek') {
      const normalizedStartDate = this.startOfWeek(startDate);
      const spanDays = Math.max(14, Math.ceil(this.diffInDays(normalizedStartDate, endDate) / 14) * 14);

      return {
        start: normalizedStartDate,
        end: this.addDays(normalizedStartDate, spanDays),
      };
    }

    // 四半期表示では、起点月に合わせて四半期境界へ丸めた表示期間を使用します。
    if (this.currentViewMode() === 'Quarter') {
      return {
        start: this.startOfQuarter(startDate),
        end: this.addMonths(this.startOfQuarter(endDate), 3),
      };
    }

    return {
      start: startDate,
      end: endDate,
    };
  }

  /**
   * ヘッダー表示用に日付を文字列化します。
   *
   * @param value 対象日付
   * @param options 書式オプション
   * @returns 表示文字列
   */
  private formatHeaderDate(value: Date, options: Intl.DateTimeFormatOptions): string {
    return new Intl.DateTimeFormat('ja-JP', {
      timeZone: 'Asia/Tokyo',
      ...options,
    }).format(value);
  }

  /**
   * 実際に描画されているチャートの表示開始日を返します。
   *
   * @param fallbackRange 入力値から算出した表示期間
   * @returns マーカー計算に利用する表示開始日
   */
  private getRenderedRangeStart(fallbackRange: VisibleDateRange): Date {
    const instance = this.ganttInstance as ExtendedGanttInstance | null;
    const renderedStart = instance?.gantt_start;

    // ライブラリ側で補正後の開始日が取得できる場合はそちらを優先します。
    if (renderedStart instanceof Date && !Number.isNaN(renderedStart.getTime())) {
      return renderedStart;
    }

    return fallbackRange.start;
  }

  /**
   * 文字列の日付をローカル Date へ変換します。
   *
   * @param value YYYY-MM-DD 形式の日付文字列
   * @returns 変換後の日付
   */
  private parseDate(value: string): Date {
    const [yearText, monthText, dayText] = value.split('-');
    const year = Number(yearText);
    const month = Number(monthText);
    const day = Number(dayText);

    return new Date(year, month - 1, day);
  }

  /**
   * 文字列が YYYY-MM-DD 形式の妥当な日付かどうかを判定します。
   *
   * @param value 判定対象文字列
   * @returns 妥当な日付なら true
   */
  private isValidDateText(value: string): boolean {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(value)) {
      return false;
    }

    const date = this.parseDate(value);

    return !Number.isNaN(date.getTime()) && this.toDateText(date) === value;
  }

  /**
   * 日付を YYYY-MM-DD 文字列へ変換します。
   *
   * @param value 対象日付
   * @returns 日付文字列
   */
  private toDateText(value: Date): string {
    const year = value.getFullYear();
    const month = `${value.getMonth() + 1}`.padStart(2, '0');
    const day = `${value.getDate()}`.padStart(2, '0');

    return `${year}-${month}-${day}`;
  }

  /**
   * 現在の JST 日付を YYYY-MM-DD 文字列で返します。
   *
   * @returns JST の現在日付文字列
   */
  private getCurrentJstDateString(): string {
    const formatter = new Intl.DateTimeFormat('en-CA', {
      timeZone: 'Asia/Tokyo',
      year: 'numeric',
      month: '2-digit',
      day: '2-digit',
    });
    const parts = formatter.formatToParts(new Date());
    const year = parts.find((part) => part.type === 'year')?.value ?? '1970';
    const month = parts.find((part) => part.type === 'month')?.value ?? '01';
    const day = parts.find((part) => part.type === 'day')?.value ?? '01';

    return `${year}-${month}-${day}`;
  }

  /**
   * タスク一覧から既定の表示開始日・終了日を算出します。
   *
   * @param tasks タスク一覧
   * @returns 開始日と終了日
   */
  private getDefaultTaskRange(tasks: GuanttScopeTask[]): { start: string; end: string } {
    const targetTasks = tasks.filter((task) => !this.isSectionPlaceholderTask(task));

    if (targetTasks.length === 0) {
      const today = this.getCurrentJstDateString();

      return {
        start: today,
        end: today,
      };
    }

    const sortedByStart = [...targetTasks].sort((left, right) => left.start.localeCompare(right.start));
    const sortedByEnd = [...targetTasks].sort((left, right) => left.end.localeCompare(right.end));

    return {
      start: sortedByStart[0].start,
      end: sortedByEnd[sortedByEnd.length - 1].end,
    };
  }

  /**
   * 指定日付を月曜始まりの週初へ丸めます。
   *
   * @param value 基準日
   * @returns 週初日
   */
  private startOfWeek(value: Date): Date {
    const date = new Date(value);
    const day = date.getDay();
    const diff = (day - this.weekStartsOn + 7) % 7;

    date.setDate(date.getDate() - diff);
    date.setHours(0, 0, 0, 0);

    return date;
  }

  /**
   * 指定日付の月初を返します。
   *
   * @param value 基準日
   * @returns 月初日
   */
  private startOfMonth(value: Date): Date {
    return new Date(value.getFullYear(), value.getMonth(), 1);
  }

  /**
   * 指定日付の四半期初日を返します。
   *
   * @param value 基準日
   * @returns 四半期初日
   */
  private startOfQuarter(value: Date): Date {
    const startMonthIndex = this.getQuarterStartMonthIndex();
    const fiscalYear = this.getQuarterFiscalYear(value);
    const monthOffset = (value.getMonth() - startMonthIndex + 12) % 12;
    const quarterOffset = Math.floor(monthOffset / 3) * 3;

    return new Date(fiscalYear, startMonthIndex + quarterOffset, 1);
  }

  /**
   * 指定日付が属する四半期ラベルを返します。
   *
   * @param value 基準日
   * @returns 画面表示用の四半期ラベル
   */
  private formatQuarterLabel(value: Date): string {
    return `Q${this.getQuarterNumber(value)}`;
  }

  /**
   * 四半期表示で使用する起点月を 0 始まりの月番号で返します。
   *
   * @returns 0 始まりの起点月
   */
  private getQuarterStartMonthIndex(): number {
    return this.quarterStartMonth() - 1;
  }

  /**
   * 指定日付が属する会計年度の開始年を返します。
   *
   * @param value 基準日
   * @returns 会計年度の開始年
   */
  private getQuarterFiscalYear(value: Date): number {
    const startMonthIndex = this.getQuarterStartMonthIndex();
    return value.getMonth() >= startMonthIndex ? value.getFullYear() : value.getFullYear() - 1;
  }

  /**
   * 指定日付が属する四半期番号を返します。
   *
   * @param value 基準日
   * @returns Q1〜Q4 の番号
   */
  private getQuarterNumber(value: Date): number {
    const startMonthIndex = this.getQuarterStartMonthIndex();
    const monthOffset = (value.getMonth() - startMonthIndex + 12) % 12;

    return Math.floor(monthOffset / 3) + 1;
  }

  /**
   * 指定日付が属する四半期ヘッダー上段の年ラベルを返します。
   *
   * @param value 基準日
   * @returns 画面表示用の年ラベル
   */
  private formatQuarterFiscalYearLabel(value: Date): string {
    const fiscalYear = this.getQuarterFiscalYear(value);

    if (this.quarterStartMonth() === 1) {
      return `${fiscalYear}`;
    }

    return `${fiscalYear}年度`;
  }

  /**
   * 指定日付の年初を返します。
   *
   * @param value 基準日
   * @returns 年初日
   */
  private startOfYear(value: Date): Date {
    return new Date(value.getFullYear(), 0, 1);
  }

  /**
   * 指定日付を 00:00:00 に揃えます。
   *
   * @param value 基準日
   * @returns 時刻切り捨て済みの日付
   */
  private atStartOfDay(value: Date): Date {
    const date = new Date(value);
    date.setHours(0, 0, 0, 0);
    return date;
  }

  /**
   * 日付へ日数を加算した新しい Date を返します。
   *
   * @param value 基準日
   * @param days 加算日数
   * @returns 加算後の日付
   */
  private addDays(value: Date, days: number): Date {
    const date = new Date(value);
    date.setDate(date.getDate() + days);
    return date;
  }

  /**
   * 日付へ月数を加算した新しい Date を返します。
   *
   * @param value 基準日
   * @param months 加算月数
   * @returns 加算後の日付
   */
  private addMonths(value: Date, months: number): Date {
    return new Date(value.getFullYear(), value.getMonth() + months, 1);
  }

  /**
   * 2 つの日付の差分日数を返します。
   *
   * @param left 基準日
   * @param right 比較日
   * @returns 差分日数
   */
  private diffInDays(left: Date, right: Date): number {
    const millisecondsPerDay = 24 * 60 * 60 * 1000;
    return (right.getTime() - left.getTime()) / millisecondsPerDay;
  }

  /**
   * 2 つの日付の差分月数を返します。
   *
   * @param left 基準日
   * @param right 比較日
   * @returns 差分月数
   */
  private diffInMonths(left: Date, right: Date): number {
    return (right.getFullYear() - left.getFullYear()) * 12 + (right.getMonth() - left.getMonth());
  }

  /**
   * 指定年月の日数を返します。
   *
   * @param value 基準日
   * @returns その月の日数
   */
  private getDaysInMonth(value: Date): number {
    return new Date(value.getFullYear(), value.getMonth() + 1, 0).getDate();
  }

  /**
   * 指定年の日数を返します。
   *
   * @param value 基準日
   * @returns その年の日数
   */
  private getDaysInYear(value: Date): number {
    const start = new Date(value.getFullYear(), 0, 1);
    const end = new Date(value.getFullYear() + 1, 0, 1);
    return this.diffInDays(start, end);
  }

  /**
   * 指定日付が年初から何日目かを返します。
   *
   * @param value 基準日
   * @returns 0 始まりの日数オフセット
   */
  private getDayOfYearOffset(value: Date): number {
    return this.diffInDays(new Date(value.getFullYear(), 0, 1), value);
  }

  /**
   * 表示粒度に応じた列幅を返します。
   *
   * @param viewMode 表示粒度
   * @returns 列幅
   */
  private getColumnWidthByViewMode(viewMode: GanttViewMode): number {
    switch (viewMode) {
      case 'Day':
        return this.dayColumnWidth;
      case 'Week':
        return this.weekColumnWidth;
      case 'TwoWeek':
        return this.twoWeekColumnWidth;
      case 'Month':
        return this.monthColumnWidth;
      case 'Quarter':
        return this.quarterColumnWidth;
      case 'Year':
        return this.yearColumnWidth;
      default:
        return this.dayColumnWidth;
    }
  }

  /**
   * 表示開始日から見た基準日マーカーの X 座標を計算します。
   *
   * @param rangeStart 表示開始日
   * @param markerDate 基準日
   * @param viewMode 表示粒度
   * @returns SVG 上の X 座標
   */
  private calculateMarkerXPosition(rangeStart: Date, markerDate: Date, viewMode: GanttViewMode): number {
    switch (viewMode) {
      case 'Day':
        return (this.diffInDays(rangeStart, markerDate) + 0.5) * this.dayColumnWidth;
      case 'Week':
        return ((this.diffInDays(rangeStart, markerDate) + 0.5) / 7) * this.weekColumnWidth;
      case 'TwoWeek':
        return ((this.diffInDays(rangeStart, markerDate) + 0.5) / 14) * this.twoWeekColumnWidth;
      case 'Month': {
        const monthStart = this.startOfMonth(rangeStart);
        const markerMonthStart = this.startOfMonth(markerDate);
        const wholeMonths = this.diffInMonths(monthStart, markerMonthStart);
        const dayOffset = (markerDate.getDate() - 0.5) / this.getDaysInMonth(markerDate);
        return (wholeMonths + dayOffset) * this.monthColumnWidth;
      }
      case 'Quarter': {
        const quarterStart = this.startOfQuarter(rangeStart);
        const markerQuarterStart = this.startOfQuarter(markerDate);
        const wholeQuarters = this.diffInMonths(quarterStart, markerQuarterStart) / 3;
        const monthOffsetInQuarter = markerDate.getMonth() - markerQuarterStart.getMonth();
        const monthRatio = monthOffsetInQuarter / 3;
        const dayRatio = ((markerDate.getDate() - 0.5) / this.getDaysInMonth(markerDate)) / 3;
        return (wholeQuarters + monthRatio + dayRatio) * this.quarterColumnWidth;
      }
      case 'Year': {
        const yearStart = this.startOfYear(rangeStart);
        const wholeYears = markerDate.getFullYear() - yearStart.getFullYear();
        const dayOffset = (this.getDayOfYearOffset(markerDate) + 0.5) / this.getDaysInYear(markerDate);
        return (wholeYears + dayOffset) * this.yearColumnWidth;
      }
      default:
        return (this.diffInDays(rangeStart, markerDate) + 0.5) * this.dayColumnWidth;
    }
  }

  /**
   * 画面上のガントチャートを消去します。
   */
  private clearGantt(): void {
    const hostElement = this.ganttHost?.nativeElement;

    // 描画先がある場合のみ DOM をクリアします。
    if (hostElement) {
      this.clearElementChildren(hostElement);
    }

    // インスタンス参照も破棄します。
    this.ganttInstance = null;
    this.selectedTaskId.set(null);
    this.selectedSectionName.set(null);
    this.hideBuiltInGanttPopup();
    this.taskEditDrawerOpen.set(false);
    this.taskEditErrorMessages.set([]);
    this.taskAddDrawerOpen.set(false);
    this.taskAddErrorMessages.set([]);
    this.sectionAddDrawerOpen.set(false);
    this.sectionAddErrorMessages.set([]);
    this.sectionEditDrawerOpen.set(false);
    this.sectionEditErrorMessages.set([]);
  }
}
