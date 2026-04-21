import { TestBed } from '@angular/core/testing';
import { beforeEach, describe, expect, it, vi } from 'vitest';

import { AppComponent } from './app.component';

/**
 * AppComponent の非表示ロジックに関する単体テストです。
 *
 * SVG 描画や見た目そのものは対象外とし、
 * 表示プリセットや画面状態の制御ロジックを確認します。
 */
describe('AppComponent', () => {
  /**
   * テスト対象コンポーネントを生成します。
   *
   * @returns 生成したコンポーネントインスタンス
   */
  const createComponent = (): AppComponent & Record<string, any> => {
    const fixture = TestBed.createComponent(AppComponent);
    return fixture.componentInstance as AppComponent & Record<string, any>;
  };

  beforeEach(async () => {
    await TestBed.configureTestingModule({
      imports: [AppComponent],
    }).compileComponents();
  });

  /**
   * 組み込みプリセットの初期状態を確認します。
   */
  it('組み込みの表示プリセットとしてすべて表示と階層で絞り込みを生成できる', () => {
    const component = createComponent();

    const presets = component['createBuiltInViewPresetDefinitions']();

    expect(presets).toHaveLength(2);
    expect(presets[0]).toMatchObject({
      id: 'builtin-management',
      name: 'すべて表示',
      settings: {
        mode: 'management',
        viewMode: 'Day',
      },
    });
    expect(presets[1]).toMatchObject({
      id: 'builtin-customer',
      name: '階層で絞り込み',
      settings: {
        mode: 'customer',
        viewMode: 'Day',
      },
    });
  });

  it('Excel シート選択時にタスク用と表示プリセット用らしい名前のシートを既定選択できる', () => {
    const component = createComponent();
    const taskSheetName = component['guessDefaultTaskSheetName'](['概要', 'タスク一覧', '表示プリセット']);
    const viewPresetSheetName = component['guessDefaultViewPresetSheetName'](['概要', 'タスク一覧', '表示プリセット'], taskSheetName);

    expect(taskSheetName).toBe('タスク一覧');
    expect(viewPresetSheetName).toBe('表示プリセット');
  });


  /**
   * 不正な JSON 文字列の検証を確認します。
   */
  it('表示プリセット JSON の構文が不正な場合はエラーにする', () => {
    const component = createComponent();

    expect(() => component['normalizeViewPresetFileDefinition']('{invalid json')).toThrowError(
      '表示プリセット JSON の形式が不正です。',
    );
  });

  /**
   * ルート型の検証を確認します。
   */
  it('表示プリセット JSON のルートがオブジェクトでない場合はエラーにする', () => {
    const component = createComponent();

    expect(() => component['normalizeViewPresetFileDefinition']('[]')).toThrowError(
      '表示プリセット JSON のルートはオブジェクトである必要があります。',
    );
  });

  /**
   * 有効なプリセットが 1 件もない場合の扱いを確認します。
   */
  it('有効な表示プリセットが 1 件もない場合はエラーにする', () => {
    const component = createComponent();
    const jsonText = JSON.stringify({
      schemaVersion: 1,
      presets: [
        { id: 'broken-1', name: '破損1' },
        123,
      ],
    });

    expect(() => component['normalizeViewPresetFileDefinition'](jsonText)).toThrowError(
      '有効な表示プリセットが 1 件も含まれていません。',
    );
  });

  /**
   * 表示プリセット JSON 正規化時の補完処理を確認します。
   */
  it('表示プリセット JSON を正規化し、名前補完・ID重複回避・既定値補完を行う', () => {
    const component = createComponent();
    const defaultSettings = component['createDefaultViewPresetSettings']();
    const jsonText = JSON.stringify({
      schemaVersion: 2,
      defaultPresetId: 'missing-id',
      presets: [
        {
          id: 'same-id',
          name: '',
          settings: {
            mode: 'broken',
            viewMode: 'Broken',
            showDetailPanel: 'true',
            customerTaskLevel: -1,
            quarterStartMonth: 99,
            baseDate: '2026/04/01',
          },
        },
        {
          id: 'same-id',
          name: '月次共有',
          settings: {
            mode: 'customer',
            viewMode: 'Month',
            showDetailPanel: true,
            customerTaskLevel: '12',
            quarterStartMonth: '4',
            baseDate: '2026-05-20',
          },
        },
        {
          id: 'skip-me',
          name: '欠損',
        },
      ],
    });

    const result = component['normalizeViewPresetFileDefinition'](jsonText);

    expect(result.file.schemaVersion).toBe(2);
    expect(result.file.defaultPresetId).toBe('same-id');
    expect(result.file.presets).toHaveLength(2);
    expect(result.file.presets[0]).toMatchObject({
      id: 'same-id',
      name: 'プリセット1',
      settings: defaultSettings,
    });
    expect(result.file.presets[1]).toMatchObject({
      id: 'same-id-2',
      name: '月次共有',
      settings: {
        mode: 'customer',
        viewMode: 'Month',
        showDetailPanel: true,
        customerTaskLevel: 12,
        quarterStartMonth: 4,
        baseDate: '2026-05-20',
      },
    });
    expect(result.messages).toEqual(
      expect.arrayContaining([
        'schemaVersion=2 は未確認です。互換範囲で読み込みました。',
        '1 件目の表示プリセットに name が無かったため、「プリセット1」を補いました。',
        '2 件目の表示プリセット ID が重複していたため、「same-id-2」へ変更しました。',
        '3 件目の表示プリセットは settings を解釈できなかったため読み込みをスキップしました。',
        'defaultPresetId が見つからなかったため、先頭の表示プリセットを既定値として適用しました。',
      ]),
    );
  });

  /**
   * 既定プリセット ID 解決のフォールバックを確認します。
   */
  it('既定プリセット ID が存在しない場合は先頭プリセットを採用する', () => {
    const component = createComponent();
    const presets = [
      { id: 'alpha', name: 'Alpha', settings: component['createDefaultViewPresetSettings']() },
      { id: 'beta', name: 'Beta', settings: component['createDefaultViewPresetSettings']() },
    ];

    const resolved = component['resolveDefaultViewPresetId']('missing', presets);

    expect(resolved).toBe('alpha');
  });

  /**
   * プリセット ID の一意化を確認します。
   */
  it('表示プリセット名から生成した ID に連番を付けて一意化できる', () => {
    const component = createComponent();
    const usedPresetIds = new Set<string>(['management', 'management-2']);

    const uniquePresetId = component['ensureUniqueViewPresetId']('management', usedPresetIds);

    expect(uniquePresetId).toBe('management-3');
    expect(usedPresetIds.has('management-3')).toBe(true);
  });

  /**
   * プリセット選択時の画面状態反映を確認します。
   */
  it('表示プリセット選択時に画面状態へ設定を反映する', () => {
    const component = createComponent();
    const presets = [
      {
        id: 'preset-a',
        name: '管理向けA',
        settings: {
          mode: 'management' as const,
          viewMode: 'Week' as const,
          showDetailPanel: false,
          customerTaskLevel: 20,
          quarterStartMonth: 1,
          baseDate: '2026-04-01',
        },
      },
      {
        id: 'preset-b',
        name: '顧客向けB',
        settings: {
          mode: 'customer' as const,
          viewMode: 'Month' as const,
          showDetailPanel: true,
          customerTaskLevel: 8,
          quarterStartMonth: 4,
          baseDate: '2026-05-10',
        },
      },
    ];

    component['viewPresetDefinitions'].set(presets);
    component['onSelectedViewPresetIdChanged']('preset-b');

    expect(component['selectedViewPresetId']()).toBe('preset-b');
    expect(component['viewPresetDraftName']()).toBe('顧客向けB');
    expect(component['taskPresentationMode']()).toBe('customer');
    expect(component['currentViewMode']()).toBe('Month');
    expect(component['showTaskDetailBar']()).toBe(true);
    expect(component['customerVisibleTaskLevel']()).toBe(8);
    expect(component['quarterStartMonth']()).toBe(4);
    expect(component['referenceDate']()).toBe('2026-05-10');
  });

  /**
   * 新規追加時の保存動作を確認します。
   */
  it('現在設定を新しい表示プリセットとして追加できる', () => {
    const component = createComponent();

    component['viewPresetDefinitions'].set([]);
    component['viewPresetDraftName'].set('月次レビュー');
    component['taskPresentationMode'].set('customer');
    component['currentViewMode'].set('Month');
    component['showTaskDetailBar'].set(true);
    component['customerVisibleTaskLevel'].set(5);
    component['quarterStartMonth'].set(4);
    component['referenceDate'].set('2026-05-01');

    component['saveCurrentSettingsAsNewViewPreset']();

    expect(component['viewPresetDefinitions']()).toHaveLength(1);
    expect(component['selectedViewPresetId']()).toBe('view-preset');
    expect(component['viewPresetDefinitions']()[0]).toMatchObject({
      id: 'view-preset',
      name: '月次レビュー',
      settings: {
        mode: 'customer',
        viewMode: 'Month',
        showDetailPanel: true,
        customerTaskLevel: 5,
        quarterStartMonth: 4,
        baseDate: '2026-05-01',
      },
    });
  });

  /**
   * 新規追加時の重複名チェックを確認します。
   */
  it('同名の表示プリセットは新しく追加できない', () => {
    const component = createComponent();

    component['viewPresetDefinitions'].set([
      {
        id: 'existing',
        name: '管理向け',
        settings: component['createDefaultViewPresetSettings'](),
      },
    ]);
    component['viewPresetDraftName'].set(' 管理向け ');

    component['saveCurrentSettingsAsNewViewPreset']();

    expect(component['viewPresetDefinitions']()).toHaveLength(1);
    expect(component['viewPresetMessages']()[0]).toContain('既に使われているため追加できません');
  });

  /**
   * 上書き更新時の反映を確認します。
   */
  it('選択中の表示プリセットを現在設定で更新できる', () => {
    const component = createComponent();

    component['viewPresetDefinitions'].set([
      {
        id: 'preset-a',
        name: '旧名称',
        settings: component['createDefaultViewPresetSettings'](),
      },
    ]);
    component['selectedViewPresetId'].set('preset-a');
    component['viewPresetDraftName'].set('新名称');
    component['taskPresentationMode'].set('customer');
    component['currentViewMode'].set('Quarter');
    component['showTaskDetailBar'].set(true);
    component['customerVisibleTaskLevel'].set(9);
    component['quarterStartMonth'].set(7);
    component['referenceDate'].set('2026-07-01');

    component['overwriteSelectedViewPresetWithCurrentSettings']();

    expect(component['viewPresetDefinitions']()[0]).toMatchObject({
      id: 'preset-a',
      name: '新名称',
      settings: {
        mode: 'customer',
        viewMode: 'Quarter',
        showDetailPanel: true,
        customerTaskLevel: 9,
        quarterStartMonth: 7,
        baseDate: '2026-07-01',
      },
    });
    expect(component['viewPresetMessages']()[0]).toContain('更新しました');
  });

  /**
   * 上書き更新時の重複名チェックを確認します。
   */
  it('他のプリセットと同名になる更新はできない', () => {
    const component = createComponent();

    component['viewPresetDefinitions'].set([
      {
        id: 'preset-a',
        name: '管理向け',
        settings: component['createDefaultViewPresetSettings'](),
      },
      {
        id: 'preset-b',
        name: '顧客向け',
        settings: component['createDefaultViewPresetSettings'](),
      },
    ]);
    component['selectedViewPresetId'].set('preset-b');
    component['viewPresetDraftName'].set('管理向け');

    component['overwriteSelectedViewPresetWithCurrentSettings']();

    expect(component['viewPresetDefinitions']()[1]?.name).toBe('顧客向け');
    expect(component['viewPresetMessages']()[0]).toContain('既に使われているため更新できません');
  });

  /**
   * 削除不可条件を確認します。
   */
  it('表示プリセットが 1 件だけのときは削除できない', () => {
    const component = createComponent();

    component['viewPresetDefinitions'].set([
      {
        id: 'only',
        name: '唯一',
        settings: component['createDefaultViewPresetSettings'](),
      },
    ]);
    component['selectedViewPresetId'].set('only');

    component['deleteSelectedViewPreset']();

    expect(component['viewPresetDefinitions']()).toHaveLength(1);
    expect(component['viewPresetMessages']()[0]).toContain('1 件だけのため削除できません');
  });

  /**
   * 削除時のフォールバック選択を確認します。
   */
  it('表示プリセット削除後は残っている別プリセットへ切り替える', () => {
    const component = createComponent();
    const presets = [
      {
        id: 'preset-a',
        name: 'A',
        settings: {
          mode: 'management' as const,
          viewMode: 'Week' as const,
          showDetailPanel: false,
          customerTaskLevel: 20,
          quarterStartMonth: 1,
          baseDate: '2026-04-01',
        },
      },
      {
        id: 'preset-b',
        name: 'B',
        settings: {
          mode: 'customer' as const,
          viewMode: 'Month' as const,
          showDetailPanel: true,
          customerTaskLevel: 7,
          quarterStartMonth: 4,
          baseDate: '2026-05-01',
        },
      },
    ];

    component['viewPresetDefinitions'].set(presets);
    component['selectedViewPresetId'].set('preset-a');

    component['deleteSelectedViewPreset']();

    expect(component['viewPresetDefinitions']()).toHaveLength(1);
    expect(component['selectedViewPresetId']()).toBe('preset-b');
    expect(component['viewPresetDraftName']()).toBe('B');
    expect(component['taskPresentationMode']()).toBe('customer');
    expect(component['currentViewMode']()).toBe('Month');
    expect(component['viewPresetMessages']()[0]).toContain('削除しました');
  });

  /**
   * ダウンロード用定義の補完を確認します。
   */
  it('表示プリセットが 0 件でも現在設定からダウンロード用定義を組み立てられる', () => {
    const component = createComponent();

    component['viewPresetDefinitions'].set([]);
    component['viewPresetDraftName'].set('未保存設定');
    component['taskPresentationMode'].set('customer');
    component['currentViewMode'].set('Year');
    component['showTaskDetailBar'].set(true);
    component['customerVisibleTaskLevel'].set(3);
    component['quarterStartMonth'].set(10);
    component['referenceDate'].set('2026-10-01');

    const exportDefinition = component['buildViewPresetExportDefinition']();

    expect(exportDefinition).toMatchObject({
      schemaVersion: 1,
      defaultPresetId: 'current-settings',
      presets: [
        {
          id: 'current-settings',
          name: '未保存設定',
          settings: {
            mode: 'customer',
            viewMode: 'Year',
            showDetailPanel: true,
            customerTaskLevel: 3,
            quarterStartMonth: 10,
            baseDate: '2026-10-01',
          },
        },
      ],
    });
  });

  /**
   * 表示粒度変更時の選択中プリセット同期を確認します。
   */
  it('表示粒度変更時に選択中プリセットの viewMode も同期できる', () => {
    const component = createComponent();

    component['viewPresetDefinitions'].set([
      {
        id: 'preset-a',
        name: 'A',
        settings: {
          ...component['createDefaultViewPresetSettings'](),
          viewMode: 'Day',
        },
      },
    ]);
    component['selectedViewPresetId'].set('preset-a');

    component['setCurrentViewMode']('Quarter', {
      synchronizeSelectedPreset: true,
      refreshRenderedChart: false,
    });

    expect(component['currentViewMode']()).toBe('Quarter');
    expect(component['viewPresetDefinitions']()[0]?.settings.viewMode).toBe('Quarter');
  });

  /**
   * 表示モード変更時の選択中プリセット同期を確認します。
   */
  it('表示モード変更時に選択中プリセットの mode だけを同期できる', () => {
    const component = createComponent();

    component['viewPresetDefinitions'].set([
      {
        id: 'preset-a',
        name: 'A',
        settings: {
          ...component['createDefaultViewPresetSettings'](),
          mode: 'management',
        },
      },
      {
        id: 'preset-b',
        name: 'B',
        settings: {
          ...component['createDefaultViewPresetSettings'](),
          mode: 'management',
        },
      },
    ]);
    component['selectedViewPresetId'].set('preset-b');

    component['synchronizeSelectedViewPresetTaskPresentationMode']('customer');

    expect(component['viewPresetDefinitions']()[0]?.settings.mode).toBe('management');
    expect(component['viewPresetDefinitions']()[1]?.settings.mode).toBe('customer');
  });

  /**
   * 外部ファイル読込時の状態置換を確認します。
   */
  it('表示プリセット ファイル読込時は既存プリセットを置き換えて既定プリセットを反映する', async () => {
    const component = createComponent();
    const fileText = JSON.stringify({
      schemaVersion: 1,
      defaultPresetId: 'preset-b',
      presets: [
        {
          id: 'preset-a',
          name: 'A',
          settings: {
            mode: 'management',
            viewMode: 'Week',
            showDetailPanel: false,
            customerTaskLevel: 20,
            quarterStartMonth: 1,
            baseDate: '2026-04-01',
          },
        },
        {
          id: 'preset-b',
          name: 'B',
          settings: {
            mode: 'customer',
            viewMode: 'Month',
            showDetailPanel: true,
            customerTaskLevel: 6,
            quarterStartMonth: 4,
            baseDate: '2026-05-01',
          },
        },
      ],
    });
    const file = {
      name: 'sample.view.json',
      text: vi.fn().mockResolvedValue(fileText),
    };
    const inputElement = {
      value: 'selected',
      files: {
        item: vi.fn().mockReturnValue(file),
      },
    };

    await component['onViewPresetFileSelected']({ target: inputElement } as unknown as Event);

    expect(component['viewPresetDefinitions']()).toHaveLength(2);
    expect(component['selectedViewPresetId']()).toBe('preset-b');
    expect(component['viewPresetDraftName']()).toBe('B');
    expect(component['viewPresetFileName']()).toBe('sample.view.json');
    expect(component['taskPresentationMode']()).toBe('customer');
    expect(component['currentViewMode']()).toBe('Month');
    expect(inputElement.value).toBe('');
  });

  /**
   * 外部ファイル読込失敗時のメッセージ設定を確認します。
   */
  it('表示プリセット ファイル読込に失敗した場合はメッセージを表示し input 値をクリアする', async () => {
    const component = createComponent();
    const file = {
      name: 'broken.view.json',
      text: vi.fn().mockResolvedValue('{broken json'),
    };
    const inputElement = {
      value: 'selected',
      files: {
        item: vi.fn().mockReturnValue(file),
      },
    };

    await component['onViewPresetFileSelected']({ target: inputElement } as unknown as Event);

    expect(component['viewPresetMessages']()[0]).toBe('表示プリセット JSON の形式が不正です。');
    expect(inputElement.value).toBe('');
  });

  /**
   * Excel 出力時に開始日・終了日を Date 型セルへ変換できることを確認します。
   */
  it('Excel 出力用ワークブックで開始日と終了日を Date 型セルとして組み立てる', () => {
    const component = createComponent();
    const tasks = [
      {
        id: '案件A__T1',
        name: '要件定義',
        start: '2026-04-01',
        end: '2026-04-10',
        progress: 80,
        effort: 12,
        project: '案件A',
        dependencies: '案件A__T0',
      },
    ];

    const workbookDefinition = component['buildTasksExcelWorkbookDefinition'](tasks);
    const headerIndexes = Object.fromEntries(workbookDefinition.headerCells.map((cell: { value: unknown }, index: number) => [cell.value, index]));
    const firstRow = workbookDefinition.dataRows[0] ?? [];
    const startCell = firstRow[headerIndexes['開始日']];
    const endCell = firstRow[headerIndexes['終了日']];
    const progressCell = firstRow[headerIndexes['進捗率']];

    expect(workbookDefinition.sheetName).toBe('タスク一覧');
    expect(workbookDefinition.headerCells.map((cell: { value: unknown }) => cell.value)).toEqual([
      'ID',
      'タスク名',
      '種別',
      '開始日',
      '終了日',
      '親タスク',
      '依存タスク',
      '進捗率',
      '工数',
      '担当者',
      '備考',
      '背景色',
    ]);
    expect(workbookDefinition.headerCells.map((cell: { value: unknown }) => cell.value)).not.toContain('プロジェクト名');
    expect(workbookDefinition.headerCells.map((cell: { value: unknown }) => cell.value)).not.toContain('表示順');
    expect(startCell).toMatchObject({ valueType: 'date' });
    expect((startCell?.value as Date).getFullYear()).toBe(2026);
    expect((startCell?.value as Date).getMonth()).toBe(3);
    expect((startCell?.value as Date).getDate()).toBe(1);
    expect(endCell).toMatchObject({ valueType: 'date' });
    expect((endCell?.value as Date).getDate()).toBe(10);
    expect(progressCell).toMatchObject({ value: 80, valueType: 'number' });
  });


  /**
   * 表示プリセットシート形式から表示プリセット定義を取り込めることを確認します。
   */
  it('表示プリセットシート形式を正規化して既定プリセットを解決できる', () => {
    const component = createComponent();
    const result = component['normalizeViewPresetSheetDefinition']([
      ['既定', 'ID', '名前', '表示', '詳細バー表示', 'タスクレベル', '四半期起点月', '基準日'],
      ['はい', 'preset-a', '管理向け', '週', '非表示', 20, 1, '2026-04-01'],
      ['いいえ', 'preset-b', '顧客向け', '月', '表示', 6, 4, '2026-05-01'],
    ]);

    expect(result.file.defaultPresetId).toBe('preset-a');
    expect(result.file.presets).toHaveLength(2);
    expect(result.file.presets[1]).toMatchObject({
      id: 'preset-b',
      name: '顧客向け',
      settings: {
        mode: 'customer',
        viewMode: 'Month',
      },
    });
  });

  it('表示プリセットシートが 2 行目・2 列目以降から始まっていても取り込める', () => {
    const component = createComponent();
    const result = component['normalizeViewPresetSheetDefinition']([
      ['説明', 'このシートは表示プリセット定義です'],
      ['メモ', '既定', 'ID', '名前', '表示', '詳細バー表示', 'タスクレベル', '四半期起点月', '基準日'],
      ['注記', 'はい', 'preset-a', '管理向け', '週', '非表示', 20, 1, '2026-04-01'],
      ['注記', 'いいえ', 'preset-b', '顧客向け', '月', '表示', 6, 4, '2026-05-01'],
    ]);

    expect(result.file.defaultPresetId).toBe('preset-a');
    expect(result.file.presets).toHaveLength(2);
    expect(result.file.presets[0]).toMatchObject({
      id: 'preset-a',
      name: '管理向け',
    });
  });



  /**
   * クリップボード読み込み時の妥当性検証を確認します。
   */
  it('クリップボードの内容がタスク CSV として読めない場合はエラーメッセージを返す', () => {
    const component = createComponent();

    const message = component['buildClipboardImportValidationMessage']('foo,bar\n1,2');

    expect(message).toContain('クリップボードの内容を読み込めませんでした。');
    expect(message).toContain('必須列が不足しています');
  });

  /**
   * 単一 CSV を読み込んだ際のウィンドウタイトル組み立てを確認します。
   */
  it('保存済み CSV のパスからウィンドウタイトルを組み立てられる', () => {
    const component = createComponent();

    component['applySavedTaskDocumentPath']('C:\\work\\sample.csv');
    component['markCurrentTaskDocumentAsSaved']();

    expect(component['windowTitleText']()).toBe('GuanttScope - sample.csv');
  });

  /**
   * 未保存変更がある場合のウィンドウタイトル末尾を確認します。
   */
  it('未保存変更がある場合はウィンドウタイトル末尾へアスタリスクを付与する', () => {
    const component = createComponent();

    component['applySavedTaskDocumentPath']('C:\\work\\sample.csv');
    component['tasks'].set([
      {
        id: '案件A__T1',
        name: '要件定義',
        start: '2026-04-01',
        end: '2026-04-05',
        progress: 0,
        project: '案件A',
      },
    ]);
    component['markCurrentTaskDocumentAsUnsaved']();

    expect(component['windowTitleText']()).toBe('GuanttScope - sample.csv - *');
  });

  /**
   * 左ペインでタスク行を選択している場合は、F2 キーで名称のインライン編集を開始できることを確認します。
   */
  it('選択中タスクがある場合は F2 キーで名称のインライン編集を開始できる', () => {
    const component = createComponent();

    component['tasks'].set([
      {
        id: '案件A__T1',
        name: '要件定義',
        start: '2026-04-01',
        end: '2026-04-05',
        progress: 0,
        project: '案件A',
        type: 'task',
      },
    ]);
    component['selectedTaskId'].set('案件A__T1');

    const event = new KeyboardEvent('keydown', { key: 'F2' });
    component['handleDesktopShortcutKeydown'](event);

    expect(component['inlineTaskNameEditMode']()).toBe(true);
    expect(component['inlineTaskNameDraft']()).toBe('要件定義');
  });

  /**
   * Excel 出力時に表示プリセットシートも含めて組み立てられることを確認します。
   */
  it('Excel 出力用ワークブックに表示プリセットシートを含められる', () => {
    const component = createComponent();
    const workbookDefinition = component['buildTasksExcelWorkbookDefinition']([
      {
        id: '案件A__T1',
        name: '要件定義',
        start: '2026-04-01',
        end: '2026-04-10',
        progress: 80,
        project: '案件A',
      },
    ]);

    expect(workbookDefinition.sheets).toHaveLength(2);
    expect(workbookDefinition.sheets?.[1]?.sheetName).toBe('表示プリセット');
    expect(workbookDefinition.sheets?.[1]?.headerCells.map((cell: { value: unknown }) => cell.value)).toEqual([
      '既定', 'ID', '名前', '表示', '詳細バー表示', 'タスクレベル', '四半期起点月', '基準日',
    ]);
    expect(workbookDefinition.sheets?.[1]?.columns[0]).toMatchObject({
      header: '既定',
      validationOptions: ['はい', 'いいえ'],
    });
    expect(workbookDefinition.sheets?.[1]?.columns[3]).toMatchObject({
      header: '表示',
      validationOptions: ['日', '週', '2週間', '月', '四半期', '年'],
    });
    expect(workbookDefinition.sheets?.[1]?.columns[4]).toMatchObject({
      header: '詳細バー表示',
      validationOptions: ['表示', '非表示'],
    });
  });

  /**
   * Excel 出力時に数式風の文字列も文字列セルとして保持できることを確認します。
   */
  it('Excel 出力用ワークブックで数式風の値を文字列セルとして保持する', () => {
    const component = createComponent();
    const tasks = [
      {
        id: '案件A__T1',
        name: '開発',
        start: '2026-04-01',
        end: '2026-04-15',
        progress: 30,
        project: '案件A',
        note: '=SUM(1,2)',
        assignee: '山田',
        custom_class: 'phase-build',
      },
    ];

    const workbookDefinition = component['buildTasksExcelWorkbookDefinition'](tasks);
    const headerIndexes = Object.fromEntries(workbookDefinition.headerCells.map((cell: { value: unknown }, index: number) => [cell.value, index]));
    const firstRow = workbookDefinition.dataRows[0] ?? [];
    const noteCell = firstRow[headerIndexes['備考']];
    const assigneeCell = firstRow[headerIndexes['担当者']];
    const colorCell = firstRow[headerIndexes['背景色']];

    expect(noteCell).toEqual({
      value: '=SUM(1,2)',
      valueType: 'text',
      wrap: true,
    });
    expect(assigneeCell).toEqual({
      value: '山田',
      valueType: 'text',
      wrap: false,
    });
    expect(colorCell).toEqual({
      value: '青緑',
      valueType: 'text',
      wrap: false,
    });
    expect(workbookDefinition.columns[headerIndexes['背景色']]).toMatchObject({
      validationOptions: expect.arrayContaining(['', '青', '青緑', '紫', '赤']),
    });
  });




  /**
   * Excel ラウンドトリップ保存用の行には project 列を書き戻さないことを確認します。
   */
  it('Excel ラウンドトリップ保存用の行にプロジェクト列を含めない', () => {
    const component = createComponent();
    const rows = component['buildCurrentExcelRoundTripRows']([
      {
        id: '基幹刷新PJ__P1',
        name: '基幹刷新PJ',
        start: '2026-04-01',
        end: '2026-04-30',
        progress: 100,
        project: '基幹刷新PJ',
      },
    ]);

    expect(rows[0]?.fieldValues.id).toBe('P1');
    expect('project' in (rows[0]?.fieldValues ?? {})).toBe(false);
  });

  /**
   * 通常の CSV / Excel 出力では project 列を含めないことを確認します。
   */
  it('通常の Excel 出力にプロジェクト列を含めない', () => {
    const component = createComponent();
    const workbookDefinition = component['buildTasksExcelWorkbookDefinition']([
      {
        id: '基幹刷新PJ__P1',
        name: '基幹刷新PJ',
        start: '2026-04-01',
        end: '2026-04-30',
        progress: 100,
        project: '基幹刷新PJ',
      },
    ]);

    const headers = workbookDefinition.headerCells.map((cell: { value: unknown }) => cell.value);
    expect(headers).not.toContain('プロジェクト名');
    expect(headers).not.toContain('表示順');
    expect(headers[0]).toBe('ID');
    expect(headers).toEqual([
      'ID',
      'タスク名',
      '種別',
      '開始日',
      '終了日',
      '親タスク',
      '依存タスク',
      '進捗率',
      '工数',
      '担当者',
      '備考',
      '背景色',
    ]);
  });

  /**
   * CSV エクスポート時のヘッダーが日本語になることを確認します。
   */
  it('CSV エクスポートは日本語ヘッダーを出力する', () => {
    const component = createComponent();
    const csvText = component['buildTasksCsvText']([
      {
        id: '基幹刷新PJ__P1',
        name: '基幹刷新PJ',
        start: '2026-04-01',
        end: '2026-04-30',
        progress: 100,
        project: '基幹刷新PJ',
      },
    ]);

    expect(csvText.split('\n')[0]).toBe('ID,タスク名,種別,開始日,終了日,親タスク,依存タスク,進捗率,工数,担当者,備考,背景色');
  });

  /**
   * 新規追加時は最上位タスクを跨いでタスク ID の重複を禁止することを確認します。
   */
  it('タスク追加時は全体で重複するタスク ID を拒否する', () => {
    const component = createComponent();
    component['tasks'].set([
      {
        id: '基幹刷新PJ__P1',
        name: '基幹刷新PJ',
        start: '2026-04-01',
        end: '2026-04-30',
        progress: 100,
        project: '基幹刷新PJ',
      },
      {
        id: '基幹刷新PJ__T1',
        name: '要件定義',
        start: '2026-04-01',
        end: '2026-04-10',
        progress: 0,
        project: '基幹刷新PJ',
        parentId: '基幹刷新PJ__P1',
      },
      {
        id: '周辺刷新PJ__P2',
        name: '周辺刷新PJ',
        start: '2026-05-01',
        end: '2026-05-31',
        progress: 100,
        project: '周辺刷新PJ',
      },
    ]);
    component['taskAddProjectMode'].set(false);

    const messages = component['validateTaskAddFormValue']({
      project: '周辺刷新PJ',
      taskId: 'T1',
      taskType: 'task',
      name: '詳細設計',
      start: '2026-05-02',
      end: '2026-05-20',
      progress: 0,
      effort: '',
      assignee: '',
      parentTaskId: 'P2',
      sortOrder: '20',
      note: '',
      dependencies: '',
      customClass: '',
    });

    expect(messages).toContain('同じタスク ID が既に存在します。');
  });

  /**
   * 最上位タスク追加時は次のタスク ID を自動採番することを確認します。
   */
  it('最上位タスク追加時は重複しないタスク ID を自動採番する', () => {
    const component = createComponent();
    component['tasks'].set([
      {
        id: '基幹刷新PJ__P1',
        name: '基幹刷新PJ',
        start: '2026-04-01',
        end: '2026-04-30',
        progress: 100,
        project: '基幹刷新PJ',
      },
    ]);

    expect(component['buildNextRootTaskDisplayId']()).toBe('P2');
  });

  /**
   * 子タスクを持たない最上位タスクはマイルストーンへ変更できることを確認します。
   */
  it('子タスクを持たない最上位タスクはマイルストーンへ変更できる', () => {
    const component = createComponent();
    const selectedTask = {
      id: '基幹刷新PJ__P1',
      name: '基幹刷新PJ',
      start: '2026-04-01',
      end: '2026-04-30',
      progress: 100,
      project: '基幹刷新PJ',
    };

    const messages = component['validateTaskEditFormValue']({
      project: '基幹刷新PJ',
      taskId: 'P1',
      taskType: 'milestone',
      dependencies: '',
      name: '基幹刷新PJ',
      start: '2026-04-01',
      end: '2026-04-30',
      progress: 100,
      effort: '',
      assignee: '',
      parentTaskId: '',
      sortOrder: '10',
      note: '',
      customClass: '',
    }, selectedTask);

    expect(messages).not.toContain('子タスクを持つタスクはマイルストーンへ変更できません。');
  });

  /**
   * 子タスクを持つタスクはマイルストーンへ変更できないことを確認します。
   */
  it('子タスクを持つタスクはマイルストーンへの変更を拒否する', () => {
    const component = createComponent();
    component['tasks'].set([
      {
        id: '基幹刷新PJ__P1',
        name: '基幹刷新PJ',
        start: '2026-04-01',
        end: '2026-04-30',
        progress: 100,
        project: '基幹刷新PJ',
      },
      {
        id: '基幹刷新PJ__T1',
        name: '要件定義',
        start: '2026-04-01',
        end: '2026-04-10',
        progress: 0,
        project: '基幹刷新PJ',
        parentId: '基幹刷新PJ__P1',
      },
    ]);
    const selectedTask = component['tasks']()[0]!;

    const messages = component['validateTaskEditFormValue']({
      project: '基幹刷新PJ',
      taskId: 'P1',
      taskType: 'milestone',
      dependencies: '',
      name: '基幹刷新PJ',
      start: '2026-04-01',
      end: '2026-04-30',
      progress: 100,
      effort: '',
      assignee: '',
      parentTaskId: '',
      sortOrder: '10',
      note: '',
      customClass: '',
    }, selectedTask);

    expect(messages).toContain('子タスクを持つタスクはマイルストーンへ変更できません。');
  });

  /**
   * 左タスクペイン行に表示用タスク ID を含めることを確認します。
   */
  it('左タスクペイン行に表示用タスク ID を保持する', () => {
    const component = createComponent();
    component['tasks'].set([
      {
        id: '基幹刷新PJ__P1',
        name: '基幹刷新PJ',
        start: '2026-04-01',
        end: '2026-04-30',
        progress: 100,
        project: '基幹刷新PJ',
      },
    ]);

    const rows = component['leftPanelTaskRows']();

    expect(rows[0]?.taskDisplayId).toBe('P1');
  });



  /**
   * タスク追加時は選択中タスクを親タスクの初期値にすることを確認します。
   */
  it('タスク追加時は選択中の通常タスクを親タスク初期値にする', () => {
    const component = createComponent();

    component['tasks'].set([
      {
        id: '基幹刷新PJ__P1',
        name: '基幹刷新PJ',
        start: '2026-04-01',
        end: '2026-04-30',
        progress: 50,
        project: '基幹刷新PJ',
        type: 'task',
      },
    ]);
    component['selectedTaskId'].set('基幹刷新PJ__P1');

    component['openTaskAddDrawer'](undefined, 'task');

    expect(component['taskAddFormValue']().parentTaskId).toBe('P1');
    expect(component['taskAddFormValue']().project).toBe('基幹刷新PJ');
  });

  /**
   * タスク追加時の終了日は開始日の 5 日後を既定値にすることを確認します。
   */
  it('タスク追加時の終了日は開始日の5日後を既定値にする', () => {
    const component = createComponent();
    component['referenceDate'].set('2026-04-10');

    const formValue = component['createEmptyTaskAddFormValue']('基幹刷新PJ', 'task');

    expect(formValue.start).toBe('2026-04-10');
    expect(formValue.end).toBe('2026-04-15');
  });

  /**
   * タスク追加フォームで開始日だけを変更した場合、既定の終了日も追随することを確認します。
   */
  it('タスク追加フォームで開始日だけを変更した場合は終了日の既定値も更新する', () => {
    const component = createComponent();
    component['taskAddFormValue'].set({
      ...component['createEmptyTaskAddFormValue']('基幹刷新PJ', 'task'),
      start: '2026-04-10',
      end: '2026-04-15',
    });

    component['updateTaskAddFormValue']({ start: '2026-04-20' });

    expect(component['taskAddFormValue']().end).toBe('2026-04-25');
  });

  /**
   * 親タスクなしで追加したタスクは、自身の名称を内部グループ名として保持することを確認します。
   */
  it('親タスクなしで追加したタスクは自身の名称をグループ名として保持する', () => {
    const component = createComponent();

    const created = component['createTaskFromAddFormValue']({
      project: '',
      taskId: 'T100',
      taskType: 'task',
      name: '運用改善',
      start: '2026-04-01',
      end: '2026-04-10',
      progress: 0,
      effort: '',
      assignee: '',
      parentTaskId: '',
      sortOrder: '10',
      note: '',
      dependencies: '',
      customClass: '',
    });

    expect(created.project).toBe('運用改善');
    expect(created.parentId).toBeUndefined();
  });

  /**
   * 親タスクありで追加したタスクは、親タスクの最上位名へ属することを確認します。
   */
  it('親タスクありで追加したタスクは親タスクの系統へ属する', () => {
    const component = createComponent();

    component['tasks'].set([
      {
        id: '基幹刷新PJ__P1',
        name: '基幹刷新PJ',
        start: '2026-04-01',
        end: '2026-04-30',
        progress: 50,
        project: '基幹刷新PJ',
        type: 'task',
      },
    ]);

    const created = component['createTaskFromAddFormValue']({
      project: '基幹刷新PJ',
      taskId: 'T101',
      taskType: 'task',
      name: '詳細設計',
      start: '2026-04-05',
      end: '2026-04-15',
      progress: 0,
      effort: '',
      assignee: '',
      parentTaskId: 'P1',
      sortOrder: '10',
      note: '',
      dependencies: '',
      customClass: '',
    });

    expect(created.project).toBe('基幹刷新PJ');
    expect(created.parentId).toBe('基幹刷新PJ__P1');
  });


  /**
   * ALT+上矢印に相当する移動で、同一親配下の表示順を 1 つ上へ移動できることを確認します。
   */
  it('選択中タスクを同一親配下で 1 つ上へ移動できる', () => {
    const component = createComponent();

    component['setTasksState']([
      {
        id: 'grp__A',
        name: 'A',
        start: '2026-04-01',
        end: '2026-04-05',
        progress: 0,
        project: 'grp',
        sortOrder: 10,
        type: 'task',
      },
      {
        id: 'grp__B',
        name: 'B',
        start: '2026-04-06',
        end: '2026-04-10',
        progress: 0,
        project: 'grp',
        sortOrder: 20,
        type: 'task',
      },
      {
        id: 'grp__C',
        name: 'C',
        start: '2026-04-11',
        end: '2026-04-15',
        progress: 0,
        project: 'grp',
        sortOrder: 30,
        type: 'task',
      },
    ]);
    component['selectedTaskId'].set('grp__B');

    component['moveSelectedTaskUp']();

    expect(
      component['tasks']()
        .filter((task: any) => component['isEditableTask'](task) && (task.parentId ?? '').trim() === '')
        .sort((left: any, right: any) => component['compareTaskSortOrder'](left, right))
        .map((task: any) => task.id),
    ).toEqual([
      'grp__B',
      'grp__A',
      'grp__C',
    ]);
  });

  /**
   * 親タスクを持たないタスク同士でも ALT+上下矢印で順番を入れ替えられることを確認します。
   */
  it('親タスクがないタスクも ALT+上下矢印で移動できる', () => {
    const component = createComponent();

    component['setTasksState']([
      {
        id: 'root-a',
        name: 'A',
        start: '2026-04-01',
        end: '2026-04-05',
        progress: 0,
        project: 'A',
        sortOrder: 10,
        type: 'task',
      },
      {
        id: 'root-b',
        name: 'B',
        start: '2026-04-06',
        end: '2026-04-10',
        progress: 0,
        project: 'B',
        sortOrder: 20,
        type: 'task',
      },
      {
        id: 'root-c',
        name: 'C',
        start: '2026-04-11',
        end: '2026-04-15',
        progress: 0,
        project: 'C',
        sortOrder: 30,
        type: 'task',
      },
    ]);
    component['selectedTaskId'].set('root-b');

    component['moveSelectedTaskUp']();

    expect(
      component['tasks']()
        .filter((task: any) => component['isEditableTask'](task) && !(task.parentId ?? '').trim())
        .sort((left: any, right: any) => component['compareTaskSortOrder'](left, right))
        .map((task: any) => task.id),
    ).toEqual(['root-b', 'root-a', 'root-c']);
    expect(component['visibleChartTasks']().map((task: any) => task.id)).toEqual(['root-b', 'root-a', 'root-c']);

    component['moveSelectedTaskDown']();

    expect(
      component['tasks']()
        .filter((task: any) => component['isEditableTask'](task) && !(task.parentId ?? '').trim())
        .sort((left: any, right: any) => component['compareTaskSortOrder'](left, right))
        .map((task: any) => task.id),
    ).toEqual(['root-a', 'root-b', 'root-c']);
    expect(component['visibleChartTasks']().map((task: any) => task.id)).toEqual(['root-a', 'root-b', 'root-c']);
  });


  /**
   * ALT+右矢印に相当する移動で、直前表示タスクを親タスクへ設定できることを確認します。
   */
  it('選択中タスクを 1 つ上の表示タスク配下へ移動できる', () => {
    const component = createComponent();

    component['setTasksState']([
      {
        id: 'grp__A',
        name: 'A',
        start: '2026-04-01',
        end: '2026-04-05',
        progress: 0,
        project: 'grp',
        sortOrder: 10,
        type: 'task',
      },
      {
        id: 'grp__B',
        name: 'B',
        start: '2026-04-06',
        end: '2026-04-10',
        progress: 0,
        project: 'grp',
        sortOrder: 20,
        type: 'task',
      },
    ]);
    component['selectedTaskId'].set('grp__B');

    component['indentSelectedTaskToPreviousTask']();

    const movedTask = component['tasks']().find((task: any) => task.id === 'grp__B');
    expect(movedTask?.parentId).toBe('grp__A');
    expect(movedTask?.project).toBe('A');
  });

  /**
   * ALT+左矢印に相当する移動で、直前表示タスクと同じ階層へ移動できることを確認します。
   */
  it('選択中タスクを 1 つ上の表示タスクと同じ階層へ移動できる', () => {
    const component = createComponent();

    component['setTasksState']([
      {
        id: 'grp__A',
        name: 'A',
        start: '2026-04-01',
        end: '2026-04-20',
        progress: 0,
        project: 'grp',
        sortOrder: 10,
        type: 'task',
      },
      {
        id: 'grp__B',
        name: 'B',
        start: '2026-04-06',
        end: '2026-04-10',
        progress: 0,
        project: 'grp',
        parentId: 'grp__A',
        sortOrder: 10,
        type: 'task',
      },
      {
        id: 'grp__C',
        name: 'C',
        start: '2026-04-11',
        end: '2026-04-15',
        progress: 0,
        project: 'grp',
        sortOrder: 20,
        type: 'task',
      },
    ]);
    component['selectedTaskId'].set('grp__B');

    component['outdentSelectedTaskToPreviousTaskLevel']();

    const movedTask = component['tasks']().find((task: any) => task.id === 'grp__B');
    expect(movedTask?.parentId).toBeUndefined();
    expect(
      component['tasks']()
        .filter((task: any) => component['isEditableTask'](task) && (task.parentId ?? '').trim() === '')
        .sort((left: any, right: any) => component['compareTaskSortOrder'](left, right))
        .map((task: any) => task.id),
    ).toEqual([
      'grp__A',
      'grp__B',
      'grp__C',
    ]);
  });

  /**
   * ALT+左矢印に相当する移動で、親タスクが最上位階層なら選択中タスクも最上位へ移動することを確認します。
   */
  it('親タスクが最上位階層の場合は ALT+左矢印で選択中タスクを最上位へ移動できる', () => {
    const component = createComponent();

    component['setTasksState']([
      {
        id: 'grp__A',
        name: 'A',
        start: '2026-04-01',
        end: '2026-04-20',
        progress: 0,
        project: 'grp',
        sortOrder: 10,
        type: 'task',
      },
      {
        id: 'grp__B',
        name: 'B',
        start: '2026-04-02',
        end: '2026-04-10',
        progress: 0,
        project: 'grp',
        parentId: 'grp__A',
        sortOrder: 10,
        type: 'task',
      },
      {
        id: 'grp__C',
        name: 'C',
        start: '2026-04-11',
        end: '2026-04-15',
        progress: 0,
        project: 'grp',
        parentId: 'grp__A',
        sortOrder: 20,
        type: 'task',
      },
    ]);
    component['selectedTaskId'].set('grp__C');

    component['outdentSelectedTaskToPreviousTaskLevel']();

    const movedTask = component['tasks']().find((task: any) => task.id === 'grp__C');
    expect(movedTask?.parentId).toBeUndefined();
  });

  /**
   * ALT なしの上下矢印で、表示中タスクの選択だけを移動できることを確認します。
   */
  it('ALT なしの上下矢印で選択中タスクを前後へ移動できる', () => {
    const component = createComponent();
    Object.defineProperty(component, 'isDesktopApp', { value: true, configurable: true });

    component['setTasksState']([
      {
        id: 'grp__A',
        name: 'A',
        start: '2026-04-01',
        end: '2026-04-05',
        progress: 0,
        project: 'grp',
        sortOrder: 10,
        type: 'task',
      },
      {
        id: 'grp__B',
        name: 'B',
        start: '2026-04-06',
        end: '2026-04-10',
        progress: 0,
        project: 'grp',
        sortOrder: 20,
        type: 'task',
      },
      {
        id: 'grp__C',
        name: 'C',
        start: '2026-04-11',
        end: '2026-04-15',
        progress: 0,
        project: 'grp',
        sortOrder: 30,
        type: 'task',
      },
    ]);
    component['selectedTaskId'].set('grp__B');

    const downEvent = new KeyboardEvent('keydown', { key: 'ArrowDown', cancelable: true });
    component['handleDesktopShortcutKeydown'](downEvent);
    expect(component['selectedTaskId']()).toBe('grp__C');
    expect(downEvent.defaultPrevented).toBe(true);

    const upEvent = new KeyboardEvent('keydown', { key: 'ArrowUp', cancelable: true });
    component['handleDesktopShortcutKeydown'](upEvent);
    expect(component['selectedTaskId']()).toBe('grp__B');
    expect(upEvent.defaultPrevented).toBe(true);
  });

  /**
   * デスクトップ向けショートカットで ALT+矢印キーを捕捉できることを確認します。
   */
  it('ALT+矢印キー押下時に階層移動ショートカットを処理する', () => {
    const component = createComponent();
    Object.defineProperty(component, 'isDesktopApp', { value: true, configurable: true });
    const moveUpSpy = vi.spyOn(component as any, 'moveSelectedTaskUp').mockImplementation(() => undefined);
    const event = new KeyboardEvent('keydown', { altKey: true, key: 'ArrowUp', cancelable: true });

    component['handleDesktopShortcutKeydown'](event);

    expect(moveUpSpy).toHaveBeenCalledTimes(1);
    expect(event.defaultPrevented).toBe(true);
  });


});
