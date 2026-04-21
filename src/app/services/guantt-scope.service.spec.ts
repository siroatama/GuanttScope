import { describe, expect, it } from 'vitest';

import { GuanttScopeService } from './guantt-scope.service';

/**
 * GuanttScopeService の単体テストです。
 */
describe('GuanttScopeService', () => {
  /** テスト対象サービスです。 */
  const service = new GuanttScopeService();

  /**
   * 正常系の CSV 解析を確認します。
   */
  it('必須列を含む CSV をタスク一覧へ変換できる', () => {
    const csv = [
      'id,name,start,end,progress,dependencies,custom_class',
      'T1,要件定義,2026-04-01,2026-04-05,100,,phase-planning',
      'T2,基本設計,2026-04-06,2026-04-12,50,T1,phase-design',
    ].join('\n');

    // CSV を解析します。
    const result = service.parse(csv);

    // 2 件のタスクが正しく取り込まれることを確認します。
    expect(result.errors).toHaveLength(0);
    expect(result.tasks).toHaveLength(2);
    expect(result.tasks[1]?.dependencies).toBe('T1');
  });

  /**
   * 異常系の CSV 解析を確認します。
   */
  it('空の CSV はエラーとして返す', () => {
    const result = service.parse('');

    expect(result.tasks).toHaveLength(0);
    expect(result.errors).toHaveLength(1);
    expect(result.errors[0]?.message).toContain('CSV が空です');
  });

  /**
   * ヘッダーのみの CSV を確認します。
   */
  it('ヘッダーのみの CSV は警告を返す', () => {
    const result = service.parse('id,name,start,end');

    expect(result.errors).toHaveLength(0);
    expect(result.tasks).toHaveLength(0);
    expect(result.warnings).toContain('有効なデータ行が見つかりませんでした。');
  });

  /**
   * 必須列不足時のエラーを確認します。
   */
  it('必須列が不足している場合はエラーとして返す', () => {
    const csv = [
      'id,name,start',
      'T1,要件定義,2026-04-01',
    ].join('\n');

    const result = service.parse(csv);

    expect(result.tasks).toHaveLength(0);
    expect(result.errors).toHaveLength(1);
    expect(result.errors[0]?.message).toContain('必須列が不足しています');
    expect(result.errors[0]?.message).toContain('end');
  });

  /**
   * 不正な日付形式を確認します。
   */
  it('不正な日付形式をエラーとして返す', () => {
    const csv = [
      'id,name,start,end',
      'T1,要件定義,2026/04/01,2026-04-05',
    ].join('\n');

    // CSV を解析します。
    const result = service.parse(csv);

    // 日付形式エラーが返ることを確認します。
    expect(result.tasks).toHaveLength(0);
    expect(result.errors).toHaveLength(1);
    expect(result.errors[0]?.message).toContain('YYYY-MM-DD');
  });

  /**
   * 開始日と終了日の前後関係を確認します。
   */
  it('終了日が開始日より前の場合はエラーとして返す', () => {
    const csv = [
      'id,name,start,end',
      'T1,要件定義,2026-04-05,2026-04-01',
    ].join('\n');

    const result = service.parse(csv);

    expect(result.tasks).toHaveLength(0);
    expect(result.errors).toHaveLength(1);
    expect(result.errors[0]?.message).toContain('end は start 以降');
  });

  /**
   * 日本語別名ヘッダーの取り込みを確認します。
   */
  it('日本語別名ヘッダーを取り込める', () => {
    const csv = [
      'id,名前,開始日,終了日,進捗率,先行タスク,色,メモ,分類',
      'T1,現状整理,2026-04-01,2026-04-05,100,,青,確認メモ,マイルストーン',
    ].join('\n');

    const result = service.parse(csv);

    expect(result.errors).toHaveLength(0);
    expect(result.tasks).toHaveLength(1);
    expect(result.tasks[0]?.name).toBe('現状整理');
    expect(result.tasks[0]?.start).toBe('2026-04-01');
    expect(result.tasks[0]?.end).toBe('2026-04-01');
    expect(result.tasks[0]?.progress).toBe(100);
    expect(result.tasks[0]?.custom_class).toBe('color-blue');
    expect(result.tasks[0]?.note).toBe('確認メモ');
    expect(result.tasks[0]?.type).toBe('milestone');
  });

  /**
   * BOM と CRLF、ヘッダー順の違いへの対応を確認します。
   */
  it('BOM 付きかつ列順が入れ替わっていてもヘッダー名で解析できる', () => {
    const csv = '\uFEFF終了日,id,開始日,名前\r\n2026-04-05,T1,2026-04-01,現状整理\r\n';

    const result = service.parse(csv);

    expect(result.errors).toHaveLength(0);
    expect(result.tasks).toHaveLength(1);
    expect(result.tasks[0]).toMatchObject({
      id: 'T1',
      name: '現状整理',
      start: '2026-04-01',
      end: '2026-04-05',
    });
  });

  /**
   * 引用符付きセルの解析を確認します。
   */
  it('カンマと改行を含む引用符付きセルを解析できる', () => {
    const csv = [
      'id,name,start,end,note',
      'T1,"要件,定義",2026-04-01,2026-04-05,"1行目\n2行目"',
    ].join('\n');

    const result = service.parse(csv);

    expect(result.errors).toHaveLength(0);
    expect(result.tasks).toHaveLength(1);
    expect(result.tasks[0]?.name).toBe('要件,定義');
    expect(result.tasks[0]?.note).toBe('1行目\n2行目');
  });

  /**
   * 進捗率と依存タスクの正規化を確認します。
   */
  it('進捗率は 0〜100 に丸め、依存タスク区切り文字を正規化できる', () => {
    const csv = [
      'id,name,start,end,progress,dependencies',
      'T1,基本設計,2026-04-01,2026-04-05,132,A|B;C、D',
    ].join('\n');

    const result = service.parse(csv);

    expect(result.errors).toHaveLength(0);
    expect(result.tasks[0]?.progress).toBe(100);
    expect(result.tasks[0]?.dependencies).toBe('A, B, C, D');
  });

  /**
   * 進捗率の型エラーを確認します。
   */
  it('進捗率が数値でない場合はエラーとして返す', () => {
    const csv = [
      'id,name,start,end,progress',
      'T1,基本設計,2026-04-01,2026-04-05,abc',
    ].join('\n');

    const result = service.parse(csv);

    expect(result.tasks).toHaveLength(0);
    expect(result.errors).toHaveLength(1);
    expect(result.errors[0]?.message).toContain('progress は数値');
  });

  /**
   * 工数列の異常値を確認します。
   */
  it('工数が負数の場合はエラーとして返す', () => {
    const csv = [
      'id,name,start,end,工数',
      'T1,基本設計,2026-04-01,2026-04-05,-1',
    ].join('\n');

    const result = service.parse(csv);

    expect(result.tasks).toHaveLength(0);
    expect(result.errors).toHaveLength(1);
    expect(result.errors[0]?.message).toContain('工数 は 0 以上');
  });

  /**
   * 表示順列の異常値を確認します。
   */
  it('表示順が整数でない場合はエラーとして返す', () => {
    const csv = [
      'id,name,start,end,表示順',
      'T1,基本設計,2026-04-01,2026-04-05,1.5',
    ].join('\n');

    const result = service.parse(csv);

    expect(result.tasks).toHaveLength(0);
    expect(result.errors).toHaveLength(1);
    expect(result.errors[0]?.message).toContain('表示順 は整数');
  });

  /**
   * 展開状態と数値列の正常解析を確認します。
   */
  it('展開状態と数値列を正しく解析できる', () => {
    const csv = [
      'id,name,start,end,工数,表示順,展開状態',
      'T1,基本設計,2026-04-01,2026-04-05,3.5,2,折り畳み',
    ].join('\n');

    const result = service.parse(csv);

    expect(result.errors).toHaveLength(0);
    expect(result.tasks[0]).toMatchObject({
      effort: 3.5,
      sortOrder: 2,
      isExpanded: false,
    });
  });

  /**
   * section 列は CSV ヘッダーとして解釈しないことを確認します。
   */
  it('section 列は取り込まない', () => {
    const csv = [
      'section,id,name,start,end,progress',
      '要件定義,T1,現状整理,2026-04-01,2026-04-05,100',
    ].join('\n');

    const result = service.parse(csv);

    expect(result.errors).toHaveLength(0);
    expect(result.tasks).toHaveLength(1);
    expect(result.tasks[0]?.section).toBeUndefined();
  });

  /**
   * 廃止した project 列は読み込み対象にしないことを確認します。
   */
  it('プロジェクト列は読み込み対象にしない', () => {
    const csv = [
      'id,name,start,end,project,分類',
      'T1,現状整理,2026-04-01,2026-04-05,案件A,task',
    ].join('\n');

    const result = service.parse(csv);

    expect(result.errors).toHaveLength(0);
    expect(result.tasks).toHaveLength(1);
    expect(result.tasks[0]?.project).toBeUndefined();
    expect(result.tasks[0]?.type).toBe('task');
  });

  /**
   * Lv1〜LvN 形式から階層タスクを生成できることを確認します。
   */
  it('Lv 列から親子階層を自動生成できる', () => {
    const csv = [
      'ID,Lv1,Lv2,Lv3,開始日,終了日,進捗率',
      'P1,設計,,,2026-04-01,2026-04-07,100',
      'T1,設計,基本設計,,2026-04-01,2026-04-05,100',
      'M1,設計,基本設計,設計レビュー,2026-04-06,2026-04-07,0',
    ].join('\n');

    const result = service.parse(csv);

    expect(result.errors).toHaveLength(0);
    expect(result.tasks).toHaveLength(3);
    const parentTask = result.tasks.find((task: { name: string }) => task.name === '設計');
    const basicDesignTask = result.tasks.find((task: { name: string }) => task.name === '基本設計');
    const reviewTask = result.tasks.find((task: { name: string }) => task.name === '設計レビュー');

    expect(parentTask?.parentId).toBeUndefined();
    expect(basicDesignTask?.parentId).toBe(parentTask?.id);
    expect(reviewTask?.parentId).toBe(basicDesignTask?.id);
  });

  /**
   * Lv 列の途中が空欄の場合はエラーとして返すことを確認します。
   */
  it('Lv 列の途中が空欄の場合はエラーとして返す', () => {
    const csv = [
      'ID,Lv1,Lv2,Lv3,開始日,終了日',
      'T1,設計,,設計レビュー,2026-04-01,2026-04-05',
    ].join('\n');

    const result = service.parse(csv);

    expect(result.tasks).toHaveLength(0);
    expect(result.errors).toHaveLength(1);
    expect(result.errors[0]?.message).toContain('左詰め');
  });

  /**
   * Lv 形式で ID 列が無い場合はエラーとして返すことを確認します。
   */
  it('Lv 形式で ID 列が無い場合はエラーとして返す', () => {
    const csv = [
      'Lv1,Lv2,開始日,終了日',
      '設計,基本設計,2026-04-01,2026-04-05',
    ].join('\n');

    const result = service.parse(csv);

    expect(result.tasks).toHaveLength(0);
    expect(result.errors).toHaveLength(1);
    expect(result.errors[0]?.message).toContain('必須列');
    expect(result.errors[0]?.message).toContain('id');
  });
});
