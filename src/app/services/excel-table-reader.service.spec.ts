import { TestBed } from '@angular/core/testing';
import { beforeEach, describe, expect, it, vi } from 'vitest';

import { ExcelTableReaderService } from './excel-table-reader.service';

/**
 * Excel 読み込みサービスの単体テストです。
 */
describe('ExcelTableReaderService', () => {
  let service: ExcelTableReaderService;

  beforeEach(() => {
    TestBed.configureTestingModule({});
    service = TestBed.inject(ExcelTableReaderService);
  });

  /**
   * 指定シートを CSV 解析向け文字列へ変換できることを確認します。
   */
  it('指定シートを CSV 解析向け文字列へ変換できる', async () => {
    vi.spyOn(service as unknown as { readWorkbookSheets: () => Promise<unknown> }, 'readWorkbookSheets').mockResolvedValue([
      {
        sheet: '概要',
        data: [
          ['名前', '開始日', '終了日'],
          ['準備', new Date(2026, 3, 1), new Date(2026, 3, 3)],
        ],
      },
      {
        sheet: '詳細',
        data: [
          ['名前', '開始日', '終了日', 'コメント'],
          ['要件定義', new Date(2026, 3, 1), new Date(2026, 3, 10), '改行\nあり'],
        ],
      },
    ]);

    const result = await service.readArrayBuffer(new ArrayBuffer(8), 'tasks.xlsx', { sheetName: '詳細' });

    expect(result.sourceName).toBe('tasks.xlsx / 詳細');
    expect(result.sourceType).toBe('excel');
    expect(result.csvText).toContain('名前,開始日,終了日,コメント');
    expect(result.csvText).toContain('要件定義,2026-04-01,2026-04-10,"改行\nあり"');
  });



  /**
   * ヘッダーが 2 行目・2 列目から始まる表でも取り込めることを確認します。
   */
  it('ヘッダー開始位置を自動検出して 2 行目・2 列目の表を取り込める', async () => {
    vi.spyOn(service as unknown as { readWorkbookSheets: () => Promise<unknown> }, 'readWorkbookSheets').mockResolvedValue([
      {
        sheet: '計画',
        data: [
          ['説明', 'このシートは案件Aの計画です'],
          ['メモ', 'id', '名前', '開始日', '終了日', '進捗率'],
          ['注記', 'T1', '要件定義', new Date(2026, 3, 1), new Date(2026, 3, 10), 35],
          ['注記', 'T2', '基本設計', new Date(2026, 3, 11), new Date(2026, 3, 20), 0],
        ],
      },
    ]);

    const result = await service.readArrayBuffer(new ArrayBuffer(8), 'tasks.xlsx');

    expect(result.csvText).toBe([
      'id,名前,開始日,終了日,進捗率',
      'T1,要件定義,2026-04-01,2026-04-10,35',
      'T2,基本設計,2026-04-11,2026-04-20,0',
    ].join('\n'));
  });

  /**
   * Excel の日付セルを YYYY-MM-DD 形式へ変換できることを確認します。
   */
  it('Excel の日付セルを YYYY-MM-DD 形式へ変換できる', async () => {
    vi.spyOn(service as unknown as { readWorkbookSheets: () => Promise<unknown> }, 'readWorkbookSheets').mockResolvedValue([
      {
        sheet: '日付確認',
        data: [
          ['id', '名前', '開始日', '終了日'],
          ['T1', '要件定義', new Date(2026, 3, 1), new Date(2026, 3, 10)],
        ],
      },
    ]);

    const result = await service.readArrayBuffer(new ArrayBuffer(8), 'tasks.xlsx');

    expect(result.csvText).toContain('T1,要件定義,2026-04-01,2026-04-10');
  });

  /**
   * 数式の結果として読み取られた値を、そのまま CSV へ出力できることを確認します。
   * 本サービス自身は Excel 数式を評価せず、読み取りライブラリが返した値を採用します。
   */
  it('数式の結果として読み取られた値をそのまま出力できる', async () => {
    vi.spyOn(service as unknown as { readWorkbookSheets: () => Promise<unknown> }, 'readWorkbookSheets').mockResolvedValue([
      {
        sheet: '値確認',
        data: [
          ['id', '名前', '工数', '進捗率'],
          ['T1', '開発', 15, 80],
        ],
      },
    ]);

    const result = await service.readArrayBuffer(new ArrayBuffer(8), 'tasks.xlsx');

    expect(result.csvText).toContain('T1,開発,15,80');
  });

  /**
   * 数式文字列そのものは評価せず、文字列として扱うことを確認します。
   */
  it('数式文字列そのものは評価せず文字列として扱う', async () => {
    vi.spyOn(service as unknown as { readWorkbookSheets: () => Promise<unknown> }, 'readWorkbookSheets').mockResolvedValue([
      {
        sheet: '文字列確認',
        data: [
          ['id', '名前', 'メモ'],
          ['T1', '開発', '=SUM(1,2)'],
        ],
      },
    ]);

    const result = await service.readArrayBuffer(new ArrayBuffer(8), 'tasks.xlsx');

    expect(result.csvText).toContain('T1,開発,"=SUM(1,2)"');
  });



  /**
   * 廃止した project 列はラウンドトリップ更新対象として認識しないことを確認します。
   */
  it('プロジェクト列はラウンドトリップ更新対象にしない', async () => {
    vi.spyOn(service as unknown as { readWorkbookSheets: () => Promise<unknown> }, 'readWorkbookSheets').mockResolvedValue([
      {
        sheet: '計画',
        data: [
          ['id', '名前', '開始日', '終了日', 'プロジェクト名'],
          ['T1', '要件定義', new Date(2026, 3, 1), new Date(2026, 3, 10), '案件A'],
        ],
      },
    ]);

    const result = await service.readArrayBuffer(new ArrayBuffer(8), 'tasks.xlsx');

    expect(result.excelRoundTripContext?.columns.map((column) => column.field)).toEqual(['id', 'name', 'start', 'end']);
    expect(result.csvText).toContain('id,名前,開始日,終了日,プロジェクト名');
  });

  /**
   * シート名一覧を取得できることを確認します。
   */
  it('シート名一覧を取得できる', async () => {
    vi.spyOn(service as unknown as { readWorkbookSheets: () => Promise<unknown> }, 'readWorkbookSheets').mockResolvedValue([
      { sheet: '概要', data: [] },
      { sheet: '進捗', data: [] },
    ]);

    await expect(service.listSheetNames({ name: 'tasks.xlsx' } as File)).resolves.toEqual(['概要', '進捗']);
  });

  /**
   * 存在しないシート指定時はエラーにすることを確認します。
   */
  it('存在しないシート指定時はエラーにする', async () => {
    vi.spyOn(service as unknown as { readWorkbookSheets: () => Promise<unknown> }, 'readWorkbookSheets').mockResolvedValue([
      { sheet: '概要', data: [['名前'], ['準備']] },
    ]);

    await expect(service.readArrayBuffer(new ArrayBuffer(8), 'tasks.xlsx', { sheetName: '詳細' })).rejects.toThrowError(
      '指定されたシート「詳細」が見つかりません。',
    );
  });

  /**
   * 壊れた Excel バイナリは解析エラーになることを確認します。
   */
  it('壊れた Excel バイナリはエラーにする', async () => {
    vi.spyOn(service as unknown as { readWorkbookSheets: () => Promise<unknown> }, 'readWorkbookSheets').mockRejectedValue(new Error('broken workbook'));

    await expect(service.readArrayBuffer(new ArrayBuffer(0), 'broken.xlsx')).rejects.toThrowError(
      'Excel ファイルを解析できませんでした。詳細: broken workbook',
    );
  });

  /**
   * シートに行が存在しない場合はエラーになることを確認します。
   */
  it('空ブックはエラーにする', async () => {
    vi.spyOn(service as unknown as { readWorkbookSheets: () => Promise<unknown> }, 'readWorkbookSheets').mockResolvedValue([]);

    await expect(service.readArrayBuffer(new ArrayBuffer(8), 'empty.xlsx')).rejects.toThrowError(
      'Excel ファイルに読み込み可能なシートがありません。',
    );
  });

  /**
   * Lv 形式の表でも開始位置を検出し、形式プロファイルとラウンドトリップ列を保持できることを確認します。
   */
  it('Lv 形式の Excel 表を取り込める', async () => {
    vi.spyOn(service as unknown as { readWorkbookSheets: () => Promise<unknown> }, 'readWorkbookSheets').mockResolvedValue([
      {
        sheet: '計画',
        data: [
          ['メモ', 'ID', 'Lv1', 'Lv2', '開始日', '終了日'],
          ['note', 'T1', '設計', '基本設計', new Date(2026, 3, 1), new Date(2026, 3, 5)],
        ],
      },
    ]);

    const result = await service.readArrayBuffer(new ArrayBuffer(8), 'tasks.xlsx');

    expect(result.formatProfile?.style).toBe('levelHierarchy');
    expect(result.formatProfile?.levelHeaders).toEqual(['Lv1', 'Lv2']);
    expect(result.excelRoundTripContext?.columns.map((column: { field: string }) => column.field)).toEqual(['id', 'level1', 'level2', 'start', 'end']);
  });

});
