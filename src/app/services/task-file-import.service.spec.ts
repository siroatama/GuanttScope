import { TestBed } from '@angular/core/testing';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

import { ExcelTableReaderService } from './excel-table-reader.service';
import { TaskFileImportService } from './task-file-import.service';

/**
 * ファイル取り込みファサードの単体テストです。
 */
describe('TaskFileImportService', () => {
  let service: TaskFileImportService;
  let excelTableReaderServiceMock: { readFile: ReturnType<typeof vi.fn>; listSheetNames: ReturnType<typeof vi.fn>; readSheetTableRows: ReturnType<typeof vi.fn> };
  let consoleErrorSpy: ReturnType<typeof vi.spyOn>;

  beforeEach(() => {
    excelTableReaderServiceMock = {
      readFile: vi.fn(),
      listSheetNames: vi.fn(),
      readSheetTableRows: vi.fn(),
    };

    TestBed.configureTestingModule({
      providers: [
        TaskFileImportService,
        {
          provide: ExcelTableReaderService,
          useValue: excelTableReaderServiceMock,
        },
      ],
    });

    service = TestBed.inject(TaskFileImportService);
    consoleErrorSpy = vi.spyOn(console, 'error').mockImplementation(() => undefined);
  });

  afterEach(() => {
    consoleErrorSpy.mockRestore();
  });

  /**
   * CSV ファイル名を判定できることを確認します。
   */
  it('拡張子から CSV と Excel を判定できる', () => {
    expect(service.detectFileType('tasks.csv')).toBe('csv');
    expect(service.detectFileType('schedule.xlsx')).toBe('excel');
    expect(service.detectFileType('notes.txt')).toBeNull();
  });

  /**
   * CSV はそのまま文字列として読み込めることを確認します。
   */
  it('CSV ファイルをそのまま読み込める', async () => {
    const csvText = 'id,name,start,end\nT1,開始,2026-04-01,2026-04-02';
    const file = {
      name: 'tasks.csv',
      text: vi.fn().mockResolvedValue(csvText),
    } as unknown as File;

    const result = await service.importFiles([file]);

    expect(result.success).toBe(true);
    if (!result.success) {
      throw new Error('unexpected failure');
    }
    expect(result.sources).toEqual([
      {
        sourceName: 'tasks.csv',
        csvText,
        sourceType: 'csv',
        formatProfile: {
          style: 'standard',
          headers: ['id', 'name', 'start', 'end'],
        },
      },
    ]);
    expect(excelTableReaderServiceMock.readFile).not.toHaveBeenCalled();
  });

  /**
   * Excel は専用サービス経由で読み込めることを確認します。
   */
  it('Excel ファイルを専用サービス経由で読み込める', async () => {
    const file = {
      name: 'tasks.xlsx',
    } as unknown as File;
    excelTableReaderServiceMock.readFile.mockResolvedValue({
      sourceName: 'tasks.xlsx',
      csvText: 'id,name,start,end\nT1,要件定義,2026-04-01,2026-04-10',
      sourceType: 'excel',
    });

    const result = await service.importFiles([file]);

    expect(result.success).toBe(true);
    if (!result.success) {
      throw new Error('unexpected failure');
    }
    expect(result.sources[0]?.sourceType).toBe('excel');
    expect(excelTableReaderServiceMock.readFile).toHaveBeenCalledWith(file, { sheetName: undefined });
  });


  /**
   * Excel 取り込み時に表示プリセットシートも追加で取得できることを確認します。
   */
  it('Excel ファイルの表示プリセットシートを追加で読み込める', async () => {
    const file = {
      name: 'tasks.xlsx',
    } as unknown as File;
    excelTableReaderServiceMock.readFile.mockResolvedValue({
      sourceName: 'tasks.xlsx / タスク一覧',
      csvText: 'id,name,start,end\nT1,要件定義,2026-04-01,2026-04-10',
      sourceType: 'excel',
    });
    excelTableReaderServiceMock.readSheetTableRows.mockResolvedValue([
      ['既定', 'id', '名前'],
      [true, 'preset-1', '管理向け'],
    ]);

    const result = await service.importFiles([file], new Map([[file, {
      taskSheetName: 'タスク一覧',
      viewPresetSheetName: '表示プリセット',
    }]]));

    expect(result.success).toBe(true);
    if (!result.success) {
      throw new Error('unexpected failure');
    }
    expect(excelTableReaderServiceMock.readFile).toHaveBeenCalledWith(file, { sheetName: 'タスク一覧' });
    expect(excelTableReaderServiceMock.readSheetTableRows).toHaveBeenCalledWith(file, { sheetName: '表示プリセット' });
    expect(result.viewPresetSheetSources).toEqual([
      {
        sourceName: 'tasks.xlsx / 表示プリセット',
        rows: [
          ['既定', 'id', '名前'],
          [true, 'preset-1', '管理向け'],
        ],
      },
    ]);
  });

  /**
   * Excel シート名一覧は専用サービス経由で取得できることを確認します。
   */
  it('Excel シート名一覧を取得できる', async () => {
    const file = {
      name: 'tasks.xlsx',
    } as unknown as File;
    excelTableReaderServiceMock.listSheetNames.mockResolvedValue(['計画', '進捗']);

    await expect(service.listExcelSheetNames(file)).resolves.toEqual(['計画', '進捗']);
  });

  /**
   * 非対応拡張子はエラーにすることを確認します。
   */
  it('非対応拡張子はエラーにする', async () => {
    const file = {
      name: 'tasks.xlsm',
    } as unknown as File;

    const result = await service.importFiles([file]);

    expect(result.success).toBe(false);
    if (result.success) {
      throw new Error('unexpected success');
    }
    expect(result.errorMessages[0]).toContain('対応していないファイル形式です');
  });

  /**
   * Excel 読み込み失敗時のメッセージを確認します。
   */
  it('Excel 読み込み失敗時はファイル種別に応じたエラーメッセージを返す', async () => {
    const file = {
      name: 'tasks.xlsx',
    } as unknown as File;
    excelTableReaderServiceMock.readFile.mockRejectedValue(new Error('broken workbook'));

    const result = await service.importFiles([file]);

    expect(result.success).toBe(false);
    if (result.success) {
      throw new Error('unexpected success');
    }
    expect(result.errorMessages[0]).toContain('Excel ファイルの読み込みに失敗しました');
    expect(result.errorMessages[0]).toContain('broken workbook');
    expect(consoleErrorSpy).toHaveBeenCalled();
  });
});
