import { TestBed } from '@angular/core/testing';
import { beforeEach, describe, expect, it, vi } from 'vitest';

import {
  TaskExcelExportService,
  type TaskExcelWorkbookDefinition,
} from './task-excel-export.service';

/**
 * Excel 出力サービスの単体テストです。
 */
describe('TaskExcelExportService', () => {
  let service: TaskExcelExportService;

  beforeEach(() => {
    TestBed.configureTestingModule({});
    service = TestBed.inject(TaskExcelExportService);
  });

  /**
   * 日付セルやプルダウン候補を含むワークブックを生成できることを確認します。
   */
  it('日付セルとプルダウン候補を含む Excel ワークブックを生成できる', async () => {
    const workbookDefinition: TaskExcelWorkbookDefinition = {
      sheetName: 'タスク一覧',
      columns: [
        { header: '背景色', width: 16, validationOptions: ['', '青', '緑'] },
        { header: '開始日', width: 14 },
        { header: 'メモ', width: 24 },
      ],
      headerCells: [
        { value: '背景色', valueType: 'text' },
        { value: '開始日', valueType: 'text' },
        { value: 'メモ', valueType: 'text' },
      ],
      dataRows: [
        [
          { value: '青', valueType: 'text' },
          { value: new Date(2026, 3, 1), valueType: 'date' },
          { value: '改行\nあり', valueType: 'text', wrap: true },
        ],
      ],
    };

    const workbookBuffer = await (service as unknown as { buildWorkbookBuffer: (definition: TaskExcelWorkbookDefinition) => Promise<ArrayBuffer> })
      .buildWorkbookBuffer(workbookDefinition);
    const exceljs = await import('exceljs');
    const workbook = new exceljs.Workbook();
    await workbook.xlsx.load(workbookBuffer);
    const worksheet = workbook.getWorksheet('タスク一覧');
    const validationWorksheet = workbook.getWorksheet('_選択肢');

    expect(worksheet).toBeDefined();
    expect(validationWorksheet?.state).toBe('veryHidden');
    expect(worksheet?.getCell('A1').value).toBe('背景色');
    expect(worksheet?.getCell('B2').value).toBeInstanceOf(Date);
    expect(worksheet?.getCell('B2').numFmt).toBe('yyyy-mm-dd');
    expect(worksheet?.getCell('C2').alignment).toMatchObject({ wrapText: true });
    expect(worksheet?.getCell('A2').dataValidation).toMatchObject({
      type: 'list',
      allowBlank: true,
    });
    expect(worksheet?.getCell('A2').dataValidation.formulae?.[0]).toContain("'_選択肢'!");
    expect(validationWorksheet?.getCell('A2').value).toBe('青');
  });

  /**
   * ダウンロード処理が xlsx バッファ生成と保存処理を順番に呼ぶことを確認します。
   */
  it('ダウンロード時にワークブック生成後の保存処理を呼び出せる', async () => {
    const workbookDefinition: TaskExcelWorkbookDefinition = {
      sheetName: 'タスク一覧',
      columns: [
        { header: 'ID', width: 16 },
      ],
      headerCells: [
        { value: 'ID', valueType: 'text' },
      ],
      dataRows: [
        [{ value: 'T1', valueType: 'text' }],
      ],
    };

    const buildWorkbookBufferSpy = vi
      .spyOn(service as unknown as { buildWorkbookBuffer: (definition: TaskExcelWorkbookDefinition) => Promise<ArrayBuffer> }, 'buildWorkbookBuffer')
      .mockResolvedValue(new ArrayBuffer(8));
    const downloadBufferAsFileSpy = vi
      .spyOn(service as unknown as { downloadBufferAsFile: (fileName: string, workbookBuffer: ArrayBuffer) => Promise<void> }, 'downloadBufferAsFile')
      .mockResolvedValue(undefined);

    await service.downloadWorkbook('tasks.xlsx', workbookDefinition);

    expect(buildWorkbookBufferSpy).toHaveBeenCalledWith(workbookDefinition);
    expect(downloadBufferAsFileSpy).toHaveBeenCalledWith('tasks.xlsx', expect.any(ArrayBuffer));
  });
});
