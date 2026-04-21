import { TestBed } from '@angular/core/testing';
import { beforeEach, describe, expect, it } from 'vitest';

import { type ImportedExcelRoundTripContext } from '../models/task-import.models';
import { TaskExcelRoundTripService } from './task-excel-roundtrip.service';

/**
 * Excel ラウンドトリップ保存サービスの単体テストです。
 */
describe('TaskExcelRoundTripService', () => {
  let service: TaskExcelRoundTripService;

  beforeEach(() => {
    TestBed.configureTestingModule({});
    service = TestBed.inject(TaskExcelRoundTripService);
  });

  /**
   * 元ブックの別シートや未読込列を残したまま、対象シートだけを書き戻せることを確認します。
   */
  it('対象シートだけを書き戻し、別シートと未読込列を維持できる', async () => {
    const exceljs = await import('exceljs');
    const workbook = new exceljs.Workbook();
    const taskSheet = workbook.addWorksheet('計画');
    const noteSheet = workbook.addWorksheet('補助');

    taskSheet.addRow(['ID', '名前', '開始日', '終了日', '未読込列']);
    taskSheet.addRow(['T1', '要件定義', new Date('2026-04-01T00:00:00'), new Date('2026-04-03T00:00:00'), 'keep-1']);
    taskSheet.addRow(['T2', '設計', new Date('2026-04-04T00:00:00'), new Date('2026-04-05T00:00:00'), 'keep-2']);
    taskSheet.getRow(2).height = 26;
    taskSheet.getCell('B2').font = { bold: true };
    taskSheet.getCell('C2').numFmt = 'yyyy-mm-dd';
    noteSheet.getCell('A1').value = 'このシートはそのまま残す';

    const workbookBuffer = await workbook.xlsx.writeBuffer();
    const context: ImportedExcelRoundTripContext = {
      sourceFileName: 'plan.xlsx',
      originalWorkbookBuffer: workbookBuffer instanceof ArrayBuffer ? workbookBuffer : new Uint8Array(workbookBuffer).slice().buffer,
      taskSheetName: '計画',
      headerRowIndex: 0,
      startColumnIndex: 0,
      endColumnIndex: 4,
      columns: [
        { field: 'id', columnIndex: 0, headerText: 'ID' },
        { field: 'name', columnIndex: 1, headerText: '名前' },
        { field: 'start', columnIndex: 2, headerText: '開始日' },
        { field: 'end', columnIndex: 3, headerText: '終了日' },
      ],
    };

    const savedBuffer = await service.buildWorkbookBuffer(context, [
      {
        fieldValues: {
          id: 'T1',
          name: '要件整理',
          start: '2026-04-02',
          end: '2026-04-06',
        },
      },
      {
        fieldValues: {
          id: 'T3',
          name: '実装',
          start: '2026-04-07',
          end: '2026-04-09',
        },
      },
    ]);

    const reloadedWorkbook = new exceljs.Workbook();
    await reloadedWorkbook.xlsx.load(savedBuffer);

    const reloadedTaskSheet = reloadedWorkbook.getWorksheet('計画');
    const reloadedNoteSheet = reloadedWorkbook.getWorksheet('補助');

    expect(reloadedNoteSheet?.getCell('A1').value).toBe('このシートはそのまま残す');
    expect(reloadedTaskSheet?.getCell('A2').value).toBe('T1');
    expect(reloadedTaskSheet?.getCell('B2').value).toBe('要件整理');
    expect(reloadedTaskSheet?.getCell('E2').value).toBe('keep-1');
    expect(reloadedTaskSheet?.getCell('A3').value).toBe('T3');
    expect(reloadedTaskSheet?.getCell('B3').value).toBe('実装');
    expect(reloadedTaskSheet?.getCell('E3').value).toBeNull();
    expect(reloadedTaskSheet?.getRow(2).height).toBe(26);
    expect(reloadedTaskSheet?.getCell('B3').font).toMatchObject({ bold: true });
  });

  /**
   * 前方行が削除されて行番号が変わっても、残ったタスクの未読込列値を保持できることを確認します。
   */
  it('前方行の削除後も未読込列を保持できる', async () => {
    const exceljs = await import('exceljs');
    const workbook = new exceljs.Workbook();
    const taskSheet = workbook.addWorksheet('計画');

    taskSheet.addRow(['補助列', 'ID', '名前', '開始日', '終了日', '未読込列']);
    taskSheet.addRow(['meta-1', 'T1', '要件定義', new Date('2026-04-01T00:00:00'), new Date('2026-04-03T00:00:00'), 'keep-1']);
    taskSheet.addRow(['meta-2', 'T2', '設計', new Date('2026-04-04T00:00:00'), new Date('2026-04-05T00:00:00'), 'keep-2']);

    const workbookBuffer = await workbook.xlsx.writeBuffer();
    const context: ImportedExcelRoundTripContext = {
      sourceFileName: 'plan.xlsx',
      originalWorkbookBuffer: workbookBuffer instanceof ArrayBuffer ? workbookBuffer : new Uint8Array(workbookBuffer).slice().buffer,
      taskSheetName: '計画',
      headerRowIndex: 0,
      startColumnIndex: 1,
      endColumnIndex: 5,
      columns: [
        { field: 'id', columnIndex: 1, headerText: 'ID' },
        { field: 'name', columnIndex: 2, headerText: '名前' },
        { field: 'start', columnIndex: 3, headerText: '開始日' },
        { field: 'end', columnIndex: 4, headerText: '終了日' },
      ],
    };

    const savedBuffer = await service.buildWorkbookBuffer(context, [
      {
        fieldValues: {
          id: 'T2',
          name: '基本設計',
          start: '2026-04-06',
          end: '2026-04-07',
        },
      },
    ]);

    const reloadedWorkbook = new exceljs.Workbook();
    await reloadedWorkbook.xlsx.load(savedBuffer);

    const reloadedTaskSheet = reloadedWorkbook.getWorksheet('計画');

    expect(reloadedTaskSheet?.getCell('A2').value).toBe('meta-2');
    expect(reloadedTaskSheet?.getCell('B2').value).toBe('T2');
    expect(reloadedTaskSheet?.getCell('C2').value).toBe('基本設計');
    expect(reloadedTaskSheet?.getCell('F2').value).toBe('keep-2');
  });

  /**
   * ID 列が無くても Lv 列で既存行を特定し、同じ形式で書き戻せることを確認します。
   */
  it('Lv 列だけでも既存行を更新できる', async () => {
    const exceljs = await import('exceljs');
    const workbook = new exceljs.Workbook();
    const taskSheet = workbook.addWorksheet('計画');

    taskSheet.addRow(['Lv1', 'Lv2', '開始日', '終了日', '未読込列']);
    taskSheet.addRow(['設計', '基本設計', new Date('2026-04-01T00:00:00'), new Date('2026-04-03T00:00:00'), 'keep-1']);

    const workbookBuffer = await workbook.xlsx.writeBuffer();
    const context: ImportedExcelRoundTripContext = {
      sourceFileName: 'plan.xlsx',
      originalWorkbookBuffer: workbookBuffer instanceof ArrayBuffer ? workbookBuffer : new Uint8Array(workbookBuffer).slice().buffer,
      taskSheetName: '計画',
      headerRowIndex: 0,
      startColumnIndex: 0,
      endColumnIndex: 4,
      columns: [
        { field: 'level1', columnIndex: 0, headerText: 'Lv1' },
        { field: 'level2', columnIndex: 1, headerText: 'Lv2' },
        { field: 'start', columnIndex: 2, headerText: '開始日' },
        { field: 'end', columnIndex: 3, headerText: '終了日' },
      ],
    };

    const savedBuffer = await service.buildWorkbookBuffer(context, [
      {
        fieldValues: {
          level1: '設計',
          level2: '基本設計',
          start: '2026-04-02',
          end: '2026-04-06',
        },
      },
    ]);

    const reloadedWorkbook = new exceljs.Workbook();
    await reloadedWorkbook.xlsx.load(savedBuffer);
    const reloadedTaskSheet = reloadedWorkbook.getWorksheet('計画');

    expect(reloadedTaskSheet?.getCell('A2').value).toBe('設計');
    expect(reloadedTaskSheet?.getCell('B2').value).toBe('基本設計');
    expect(reloadedTaskSheet?.getCell('E2').value).toBe('keep-1');
  });

});
