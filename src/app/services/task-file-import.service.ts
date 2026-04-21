import { Injectable } from '@angular/core';

import {
  type ExcelImportSheetSelection,
  type ImportedTaskSource,
  type ImportedTaskSourceFormatProfile,
  type ImportedViewPresetSheetSource,
  type SupportedTaskImportFileType,
  type TaskFileImportResult,
} from '../models/task-import.models';
import { ExcelTableReaderService } from './excel-table-reader.service';

/**
 * CSV / Excel の違いを吸収し、画面側へ共通の取り込み結果を返すサービスです。
 */
@Injectable({ providedIn: 'root' })
export class TaskFileImportService {
  /**
   * @param excelTableReaderService Excel 読み込みサービス
   */
  public constructor(
    private readonly excelTableReaderService: ExcelTableReaderService,
  ) {}

  /**
   * 選択されたファイル一覧を読み込み、CSV 解析向けソース一覧へ変換します。
   *
   * @param files 読み込み対象ファイル一覧
   * @returns 取り込み結果
   */
  public async importFiles(
    files: ReadonlyArray<File>,
    excelSheetSelections: ReadonlyMap<File, string | ExcelImportSheetSelection> = new Map<File, string | ExcelImportSheetSelection>(),
  ): Promise<TaskFileImportResult> {
    // 未選択時は画面側で何もしない想定ですが、防御的に失敗結果を返します。
    if (files.length === 0) {
      return {
        success: false,
        errorMessages: ['ファイルが選択されていません。'],
        warnings: [],
      };
    }

    const sources: ImportedTaskSource[] = [];
    const viewPresetSheetSources: ImportedViewPresetSheetSource[] = [];

    // 選択順に各ファイルを読み込みます。
    for (const file of files) {
      const fileType = this.detectFileType(file.name);

      if (!fileType) {
        return {
          success: false,
          errorMessages: [
            `${file.name}: 対応していないファイル形式です。CSV または Excel（.xlsx）を選択してください。`,
          ],
          warnings: [],
        };
      }

      try {
        if (fileType === 'csv') {
          // CSV はそのまま文字列として読み込みます。
          const csvText = await file.text();
          sources.push({
            sourceName: file.name,
            csvText,
            sourceType: 'csv',
            formatProfile: this.buildCsvFormatProfile(csvText),
          });
        } else {
          // Excel は選択されたシートをタスク一覧として読み込みます。
          const selection = excelSheetSelections.get(file);
          const taskSheetName = this.resolveTaskSheetName(selection);
          const viewPresetSheetName = this.resolveViewPresetSheetName(selection);

          sources.push(await this.excelTableReaderService.readFile(file, { sheetName: taskSheetName || undefined }));

          // 表示プリセットシートが指定されている場合のみ、別用途として表行一覧を保持します。
          if (viewPresetSheetName) {
            viewPresetSheetSources.push({
              sourceName: `${file.name} / ${viewPresetSheetName}`,
              rows: await this.excelTableReaderService.readSheetTableRows(file, { sheetName: viewPresetSheetName }),
            });
          }
        }
      } catch (error: unknown) {
        console.error(`ファイル読み込みに失敗しました: ${file.name}`, error);

        return {
          success: false,
          errorMessages: [this.buildReadErrorMessage(file.name, fileType, error)],
          warnings: [],
        };
      }
    }

    return {
      success: true,
      sources,
      warnings: [],
      viewPresetSheetSources,
    };
  }

  /**
   * Excel ファイルに含まれるシート名一覧を取得します。
   *
   * @param file 読み込み対象ファイル
   * @returns シート名一覧
   */
  public async listExcelSheetNames(file: File): Promise<readonly string[]> {
    return this.excelTableReaderService.listSheetNames(file);
  }

  /**
   * Excel 取り込み設定からタスクシート名を解決します。
   *
   * @param selection シート選択内容
   * @returns タスクシート名。未指定時は空文字列
   */
  private resolveTaskSheetName(selection: string | ExcelImportSheetSelection | undefined): string {
    if (typeof selection === 'string') {
      return selection.trim();
    }

    return selection?.taskSheetName?.trim() ?? '';
  }

  /**
   * Excel 取り込み設定から表示プリセットシート名を解決します。
   *
   * @param selection シート選択内容
   * @returns 表示プリセットシート名。未指定時は空文字列
   */
  private resolveViewPresetSheetName(selection: string | ExcelImportSheetSelection | undefined): string {
    if (!selection || typeof selection === 'string') {
      return '';
    }

    return selection.viewPresetSheetName?.trim() ?? '';
  }


  /**
   * CSV 先頭行から読み込み形式プロファイルを構築します。
   *
   * @param csvText 元 CSV 文字列
   * @returns 形式プロファイル
   */
  private buildCsvFormatProfile(csvText: string): ImportedTaskSourceFormatProfile {
    const headers = this.parseCsvHeaderRow(csvText);
    const levelHeaders = headers.filter((header) => this.isLevelHeader(header));

    return levelHeaders.length > 0
      ? {
          style: 'levelHierarchy',
          headers,
          levelHeaders,
        }
      : {
          style: 'standard',
          headers,
        };
  }

  /**
   * CSV の先頭行だけを簡易解析し、見出し一覧を返します。
   *
   * @param csvText 元 CSV 文字列
   * @returns 見出し一覧
   */
  private parseCsvHeaderRow(csvText: string): readonly string[] {
    const normalizedText = csvText.replace(/^﻿/, '').replace(/\r\n/g, '\n').replace(/\r/g, '\n');
    const headerCells: string[] = [];
    let currentCell = '';
    let inQuotes = false;

    for (let index = 0; index < normalizedText.length; index += 1) {
      const currentChar = normalizedText[index];
      const nextChar = normalizedText[index + 1];

      if (currentChar === '"') {
        if (inQuotes && nextChar === '"') {
          currentCell += '"';
          index += 1;
          continue;
        }

        inQuotes = !inQuotes;
        continue;
      }

      if (currentChar === ',' && !inQuotes) {
        headerCells.push(currentCell.trim());
        currentCell = '';
        continue;
      }

      if (currentChar === '\n' && !inQuotes) {
        headerCells.push(currentCell.trim());
        return headerCells;
      }

      currentCell += currentChar;
    }

    if (currentCell.length > 0 || headerCells.length > 0) {
      headerCells.push(currentCell.trim());
    }

    return headerCells;
  }

  /**
   * 見出しが Lv 形式かどうかを判定します。
   *
   * @param header 見出し文字列
   * @returns Lv 形式の場合は true
   */
  private isLevelHeader(header: string): boolean {
    const normalizedHeader = header.trim().toLowerCase().replace(/[\s_-]+/g, '');
    return /^(?:lv|level|l|階層)(10|[1-9])$/u.test(normalizedHeader);
  }

  /**
   * ファイル名から対応している入力形式を判定します。
   *
   * @param fileName ファイル名
   * @returns 判定結果。非対応時は null
   */
  public detectFileType(fileName: string): SupportedTaskImportFileType | null {
    const normalizedFileName = fileName.trim().toLowerCase();

    if (normalizedFileName.endsWith('.csv')) {
      return 'csv';
    }

    if (normalizedFileName.endsWith('.xlsx')) {
      return 'excel';
    }

    return null;
  }

  /**
   * 読み込み失敗時の画面表示メッセージを組み立てます。
   *
   * @param fileName 元ファイル名
   * @param fileType ファイル種別
   * @returns 画面表示メッセージ
   */
  private buildReadErrorMessage(
    fileName: string,
    fileType: SupportedTaskImportFileType,
    error: unknown,
  ): string {
    const detailMessage = this.extractErrorMessage(error);
    const detailSuffix = detailMessage ? ` 詳細: ${detailMessage}` : '';

    if (fileType === 'excel') {
      return `${fileName}: Excel ファイルの読み込みに失敗しました。対象シートの内容とファイル形式を確認してください。${detailSuffix}`;
    }

    return `${fileName}: CSV ファイルの読み込みに失敗しました。${detailSuffix}`;
  }

  /**
   * 例外オブジェクトから詳細メッセージを抽出します。
   *
   * @param error 発生した例外
   * @returns 詳細メッセージ
   */
  private extractErrorMessage(error: unknown): string {
    if (error instanceof Error) {
      return typeof error.message === 'string' ? error.message.trim() : '';
    }

    if (typeof error === 'string') {
      return error.trim();
    }

    if (error && typeof error === 'object' && 'message' in error) {
      const message = (error as { message?: unknown }).message;
      return typeof message === 'string' ? message.trim() : '';
    }

    return '';
  }
}
