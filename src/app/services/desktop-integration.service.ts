import { Injectable } from '@angular/core';
import { invoke } from '@tauri-apps/api/core';

/**
 * Tauri のファイルダイアログで使用するフィルター定義です。
 */
export interface DesktopDialogFileFilter {
  /** ダイアログ上へ表示するフィルター名です。 */
  readonly name: string;

  /** 許可する拡張子一覧です。 */
  readonly extensions: readonly string[];
}

/**
 * ネイティブ保存時に使用するファイル保存オプションです。
 */
export interface DesktopSaveFileOptions {
  /** 保存ダイアログへ表示するフィルター一覧です。 */
  readonly filters?: readonly DesktopDialogFileFilter[];

  /** 出力する MIME Type です。 */
  readonly mimeType: string;
}

/**
 * Tauri 版で開いたファイルの詳細情報です。
 */
export interface DesktopOpenedFile {
  /** 画面側で利用する File オブジェクトです。 */
  readonly file: File;

  /** 元ファイルのフルパスです。 */
  readonly path: string;

  /** 元ファイル名です。 */
  readonly name: string;
}

/**
 * Rust 側のコマンドから受け取るファイル情報です。
 */
interface DesktopNativeFilePayload {
  /** 読み込んだ元ファイルのフルパスです。 */
  readonly path: string;

  /** 画面側で利用するファイル名です。 */
  readonly name: string;

  /** ファイル本体のバイト列です。 */
  readonly bytes: readonly number[];
}

/**
 * Rust 側のファイルダイアログへ渡すフィルター定義です。
 */
interface DesktopNativeFileFilter {
  /** フィルター名です。 */
  readonly name: string;

  /** 拡張子一覧です。 */
  readonly extensions: readonly string[];
}

/**
 * Web 版と Tauri 版の差分を吸収するデスクトップ連携サービスです。
 *
 * ブラウザ版では従来どおり input / Blob ダウンロードを使用し、
 * Tauri 実行時だけ Rust コマンド経由でネイティブのファイル選択・保存ダイアログを利用します。
 */
@Injectable({ providedIn: 'root' })
export class DesktopIntegrationService {
  /**
   * 現在の実行環境が Tauri かどうかを判定します。
   *
   * @returns Tauri 実行時は true
   */
  public isTauriRuntime(): boolean {
    return typeof window !== 'undefined'
      && typeof (window as Window & { __TAURI_INTERNALS__?: unknown }).__TAURI_INTERNALS__ !== 'undefined';
  }

  /**
   * タスク読込用の CSV / Excel ファイルをネイティブダイアログで選択します。
   *
   * @returns 読み込んだ File 一覧
   */
  public async openTaskFiles(): Promise<readonly File[]> {
    const openedFiles = await this.openTaskFilesWithMetadata();
    return openedFiles.map((openedFile) => openedFile.file);
  }

  /**
   * タスク読込用の CSV / Excel ファイルをネイティブダイアログで選択し、元パスも返します。
   *
   * @returns 読み込んだファイル詳細一覧
   */
  public async openTaskFilesWithMetadata(): Promise<readonly DesktopOpenedFile[]> {
    return this.openFilesWithMetadata([
      {
        name: 'CSV / Excel',
        extensions: ['csv', 'xlsx'],
      },
    ], true);
  }

  /**
   * 表示プリセット JSON ファイルをネイティブダイアログで選択します。
   *
   * @returns 選択された File。キャンセル時は null
   */
  public async openViewPresetFile(): Promise<File | null> {
    const openedFiles = await this.openFilesWithMetadata([
      {
        name: 'JSON',
        extensions: ['json'],
      },
    ], false);

    return openedFiles[0]?.file ?? null;
  }

  /**
   * テキストファイルを保存します。
   *
   * Tauri 実行時は Rust 側の保存ダイアログを使用し、
   * ブラウザ実行時は Blob ダウンロードへフォールバックします。
   *
   * @param fileName 既定の保存ファイル名
   * @param content 保存内容
   * @param options 保存オプション
   * @returns 保存を実行した場合は true、キャンセル時は false
   */
  public async saveTextFile(
    fileName: string,
    content: string,
    options: DesktopSaveFileOptions,
  ): Promise<boolean> {
    const savedPath = await this.saveTextFileAndGetPath(fileName, content, options);
    return !!savedPath;
  }

  /**
   * 保存ダイアログだけを表示し、選択された保存先パスを返します。
   *
   * Tauri 実行時はネイティブの保存ダイアログを表示し、
   * ブラウザ実行時は既定ファイル名をそのまま返します。
   *
   * @param fileName 既定の保存ファイル名
   * @param filters 保存ダイアログへ表示するフィルター一覧
   * @returns 選択された保存先パス。キャンセル時は null
   */
  public async chooseSaveFilePath(
    fileName: string,
    filters: readonly DesktopDialogFileFilter[],
  ): Promise<string | null> {
    if (this.isTauriRuntime()) {
      return await invoke<string | null>('pick_save_file_path', {
        defaultPath: fileName,
        filters: this.toNativeFilters(filters),
      });
    }

    return fileName;
  }

  /**
   * テキストファイル保存ダイアログを表示し、保存先パスを返します。
   *
   * @param fileName 既定の保存ファイル名
   * @param content 保存内容
   * @param options 保存オプション
   * @returns 保存先パス。キャンセル時は null
   */
  public async saveTextFileAndGetPath(
    fileName: string,
    content: string,
    options: DesktopSaveFileOptions,
  ): Promise<string | null> {
    if (this.isTauriRuntime()) {
      return await invoke<string | null>('save_text_file', {
        defaultPath: fileName,
        filters: this.toNativeFilters(options.filters),
        content,
      });
    }

    this.downloadBlobInBrowser(
      fileName,
      new Blob([content], { type: options.mimeType }),
    );
    return fileName;
  }

  /**
   * 既知の保存先パスへテキストを書き込みます。
   *
   * @param path 保存先パス
   * @param content 保存内容
   * @returns 保存できた場合は true
   */
  public async saveTextFileToPath(path: string, content: string): Promise<boolean> {
    if (!this.isTauriRuntime()) {
      return false;
    }

    return await invoke<boolean>('save_text_file_to_path', {
      path,
      content,
    });
  }

  /**
   * バイナリファイルを保存します。
   *
   * Tauri 実行時は Rust 側の保存ダイアログを使用し、
   * ブラウザ実行時は Blob ダウンロードへフォールバックします。
   *
   * @param fileName 既定の保存ファイル名
   * @param content 保存内容
   * @param options 保存オプション
   * @returns 保存を実行した場合は true、キャンセル時は false
   */
  public async saveBinaryFile(
    fileName: string,
    content: Uint8Array | ArrayBuffer,
    options: DesktopSaveFileOptions,
  ): Promise<boolean> {
    const savedPath = await this.saveBinaryFileAndGetPath(fileName, content, options);
    return !!savedPath;
  }

  /**
   * バイナリファイル保存ダイアログを表示し、保存先パスを返します。
   *
   * @param fileName 既定の保存ファイル名
   * @param content 保存内容
   * @param options 保存オプション
   * @returns 保存先パス。キャンセル時は null
   */
  public async saveBinaryFileAndGetPath(
    fileName: string,
    content: Uint8Array | ArrayBuffer,
    options: DesktopSaveFileOptions,
  ): Promise<string | null> {
    const fileBytes = content instanceof Uint8Array ? content : new Uint8Array(content);

    if (this.isTauriRuntime()) {
      return await invoke<string | null>('save_binary_file', {
        defaultPath: fileName,
        filters: this.toNativeFilters(options.filters),
        bytes: Array.from(fileBytes),
      });
    }

    this.downloadBlobInBrowser(
      fileName,
      new Blob([this.toArrayBuffer(fileBytes)], { type: options.mimeType }),
    );
    return fileName;
  }

  /**
   * 既知の保存先パスへバイナリファイルを書き込みます。
   *
   * @param path 保存先パス
   * @param content 保存内容
   * @returns 保存できた場合は true
   */
  public async saveBinaryFileToPath(path: string, content: Uint8Array | ArrayBuffer): Promise<boolean> {
    if (!this.isTauriRuntime()) {
      return false;
    }

    const fileBytes = content instanceof Uint8Array ? content : new Uint8Array(content);

    return await invoke<boolean>('save_binary_file_to_path', {
      path,
      bytes: Array.from(fileBytes),
    });
  }



  /**
   * ネイティブの情報ダイアログを表示します。
   *
   * Tauri 実行時は Rust 側のネイティブダイアログを使用し、
   * ブラウザ実行時は window.alert へフォールバックします。
   *
   * @param title ダイアログタイトル
   * @param message 表示本文
   */
  public async showInfoDialog(title: string, message: string): Promise<void> {
    if (this.isTauriRuntime()) {
      await invoke<boolean>('show_info_dialog', {
        title,
        message,
      });
      return;
    }

    window.alert(`${title}

${message}`);
  }

  /**
   * 指定したテキストをクリップボードへ書き込みます。
   *
   * @param text クリップボードへ書き込む文字列
   */
  public async writeClipboardText(text: string): Promise<void> {
    if (!navigator.clipboard?.writeText) {
      throw new Error('この環境ではクリップボードへの書き込みを利用できません。');
    }

    await navigator.clipboard.writeText(text);
  }

  /**
   * クリップボードからテキストを読み込みます。
   *
   * @returns クリップボード上の文字列
   */
  public async readClipboardText(): Promise<string> {
    if (!navigator.clipboard?.readText) {
      throw new Error('この環境ではクリップボードの読み込みを利用できません。');
    }

    return await navigator.clipboard.readText();
  }

  /**
   * 指定した拡張子フィルターでファイルを選択します。
   *
   * @param filters ダイアログフィルター一覧
   * @param multiple 複数選択可否
   * @returns 読み込んだファイル詳細一覧
   */
  private async openFilesWithMetadata(
    filters: readonly DesktopDialogFileFilter[],
    multiple: boolean,
  ): Promise<readonly DesktopOpenedFile[]> {
    // ブラウザ実行時に誤って呼ばれた場合は空配列を返します。
    if (!this.isTauriRuntime()) {
      return [];
    }

    const loadedFiles = await invoke<DesktopNativeFilePayload[]>('open_files', {
      filters: this.toNativeFilters(filters),
      multiple,
    });

    return loadedFiles.map((file) => ({
      file: this.toWebFile(file),
      path: file.path,
      name: file.name,
    }));
  }

  /**
   * Rust 側から受け取ったファイル情報を Web 標準の File オブジェクトへ変換します。
   *
   * @param payload Rust 側のファイル情報
   * @returns File オブジェクト
   */
  private toWebFile(payload: DesktopNativeFilePayload): File {
    const normalizedBytes = new Uint8Array(payload.bytes);
    return new File([this.toArrayBuffer(normalizedBytes)], payload.name);
  }

  /**
   * Uint8Array をブラウザ API へ安全に渡せる ArrayBuffer へコピー変換します。
   *
   * @param bytes 変換対象バイト列
   * @returns ArrayBuffer
   */
  private toArrayBuffer(bytes: Uint8Array): ArrayBuffer {
    const buffer = new ArrayBuffer(bytes.byteLength);
    new Uint8Array(buffer).set(bytes);
    return buffer;
  }

  /**
   * ブラウザのダウンロード機能を使って Blob を保存します。
   *
   * @param fileName ダウンロード時のファイル名
   * @param blob 保存対象 Blob
   */
  private downloadBlobInBrowser(fileName: string, blob: Blob): void {
    const objectUrl = URL.createObjectURL(blob);
    const downloadLink = document.createElement('a');

    downloadLink.href = objectUrl;
    downloadLink.download = fileName;
    downloadLink.style.display = 'none';
    document.body.appendChild(downloadLink);
    downloadLink.click();
    downloadLink.remove();
    URL.revokeObjectURL(objectUrl);
  }

  /**
   * 画面側のフィルター定義を Rust 側へ渡す形式へ変換します。
   *
   * @param filters 画面側のフィルター定義
   * @returns Rust 側のダイアログへ渡すフィルター
   */
  private toNativeFilters(filters: readonly DesktopDialogFileFilter[] | undefined): readonly DesktopNativeFileFilter[] {
    if (!filters || filters.length === 0) {
      return [];
    }

    return filters.map((filter) => ({
      name: filter.name,
      extensions: [...filter.extensions],
    }));
  }
}
