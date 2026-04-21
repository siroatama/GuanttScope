#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]

use rfd::{FileDialog, MessageButtons, MessageDialog, MessageLevel};
use serde::{Deserialize, Serialize};
use std::fs;
use std::path::Path;

/**
 * ネイティブファイルダイアログで使用するフィルター定義です。
 */
#[derive(Clone, Debug, Deserialize)]
struct DesktopDialogFileFilter {
    /** ダイアログへ表示するフィルター名です。 */
    name: String,

    /** 許可する拡張子一覧です。 */
    extensions: Vec<String>,
}

/**
 * フロントエンドへ返却するファイル内容です。
 */
#[derive(Debug, Serialize)]
struct DesktopFilePayload {
    /** 選択された元ファイルのフルパスです。 */
    path: String,

    /** フロントエンドで扱いやすいファイル名です。 */
    name: String,

    /** ファイル本体のバイト列です。 */
    bytes: Vec<u8>,
}

/**
 * 指定されたフィルター定義を rfd のダイアログへ適用します。
 *
 * @param dialog 適用対象のダイアログ
 * @param filters 適用するフィルター一覧
 * @returns フィルター適用後のダイアログ
 */
fn apply_filters(mut dialog: FileDialog, filters: &[DesktopDialogFileFilter]) -> FileDialog {
    for filter in filters {
        let extensions = filter.extensions.iter().map(String::as_str).collect::<Vec<_>>();
        dialog = dialog.add_filter(&filter.name, &extensions);
    }

    dialog
}

/**
 * 保存ダイアログの初期表示パスを適用します。
 *
 * @param dialog 適用対象ダイアログ
 * @param default_path 初期表示するパス
 * @returns パス適用後のダイアログ
 */
fn apply_default_path(mut dialog: FileDialog, default_path: Option<String>) -> FileDialog {
    if let Some(path) = default_path {
        dialog = dialog.set_file_name(&path);
    }

    dialog
}

/**
 * パスからファイル情報を読み込み、フロントエンド向けの構造へ変換します。
 *
 * @param path 読み込むファイルパス
 * @returns フロントエンドへ返却するファイル情報
 */
fn to_file_payload(path: &Path) -> Result<DesktopFilePayload, String> {
    let bytes = fs::read(path).map_err(|error| format!("ファイルの読込に失敗しました: {error}"))?;
    let file_name = path
        .file_name()
        .and_then(|value| value.to_str())
        .unwrap_or("download")
        .to_string();

    Ok(DesktopFilePayload {
        path: path.to_string_lossy().to_string(),
        name: file_name,
        bytes,
    })
}

/**
 * ファイルを開くネイティブダイアログを表示し、選択したファイル内容を返却します。
 *
 * @param filters 許可する拡張子フィルター
 * @param multiple 複数選択可否
 * @returns 読み込んだファイル一覧
 */
#[tauri::command]
fn open_files(filters: Vec<DesktopDialogFileFilter>, multiple: bool) -> Result<Vec<DesktopFilePayload>, String> {
    let dialog = apply_filters(FileDialog::new(), &filters);

    if multiple {
        let selected_files = dialog.pick_files().unwrap_or_default();
        return selected_files
            .iter()
            .map(|path| to_file_payload(path.as_path()))
            .collect();
    }

    match dialog.pick_file() {
        Some(path) => Ok(vec![to_file_payload(path.as_path())?]),
        None => Ok(Vec::new()),
    }
}


/**
 * 保存先パス選択用のネイティブダイアログを表示し、選択されたパスを返却します。
 *
 * @param default_path 既定の保存ファイル名
 * @param filters 保存対象の拡張子フィルター
 * @returns 選択された保存先パス。キャンセル時は null
 */
#[tauri::command]
fn pick_save_file_path(
    default_path: Option<String>,
    filters: Vec<DesktopDialogFileFilter>,
) -> Result<Option<String>, String> {
    let dialog = apply_default_path(apply_filters(FileDialog::new(), &filters), default_path);

    match dialog.save_file() {
        Some(path) => Ok(Some(path.to_string_lossy().to_string())),
        None => Ok(None),
    }
}

/**
 * テキストファイル保存用のネイティブダイアログを表示し、選択されたパスへ書き込みます。
 *
 * @param default_path 既定の保存ファイル名
 * @param filters 保存対象の拡張子フィルター
 * @param content 保存するテキスト
 * @returns 保存した場合は true、キャンセル時は false
 */
#[tauri::command]
fn save_text_file(
    default_path: Option<String>,
    filters: Vec<DesktopDialogFileFilter>,
    content: String,
) -> Result<Option<String>, String> {
    let dialog = apply_default_path(apply_filters(FileDialog::new(), &filters), default_path);

    match dialog.save_file() {
        Some(path) => {
            fs::write(&path, content).map_err(|error| format!("テキストファイルの保存に失敗しました: {error}"))?;
            Ok(Some(path.to_string_lossy().to_string()))
        }
        None => Ok(None),
    }
}

/**
 * バイナリファイル保存用のネイティブダイアログを表示し、選択されたパスへ書き込みます。
 *
 * @param default_path 既定の保存ファイル名
 * @param filters 保存対象の拡張子フィルター
 * @param bytes 保存するバイト列
 * @returns 保存した場合は true、キャンセル時は false
 */
#[tauri::command]
fn save_binary_file(
    default_path: Option<String>,
    filters: Vec<DesktopDialogFileFilter>,
    bytes: Vec<u8>,
) -> Result<Option<String>, String> {
    let dialog = apply_default_path(apply_filters(FileDialog::new(), &filters), default_path);

    match dialog.save_file() {
        Some(path) => {
            fs::write(&path, bytes).map_err(|error| format!("バイナリファイルの保存に失敗しました: {error}"))?;
            Ok(Some(path.to_string_lossy().to_string()))
        }
        None => Ok(None),
    }
}


/**
 * 既知の保存先パスへテキストファイルを書き込みます。
 *
 * @param path 保存先パス
 * @param content 保存するテキスト
 * @returns 保存できた場合は true
 */
#[tauri::command]
fn save_text_file_to_path(path: String, content: String) -> Result<bool, String> {
    fs::write(&path, content).map_err(|error| format!("テキストファイルの保存に失敗しました: {error}"))?;
    Ok(true)
}




/**
 * 既知の保存先パスへバイナリファイルを書き込みます。
 *
 * @param path 保存先パス
 * @param bytes 保存するバイト列
 * @returns 保存できた場合は true
 */
#[tauri::command]
fn save_binary_file_to_path(path: String, bytes: Vec<u8>) -> Result<bool, String> {
    fs::write(&path, bytes).map_err(|error| format!("バイナリファイルの保存に失敗しました: {error}"))?;
    Ok(true)
}



/**
 * ネイティブの情報ダイアログを表示します。
 *
 * @param title ダイアログのタイトル
 * @param message 表示本文
 * @returns 表示できた場合は true
 */
#[tauri::command]
fn show_info_dialog(title: String, message: String) -> Result<bool, String> {
    MessageDialog::new()
        .set_title(&title)
        .set_description(&message)
        .set_level(MessageLevel::Info)
        .set_buttons(MessageButtons::Ok)
        .show();

    Ok(true)
}

/**
 * メインウィンドウのタイトルを更新します。
 *
 * @param window 現在の Tauri ウィンドウ
 * @param title 設定するタイトル文字列
 * @returns 更新できた場合は true
 */
#[tauri::command]
fn set_window_title(window: tauri::Window, title: String) -> Result<bool, String> {
    window
        .set_title(&title)
        .map_err(|error| format!("ウィンドウタイトルの更新に失敗しました: {error}"))?;

    Ok(true)
}

/**
 * Tauri デスクトップアプリのエントリポイントです。
 */
fn main() {
    // Angular フロントエンドと、ファイル選択・保存用の Rust コマンドを初期化して起動します。
    tauri::Builder::default()
        .invoke_handler(tauri::generate_handler![
            open_files,
            pick_save_file_path,
            save_text_file,
            save_binary_file,
            save_text_file_to_path,
            save_binary_file_to_path,
            show_info_dialog,
            set_window_title
        ])
        .run(tauri::generate_context!())
        .expect("error while running tauri application");
}
