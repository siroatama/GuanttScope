/**
 * CSV エクスポート時のセキュリティ対策をまとめたユーティリティです。
 */
export interface CsvExportCellOptions {
  /** 数式インジェクション対策を適用するかどうかです。 */
  readonly protectAgainstFormulaInjection?: boolean;
}

/**
 * 1 セル分の値を、CSV 出力向けの安全な文字列へ変換します。
 *
 * @param value 元のセル値
 * @param options CSV 出力オプション
 * @returns CSV に書き込めるセル文字列
 */
export function formatCsvExportCell(value: string, options: CsvExportCellOptions = {}): string {
  const normalizedValue = options.protectAgainstFormulaInjection
    ? protectCsvCellAgainstFormulaInjection(value)
    : value;

  // CSV の区切りや改行を含む場合は RFC 4180 互換のダブルクォート形式へ変換します。
  if (/[",\n\r]/.test(normalizedValue)) {
    return `"${normalizedValue.replace(/"/g, '""')}"`;
  }

  return normalizedValue;
}

/**
 * スプレッドシートで式として解釈される先頭文字を無害化します。
 *
 * @param value 判定対象のセル値
 * @returns 必要に応じて先頭へアポストロフィを付与した値
 */
export function protectCsvCellAgainstFormulaInjection(value: string): string {
  // 既にアポストロフィで保護済みの値はそのまま返します。
  if (isAlreadyFormulaEscaped(value)) {
    return value;
  }

  // 先頭付近に数式記号が現れる値だけを保護対象にします。
  if (!needsFormulaInjectionProtection(value)) {
    return value;
  }

  return `'${value}`;
}

/**
 * 先頭が既にアポストロフィで保護されているかを判定します。
 *
 * @param value 判定対象のセル値
 * @returns 保護済みであれば true
 */
export function isAlreadyFormulaEscaped(value: string): boolean {
  return value.startsWith("'");
}

/**
 * 数式インジェクション対策が必要な値かを判定します。
 *
 * @param value 判定対象のセル値
 * @returns 対策が必要な場合は true
 */
export function needsFormulaInjectionProtection(value: string): boolean {
  const leadingTrimmedValue = value.trimStart();

  // 空文字列は保護不要です。
  if (leadingTrimmedValue.length === 0) {
    return false;
  }

  const firstVisibleCharacter = leadingTrimmedValue[0] ?? '';
  return ['=', '+', '-', '@'].includes(firstVisibleCharacter);
}
