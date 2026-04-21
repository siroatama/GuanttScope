/**
 * 表示プリセット名を扱う最小限の情報を表すインタフェースです。
 */
export interface ViewPresetNameComparable {
  /** プリセット識別子です。 */
  readonly id: string;

  /** 画面表示名です。 */
  readonly name: string;
}

/**
 * 比較用に表示プリセット名を正規化します。
 *
 * @param value 元の表示プリセット名
 * @returns 比較用の正規化済み名前
 */
export function normalizeViewPresetName(value: string): string {
  return value.trim().toLocaleLowerCase();
}

/**
 * 同名の表示プリセットが既に存在するか判定します。
 *
 * @param presets 比較対象の表示プリセット一覧
 * @param name 判定対象の表示プリセット名
 * @param excludePresetId 自身を除外したい場合のプリセット ID
 * @returns 同名プリセットが存在する場合 true
 */
export function hasOtherViewPresetWithSameName(
  presets: readonly ViewPresetNameComparable[],
  name: string,
  excludePresetId = '',
): boolean {
  const normalizedName = normalizeViewPresetName(name);
  const normalizedExcludePresetId = excludePresetId.trim();

  // 空文字は重複判定対象にしません。
  if (!normalizedName) {
    return false;
  }

  return presets.some((preset: ViewPresetNameComparable) => {
    // 除外対象のプリセットは比較しません。
    if (normalizedExcludePresetId && preset.id === normalizedExcludePresetId) {
      return false;
    }

    return normalizeViewPresetName(preset.name) === normalizedName;
  });
}
