import { describe, expect, it } from 'vitest';

import {
  hasOtherViewPresetWithSameName,
  normalizeViewPresetName,
  type ViewPresetNameComparable,
} from './view-preset-name.util';

/**
 * 表示プリセット名ユーティリティの単体テストです。
 */
describe('view-preset-name.util', () => {
  /** テスト用の表示プリセット一覧です。 */
  const presets: readonly ViewPresetNameComparable[] = [
    { id: 'management', name: '管理向け' },
    { id: 'customer', name: '顧客向け' },
  ];

  /**
   * 比較用の正規化を確認します。
   */
  it('前後空白を除去し、大文字小文字を吸収して正規化できる', () => {
    expect(normalizeViewPresetName('  Management  ')).toBe('management');
  });

  /**
   * 同名判定を確認します。
   */
  it('前後空白と大文字小文字を無視して重複判定できる', () => {
    expect(hasOtherViewPresetWithSameName(presets, ' 管理向け ')).toBe(true);
  });

  /**
   * 自身を除外した重複判定を確認します。
   */
  it('除外対象 ID を指定した場合は自身との重複を無視する', () => {
    expect(hasOtherViewPresetWithSameName(presets, '管理向け', 'management')).toBe(false);
  });

  /**
   * 空文字列の扱いを確認します。
   */
  it('空文字列は重複判定対象にしない', () => {
    expect(hasOtherViewPresetWithSameName(presets, '   ')).toBe(false);
  });
});
