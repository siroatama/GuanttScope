import { describe, expect, it } from 'vitest';

import {
  formatCsvExportCell,
  isAlreadyFormulaEscaped,
  needsFormulaInjectionProtection,
  protectCsvCellAgainstFormulaInjection,
} from './csv-export-security.util';

/**
 * CSV エクスポート時のセキュリティ対策を確認するテストです。
 */
describe('csv-export-security.util', () => {
  /**
   * 先頭が数式記号の値を保護できることを確認します。
   */
  it('数式として解釈される値へアポストロフィを付与できる', () => {
    // arrange
    const rawValue = '=SUM(1,1)';

    // act
    const actual = protectCsvCellAgainstFormulaInjection(rawValue);

    // assert
    expect(actual).toBe("'=SUM(1,1)");
  });

  /**
   * 既に保護済みの値はそのまま返すことを確認します。
   */
  it('既にアポストロフィが付いている値は再度変更しない', () => {
    // arrange
    const rawValue = "'+SUM(1,1)";

    // act
    const actual = protectCsvCellAgainstFormulaInjection(rawValue);

    // assert
    expect(isAlreadyFormulaEscaped(rawValue)).toBe(true);
    expect(actual).toBe(rawValue);
  });

  /**
   * 先頭の空白を含む場合も判定できることを確認します。
   */
  it('先頭の空白を無視して保護要否を判定できる', () => {
    // arrange
    const rawValue = '   @cmd';

    // act
    const actual = needsFormulaInjectionProtection(rawValue);

    // assert
    expect(actual).toBe(true);
  });

  /**
   * 空文字列は保護不要であることを確認します。
   */
  it('空文字列は保護不要として扱う', () => {
    // act / assert
    expect(needsFormulaInjectionProtection('')).toBe(false);
    expect(needsFormulaInjectionProtection('   ')).toBe(false);
  });

  /**
   * CSV へ出力する際にエスケープと保護を両立できることを確認します。
   */
  it('CSV 用クォートと数式対策を同時に適用できる', () => {
    // arrange
    const rawValue = '=SUM(1,1)';

    // act
    const actual = formatCsvExportCell(rawValue, { protectAgainstFormulaInjection: true });

    // assert
    expect(actual).toBe("\"'=SUM(1,1)\"");
  });

  /**
   * ダブルクォートと改行のエスケープを確認します。
   */
  it('ダブルクォートや改行を含む値は RFC 4180 互換形式へ変換する', () => {
    // arrange
    const rawValue = '1行目"引用"\n2行目';

    // act
    const actual = formatCsvExportCell(rawValue);

    // assert
    expect(actual).toBe('"1行目""引用""\n2行目"');
  });

  /**
   * 保護不要の列は元の値を維持できることを確認します。
   */
  it('保護不要オプションでは値を変更しない', () => {
    // arrange
    const rawValue = '-1';

    // act
    const actual = formatCsvExportCell(rawValue);

    // assert
    expect(actual).toBe('-1');
  });
});
