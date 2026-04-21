import { afterEach, describe, expect, it, vi } from 'vitest';

import {
  initializeTrustedTypesDefaultPolicy,
  sanitizeHtmlForTrustedTypes,
} from './trusted-types-bootstrap.util';

/**
 * Trusted Types 用ユーティリティの単体テストです。
 */
describe('trusted-types-bootstrap.util', () => {
  /** 元の trustedTypes 実装退避領域です。 */
  const originalTrustedTypes = (window as Window & { trustedTypes?: unknown }).trustedTypes;

  /**
   * 各テスト後にモックと window.trustedTypes を元へ戻します。
   */
  afterEach(() => {
    vi.restoreAllMocks();

    if (originalTrustedTypes === undefined) {
      delete (window as Window & { trustedTypes?: unknown }).trustedTypes;
      return;
    }

    Object.defineProperty(window, 'trustedTypes', {
      configurable: true,
      value: originalTrustedTypes,
      writable: true,
    });
  });

  /**
   * 危険な要素と属性を除去できることを確認します。
   */
  it('script 要素とイベント属性と javascript URL を除去できる', () => {
    // arrange
    const rawHtml = '<div onclick="alert(1)"><script>alert(1)</script><a href="javascript:alert(1)">open</a><span>safe</span></div>';

    // act
    const actual = sanitizeHtmlForTrustedTypes(rawHtml);

    // assert
    expect(actual).toContain('<div>');
    expect(actual).toContain('<a>open</a>');
    expect(actual).toContain('<span>safe</span>');
    expect(actual).not.toContain('onclick');
    expect(actual).not.toContain('<script>');
    expect(actual).not.toContain('javascript:');
  });

  /**
   * 非対応ブラウザー向けの安全な無処理を確認します。
   */
  it('trustedTypes 非対応ブラウザーでも例外にしない', () => {
    Object.defineProperty(window, 'trustedTypes', {
      configurable: true,
      value: undefined,
      writable: true,
    });

    expect(() => initializeTrustedTypesDefaultPolicy()).not.toThrow();
  });

  /**
   * 既定ポリシー登録処理を確認します。
   */
  it('対応ブラウザーでは既定ポリシーを登録する', () => {
    const createPolicy = vi.fn();

    Object.defineProperty(window, 'trustedTypes', {
      configurable: true,
      value: { createPolicy },
      writable: true,
    });

    initializeTrustedTypesDefaultPolicy();

    expect(createPolicy).toHaveBeenCalledTimes(1);
    expect(createPolicy).toHaveBeenCalledWith(
      'default',
      expect.objectContaining({
        createHTML: expect.any(Function),
      }),
    );

    const createHtml = createPolicy.mock.calls[0]?.[1]?.createHTML as ((value: string) => string) | undefined;
    expect(createHtml?.('<svg></svg>')).toBe('<svg></svg>');
  });

  /**
   * 既定ポリシーが既に存在する場合の互換動作を確認します。
   */
  it('createPolicy が TypeError を送出しても警告せず継続する', () => {
    const createPolicy = vi.fn(() => {
      throw new TypeError('already exists');
    });
    const warnSpy = vi.spyOn(console, 'warn').mockImplementation(() => undefined);

    Object.defineProperty(window, 'trustedTypes', {
      configurable: true,
      value: { createPolicy },
      writable: true,
    });

    expect(() => initializeTrustedTypesDefaultPolicy()).not.toThrow();
    expect(warnSpy).not.toHaveBeenCalled();
  });
});
