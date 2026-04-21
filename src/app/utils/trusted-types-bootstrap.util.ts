/**
 * Trusted Types ポリシー生成に必要な最小限の API だけを表す内部型です。
 */
interface TrustedTypesPolicyFactoryLike {
  /**
   * 指定名のポリシーを生成します。
   *
   * @param policyName ポリシー名
   * @param rules ポリシー定義
   * @returns 生成結果
   */
  createPolicy(
    policyName: string,
    rules: {
      /** HTML 文字列を Trusted Types 用に変換します。 */
      readonly createHTML?: (value: string) => string;
    },
  ): unknown;
}

/**
 * Trusted Types 初期化で使用する、URL 属性名一覧です。
 */
const URL_ATTRIBUTE_NAMES = new Set([
  'href',
  'src',
  'xlink:href',
  'formaction',
  'action',
  'poster',
]);

/**
 * Trusted Types 初期化時に除去する危険な要素名一覧です。
 */
const BLOCKED_TAG_NAMES = new Set([
  'script',
  'iframe',
  'object',
  'embed',
  'meta',
  'base',
  'link',
  'style',
  'template',
]);

/**
 * ブラウザーが対応している場合に、Trusted Types の既定ポリシーを登録します。
 *
 * frappe-gantt は SVG を文字列から組み立てる処理を多用するため、
 * 強いサニタイズを既定ポリシーへ入れると描画処理と衝突する場合があります。
 * そのため既定ポリシーは互換性優先の変換に留め、
 * アプリ側では Angular のサニタイズと CSP で多層防御する構成にします。
 */
export function initializeTrustedTypesDefaultPolicy(): void {
  const trustedTypesApi = getTrustedTypesPolicyFactory();

  // 非対応ブラウザーでは追加処理は不要です。
  if (!trustedTypesApi) {
    return;
  }

  try {
    // 既定ポリシーは文字列をそのまま返し、SVG 描画との互換性を優先します。
    trustedTypesApi.createPolicy('default', {
      createHTML: (value: string) => value,
    });
  } catch (error) {
    // 既に既定ポリシーが存在する場合はそのまま継続します。
    if (!(error instanceof TypeError)) {
      console.warn('Trusted Types の既定ポリシー初期化に失敗しました。', error);
    }
  }
}

/**
 * ブラウザー実装に依存する Trusted Types API を安全に取得します。
 *
 * @returns 対応ブラウザーではポリシーファクトリー、未対応なら undefined
 */
function getTrustedTypesPolicyFactory(): TrustedTypesPolicyFactoryLike | undefined {
  const extendedWindow = window as Window & {
    /** Trusted Types 実装です。 */
    trustedTypes?: TrustedTypesPolicyFactoryLike;
  };

  return extendedWindow.trustedTypes;
}

/**
 * Trusted Types の HTML 文字列を簡易サニタイズします。
 *
 * @param value サニタイズ対象の HTML 文字列
 * @returns 危険要素・属性を除去した HTML 文字列
 */
export function sanitizeHtmlForTrustedTypes(value: string): string {
  // 空文字列はそのまま返します。
  if (!value) {
    return '';
  }

  const parsedDocument = new DOMParser().parseFromString(value, 'text/html');

  // 明示的に危険な要素を先に除去します。
  parsedDocument.body.querySelectorAll(Array.from(BLOCKED_TAG_NAMES).join(',')).forEach((element) => {
    element.remove();
  });

  // 残った要素から危険な属性を取り除きます。
  parsedDocument.body.querySelectorAll('*').forEach((element) => {
    sanitizeElementAttributes(element);
  });

  return parsedDocument.body.innerHTML;
}

/**
 * 要素に設定された危険な属性を取り除きます。
 *
 * @param element サニタイズ対象の要素
 */
function sanitizeElementAttributes(element: Element): void {
  Array.from(element.attributes).forEach((attribute) => {
    const normalizedName = attribute.name.toLowerCase();

    // on* イベント属性はすべて削除します。
    if (normalizedName.startsWith('on')) {
      element.removeAttribute(attribute.name);
      return;
    }

    // srcdoc は HTML 文字列を直接保持できるため削除します。
    if (normalizedName === 'srcdoc') {
      element.removeAttribute(attribute.name);
      return;
    }

    // URL 属性は危険なスキームを持つ場合のみ削除します。
    if (URL_ATTRIBUTE_NAMES.has(normalizedName) && isUnsafeUrl(attribute.value)) {
      element.removeAttribute(attribute.name);
    }
  });
}

/**
 * URL 文字列が危険なスキームを含むかを判定します。
 *
 * @param value 判定対象 URL
 * @returns 危険なスキームであれば true
 */
function isUnsafeUrl(value: string): boolean {
  const normalizedValue = value
    .trim()
    .replace(/[\u0000-\u001F\u007F\s]+/g, '')
    .toLowerCase();

  return normalizedValue.startsWith('javascript:')
    || normalizedValue.startsWith('vbscript:')
    || normalizedValue.startsWith('data:text/html');
}
