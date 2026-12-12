// Tradução: usa chrome.i18n (idioma do navegador) ou, se o usuário escolheu outro idioma
// nas opções, o dicionário carregado com loadLanguage(). Fora da extensão (testes), usa o texto padrão.

let dict = null; // { chave: "texto com {1}" } quando o idioma foi escolhido à mão

const fill = (s, subs) => s.replace(/\{(\d)\}/g, (_, n) => (subs[n - 1] ?? ''));
const fromChrome = (s) => s.replace(/\$(\d)/g, '{$1}').replace(/\$\$/g, '$');

/**
 * tr('chave', 'texto padrão em português {1}', valor1, ...)
 */
export function tr(key, fallback, ...subs) {
  const args = subs.map((v) => String(v));
  if (dict && dict[key] != null) return fill(dict[key], args);
  try {
    const m = globalThis.chrome?.i18n?.getMessage?.(key, args);
    if (m) return m;
  } catch { /* fora da extensão */ }
  return fill(fallback ?? key, args);
}

/** Idioma escolhido nas opções ('auto' = do navegador). */
export async function loadLanguage(lang) {
  dict = null;
  if (!lang || lang === 'auto') return;
  try {
    const url = globalThis.chrome?.runtime?.getURL ? chrome.runtime.getURL(`_locales/${lang}/messages.json`) : `/_locales/${lang}/messages.json`;
    const json = await (await fetch(url)).json();
    dict = Object.fromEntries(Object.entries(json).map(([k, v]) => [k, fromChrome(v.message)]));
  } catch { dict = null; }
}

/** Código do idioma em uso, no formato do Intl ('pt-BR', 'en', ...). */
export function uiLocale(lang) {
  if (lang && lang !== 'auto') return lang.replace('_', '-');
  try { return globalThis.chrome?.i18n?.getUILanguage?.() || 'pt-BR'; } catch { return 'pt-BR'; }
}
