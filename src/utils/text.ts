/**
 * Normaliza textos para comparação e busca.
 * Remove acentos, converte para minúsculas e reduz múltiplos espaços.
 *
 * @param text - Qualquer texto ou valor de célula.
 * @param cleanSeparators - Se true, substitui hífens, barras e underscores por espaços. Padrão: false.
 * @returns O texto normalizado.
 * @public
 */
export function normalizeTxt(text: any, cleanSeparators?: boolean): string {
  if (text === null || text === undefined) return '';

  const shouldClean =
    typeof cleanSeparators === 'boolean' ? cleanSeparators : false;

  let str = String(text)
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase();

  if (shouldClean) {
    str = str.replace(/[-_\/\s]+/g, ' ');
  } else {
    str = str.replace(/\s+/g, ' ');
  }

  return str.trim();
}
