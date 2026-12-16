/**
 * Opções de formato para exportação.
 * @public
 */
export enum ExportFormat {
  pdf = 'pdf',
  excel = 'xlsx',
  csv = 'csv',
  open_office_sheet = 'ods',
  tsv = 'tsv',
  zipped_html = 'zip',
}

/**
 * Opções para a forma como os dados inseridos devem ser interpretados.
 * @public
 */
export enum ValueInputOption {
  raw = 'RAW',
  user_entered = 'USER_ENTERED',
}

/**
 * Opções para o comportamento de inserção física de linhas.
 * @public
 */
export enum InsertDataOption {
  overwrite = 'OVERWRITE',
  insert_rows = 'INSERT_ROWS',
}

/**
 * Opções para a forma como os dados lidos devem ser renderizados.
 * @public
 */
export enum ValueRenderOption {
  formatted = 'FORMATTED_VALUE',
  unformatted = 'UNFORMATTED_VALUE',
  formula = 'FORMULA',
}

/** @public */
export interface InsertOptions {
  valueInputOption?: ValueInputOption;
  insertDataOption?: InsertDataOption;
}

/** @public */
export interface UpdateOptions {
  valueInputOption?: ValueInputOption;
}

/** @public */
export interface RenderOptions {
  valueRenderOption?: ValueRenderOption;
}

/** @public */
export interface FilterRule {
  /** O índice da coluna (começa em 0). Ex: Coluna A = 0 */
  col: number;
  /** O valor exato para filtrar, ou um Array de valores aceitos. */
  val: string | number | boolean | (string | number | boolean)[];
  /** Se true, o filtro será parcial (ex: procurar "João" dentro de "João Silva"). Padrão: false */
  partial?: boolean;
}

/** @public */
export interface HeaderConfig {
  /** O nome da chave que vai aparecer no seu Objeto final (Ex: 'idade') */
  id: string;
  /** Lista de palavras aceitas para achar essa coluna (Ex: ['Idade', 'Idades', 'Anos']) */
  terms: string[];
  /** Se true, a função aborta caso não encontre esta coluna na planilha */
  required?: boolean;
}
