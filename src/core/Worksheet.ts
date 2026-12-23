import { Spreadsheet } from './Spreadsheet';
import { Cell } from './Cell';
import {
  ExportFormat,
  ValueInputOption,
  InsertDataOption,
  ValueRenderOption,
  type InsertOptions,
  type UpdateOptions,
  type RenderOptions,
  type FilterRule,
  type HeaderConfig,
} from '@/types/schemas';
import { normalizeTxt } from '@/utils/text';

/**
 * Inicializa o objeto da aba.
 * @class
 * @public
 */
export class Worksheet {
  /** @public */
  spreadsheet: Spreadsheet;
  /** @public */
  sheet: GoogleAppsScript.Spreadsheet.Sheet;

  /**
   * Inicializa o objeto da Aba.
   *
   * @param spreadsheet - A instância da classe Spreadsheet principal.
   * @param gasSheet - O objeto nativo da aba do Google Apps Script.
   * @public
   */
  constructor(
    spreadsheet: Spreadsheet,
    gasSheet: GoogleAppsScript.Spreadsheet.Sheet
  ) {
    this.spreadsheet = spreadsheet;
    this.sheet = gasSheet;
  }

  /**
   * Retorna a URL direta da aba.
   * @public
   */
  get url(): string {
    return this.getUrl();
  }

  /**
   * Retorna a URL direta da aba.
   * @public
   */
  getUrl(): string {
    const spreadsheetUrl = this.sheet.getParent().getUrl();
    const sheetId = this.sheet.getSheetId();
    return `${spreadsheetUrl}#gid=${sheetId}`;
  }

  /**
   * Retorna o ID único (GID) da aba.
   * @public
   */
  get id(): string {
    return this.getId();
  }

  /**
   * Retorna o ID único (GID) da aba.
   * @public
   */
  getId(): string {
    return this.sheet.getSheetId().toString();
  }

  /**
   * Retorna o nome da aba.
   * @public
   */
  get title(): string {
    return this.getTitle();
  }

  /**
   * Retorna o nome da aba.
   * @public
   */
  getTitle(): string {
    return this.sheet.getName();
  }

  /**
   * Retorna o índice numérico da aba na planilha (começa em 1).
   * @public
   */
  get index(): number {
    return this.getIndex();
  }

  /**
   * Retorna o índice numérico da aba na planilha (começa em 1).
   * @public
   */
  getIndex(): number {
    return this.sheet.getIndex();
  }

  /**
   * Retorna o número total de linhas preenchidas na aba.
   * @public
   */
  get row_count(): number {
    return this.rowCount();
  }

  /**
   * Retorna o número total de linhas preenchidas na aba.
   * @public
   */
  rowCount(): number {
    return this.sheet.getLastRow();
  }

  /**
   * Retorna o número máximo de linhas alocadas na aba.
   * @public
   */
  get max_rows(): number {
    return this.maxRows();
  }

  /**
   * Retorna o número máximo de linhas alocadas na aba.
   * @public
   */
  maxRows(): number {
    return this.sheet.getMaxRows();
  }

  /**
   * Retorna o número total de colunas preenchidas na aba.
   * @public
   */
  get column_count(): number {
    return this.columnCount();
  }

  /**
   * Retorna o número total de colunas preenchidas na aba.
   * @public
   */
  columnCount(): number {
    return this.sheet.getLastColumn();
  }

  /**
   * Retorna o número máximo de colunas alocadas na aba.
   * @public
   */
  get max_columns(): number {
    return this.maxColumns();
  }

  /**
   * Retorna o número máximo de colunas alocadas na aba.
   * @public
   */
  maxColumns(): number {
    return this.sheet.getMaxColumns();
  }

  /**
   * Exporta exclusivamente esta aba no formato especificado.
   *
   * @param format - O formato de exportação (use ExportFormat).
   * @returns O arquivo exportado.
   * @public
   */
  export(format?: string): GoogleAppsScript.Base.Blob {
    return this.spreadsheet.export(format ?? ExportFormat.pdf, this);
  }

  /**
   * Retorna todos os valores de uma linha específica.
   * @param index - O número da linha (começa em 1).
   * @public
   */
  rowValues(index: number): any[] {
    const lastCol = this.sheet.getLastColumn();
    if (lastCol === 0) return [];

    const data = this.sheet.getRange(index, 1, 1, lastCol).getValues();
    return data[0];
  }

  /**
   * Retorna todos os valores de uma coluna específica.
   * @param index - O número da coluna (começa em 1).
   * @public
   */
  colValues(index: number): any[] {
    const lastRow = this.sheet.getLastRow();
    if (lastRow === 0) return [];

    const data = this.sheet.getRange(1, index, lastRow, 1).getValues();
    return data.map((row) => row[0]);
  }

  /**
   * Retorna os valores de um intervalo específico da planilha.
   *
   * @param range - Intervalo em notação A1 (ex: "A1:C5").
   * @returns Uma matriz bidimensional com os valores do intervalo.
   * @public
   */
  getWithRange(range: string): any[][] {
    return this.sheet.getRange(range).getValues();
  }

  /**
   * Retorna todos os valores da planilha como uma lista de listas.
   * @public
   */
  getAllValues(): any[][] {
    const data = this.sheet.getDataRange().getValues();
    if (data.length === 0 || (data.length === 1 && data[0].every((cell) => cell === ''))) {
      return [];
    }

    return data;
  }

  /**
   * Retorna todos os valores da planilha como uma lista de objetos mapeados pelo cabeçalho.
   * Se a chave de agrupamento (groupKey) for fornecida, retorna um Dicionário contendo Arrays de objetos.
   *
   * @param head - A linha que contém o cabeçalho (começa em 1). Padrão: 1.
   * @param groupKey - (Opcional) Nome do cabeçalho para agrupar as linhas (Ex: "Turno"). Padrão: null.
   * @param empty2zero - (Opcional) Se true, converte as células em branco mapeadas para o número 0. Padrão: false.
   * @param default_blank - (Opcional) Valor padrão caso a célula esteja em branco. Padrão: "".
   * @public
   */
  getAllRecords(
    head?: number,
    groupKey?: string | null,
    empty2zero?: boolean,
    default_blank?: any
  ): Record<string, any>[] | Record<string, Record<string, any>[]> {
    const targetHead = head ?? 1;
    const targetGroupKey = groupKey ?? null;
    const targetEmpty2Zero = empty2zero ?? false;
    const targetDefaultBlank = default_blank ?? '';

    const data = this.sheet.getDataRange().getValues();
    if (data.length < targetHead) return [];

    const headers = data[targetHead - 1];
    const rows = data.slice(targetHead);

    let groupKeyIdx = -1;
    if (targetGroupKey) {
      groupKeyIdx = headers.indexOf(targetGroupKey);
      if (groupKeyIdx === -1) {
        throw new Error(
          `Worksheet Error: Cabeçalho '${targetGroupKey}' não encontrado na linha de cabeçalho.`
        );
      }
    }

    const arrayResult: Record<string, any>[] = [];
    const groupResult: Record<string, Record<string, any>[]> = {};

    rows.forEach((row) => {
      if (row.every((cell) => cell === '' || cell === null)) return;

      const record: Record<string, any> = {};
      headers.forEach((header, index) => {
        if (header !== '') {
          let value = row[index];

          if (value === '') {
            value = targetEmpty2Zero ? 0 : targetDefaultBlank;
          }

          record[header] = value;
        }
      });

      if (groupKeyIdx !== -1) {
        const keyValue = String(row[groupKeyIdx]).trim().toUpperCase();
        if (keyValue) {
          if (!groupResult[keyValue]) {
            groupResult[keyValue] = [];
          }

          groupResult[keyValue].push(record);
        }
      } else {
        arrayResult.push(record);
      }
    });

    return groupKeyIdx !== -1 ? groupResult : arrayResult;
  }

  /**
   * Mapeia os dados da planilha de forma dinâmica e inteligente, buscando pelos cabeçalhos configurados.
   *
   * @param config - Array contendo as configurações das colunas (id e termos) a serem extraídas.
   * @param groupKey - (Opcional) O 'id' configurado que servirá como chave para agrupar o resultado. Padrão: null.
   * @param empty2zero - (Opcional) Se true, converte as células em branco para 0. Padrão: false.
   * @param default_blank - (Opcional) Valor padrão caso a célula esteja em branco. Padrão: "".
   * @param searchLimit - (Opcional) Quantidade máxima de linhas para varrer procurando cabeçalhos. Padrão: 40.
   * @public
   */
  getMappedRecords(
    config: HeaderConfig[],
    groupKey?: string | null,
    empty2zero?: boolean,
    default_blank?: any,
    searchLimit?: number
  ): Record<string, any>[] | Record<string, Record<string, any>[]> {
    const targetGroupKey = groupKey ?? null;
    const targetEmpty2Zero = empty2zero ?? false;
    const targetDefaultBlank = default_blank ?? '';
    const targetLimit = searchLimit ?? 40;

    const data = this.getAllValues();
    if (!data || data.length === 0) return [];

    const limit = Math.min(data.length, targetLimit);
    let headerRowIdx = -1;
    let cols: Record<string, number> = {};

    for (let i = 0; i < limit; i++) {
      const norm = data[i].map((c) => normalizeTxt(c));
      const foundCols: Record<string, number> = {};
      let foundAll = true;

      for (const conf of config) {
        let index = norm.findIndex((cell) =>
          conf.terms.some((term) => cell === normalizeTxt(term))
        );

        if (index === -1) {
          index = norm.findIndex((cell) =>
            conf.terms.some((term) => cell.includes(normalizeTxt(term)))
          );
        }

        foundCols[conf.id] = index;

        if (conf.required && index === -1) {
          foundAll = false;
          break;
        }
      }

      if (foundAll) {
        headerRowIdx = i;
        cols = foundCols;
        break;
      }
    }

    if (headerRowIdx === -1) {
      throw new Error(
        `Worksheet Error (getMappedRecords): Cabeçalhos obrigatórios não foram encontrados nas primeiras ${targetLimit} linhas.`
      );
    }

    if (
      targetGroupKey &&
      (cols[targetGroupKey] === undefined || cols[targetGroupKey] === -1)
    ) {
      throw new Error(
        `Worksheet Error (getMappedRecords): A coluna chave '${targetGroupKey}' não foi localizada.`
      );
    }

    const arrayResult: Record<string, any>[] = [];
    const groupResult: Record<string, Record<string, any>[]> = {};

    for (let i = headerRowIdx + 1; i < data.length; i++) {
      const row = data[i];
      if (row.every((cell) => cell === '' || cell === null)) continue;

      const record: Record<string, any> = {};

      for (const conf of config) {
        const colIdx = cols[conf.id];
        let value =
          colIdx !== undefined && colIdx !== -1 ? row[colIdx] : null;

        if (value === '') {
          value = targetEmpty2Zero ? 0 : targetDefaultBlank;
        }

        record[conf.id] = value;
      }

      if (targetGroupKey) {
        const keyIdx = cols[targetGroupKey];
        const keyValue = String(row[keyIdx]).trim().toUpperCase();

        if (keyValue) {
          if (!groupResult[keyValue]) groupResult[keyValue] = [];
          groupResult[keyValue].push(record);
        }
      } else {
        arrayResult.push(record);
      }
    }

    return targetGroupKey ? groupResult : arrayResult;
  }

  /**
   * Insere uma linha de dados em uma posição específica, empurrando as demais para baixo.
   *
   * @param index - A posição onde a linha será inserida (começa em 1).
   * @param values - Uma lista simples com os dados da linha.
   * @param options - Configurações opcionais.
   * @public
   */
  insertRow(
    index: number,
    values: any[],
    options?: UpdateOptions
  ): Worksheet {
    this._isSimpleArray(
      values,
      'TypeError: insertRow aceita apenas uma lista simples. Para múltiplas linhas, use insertRows()'
    );
    const valueInputOption = this._verifyInputOption(options?.valueInputOption);

    this.sheet.insertRowBefore(index);

    const targetRange = this.sheet.getRange(index, 1, 1, values.length);
    this._applyValues(targetRange, [values], valueInputOption);

    return this;
  }

  /**
   * Insere múltiplas linhas de dados em uma posição específica.
   *
   * @param index - A posição inicial onde as linhas serão inseridas (começa em 1).
   * @param rows - Matriz (lista de listas) com os dados.
   * @param options - Configurações opcionais.
   * @public
   */
  insertRows(
    index: number,
    rows: any[][],
    options?: UpdateOptions
  ): Worksheet {
    this._isValidMatrix(
      rows,
      'TypeError: insertRows exige uma lista de listas (matriz). Para uma única linha, use insertRow()'
    );
    const valueInputOption = this._verifyInputOption(options?.valueInputOption);

    const rowCount = rows.length;
    const maxColumns = this._getMaxColumns(rows);

    this.sheet.insertRowsBefore(index, rowCount);

    const targetRange = this.sheet.getRange(index, 1, rowCount, maxColumns);
    const normalizedMatrix = this._normalizeMatrix(rows, maxColumns);

    this._applyValues(targetRange, normalizedMatrix, valueInputOption);

    return this;
  }

  /**
   * Adiciona uma única linha de dados ao final da planilha.
   *
   * @param values - Uma lista simples com os dados da linha.
   * @param options - Configurações opcionais.
   * @public
   */
  appendRow(values: any[], options?: InsertOptions): Worksheet {
    this._isSimpleArray(
      values,
      'TypeError: appendRow aceita apenas uma lista simples. Para múltiplas linhas, use appendRows().'
    );

    const valueInputOption = this._verifyInputOption(options?.valueInputOption);
    const insertDataOption = this._verifyInsertOption(
      options?.insertDataOption
    );

    const lastRow = this.sheet.getLastRow();

    if (insertDataOption === InsertDataOption.insert_rows && lastRow > 0) {
      this.sheet.insertRowAfter(lastRow);
    }

    const targetRow = lastRow + 1;
    const targetRange = this.sheet.getRange(targetRow, 1, 1, values.length);

    this._applyValues(targetRange, [values], valueInputOption);

    return this;
  }

  /**
   * Adiciona múltiplas linhas de dados de uma só vez ao final da planilha.
   *
   * @param rows - Uma lista de listas contendo as linhas.
   * @param options - Configurações opcionais.
   * @public
   */
  appendRows(rows: any[][], options?: InsertOptions): Worksheet {
    this._isValidMatrix(
      rows,
      'TypeError: appendRows exige uma lista de listas (matriz). Para uma única linha, use appendRow().'
    );

    const valueInputOption = this._verifyInputOption(options?.valueInputOption);
    const insertDataOption = this._verifyInsertOption(
      options?.insertDataOption
    );

    const rowCount = rows.length;
    const maxColumns = this._getMaxColumns(rows);
    const lastRow = this.sheet.getLastRow();

    if (insertDataOption === InsertDataOption.insert_rows && lastRow > 0) {
      this.sheet.insertRowsAfter(lastRow, rowCount);
    }

    const startRow = lastRow + 1;
    const targetRange = this.sheet.getRange(startRow, 1, rowCount, maxColumns);
    const normalizedMatrix = this._normalizeMatrix(rows, maxColumns);

    this._applyValues(targetRange, normalizedMatrix, valueInputOption);

    return this;
  }

  /**
   * Atualiza um intervalo de células com novos valores.
   *
   * @param range - Intervalo em notação A1 (ex: "A1" ou "A1:B2")
   * @param values - Matriz de valores (lista de listas).
   * @param options - Configurações opcionais.
   * @public
   */
  update(range: string, values: any[][], options?: UpdateOptions): Worksheet {
    this._isValidMatrix(
      values,
      'TypeError: O método update exige uma matriz de valores (lista de listas).'
    );

    const valueInputOption = this._verifyInputOption(options?.valueInputOption);

    const numRows = values.length;
    const maxCols = this._getMaxColumns(values);

    const initialRange = this.sheet.getRange(range);
    const startRow = initialRange.getRow();
    const startCol = initialRange.getColumn();

    const currentRows = this.sheet.getMaxRows();
    const currentCols = this.sheet.getMaxColumns();
    const requiredRows = startRow + numRows - 1;
    const requiredCols = startCol + maxCols - 1;

    if (requiredRows > currentRows) {
      this.sheet.insertRowsAfter(currentRows, requiredRows - currentRows);
    }
    if (requiredCols > currentCols) {
      this.sheet.insertColumnsAfter(currentCols, requiredCols - currentCols);
    }

    const targetRange = this.sheet.getRange(
      startRow,
      startCol,
      numRows,
      maxCols
    );
    const normalizedMatrix = this._normalizeMatrix(values, maxCols);

    this._applyValues(targetRange, normalizedMatrix, valueInputOption);

    return this;
  }

  /**
   * Atualiza o valor de uma célula específica passando linha e coluna.
   *
   * @param row - O número da linha (começa em 1).
   * @param col - O número da coluna (começa em 1).
   * @param value - O valor a ser inserido na célula.
   * @param options - Configurações opcionais.
   * @public
   */
  updateCell(
    row: number,
    col: number,
    value: any,
    options?: UpdateOptions
  ): Worksheet {
    const valueInputOption = this._verifyInputOption(options?.valueInputOption);
    const cellRange = this.sheet.getRange(row, col);

    this._applyValues(cellRange, value, valueInputOption);

    return this;
  }

  /**
   * Atualiza o valor de uma célula específica usando notação A1.
   *
   * @param range - Intervalo em notação A1 (ex: "A1" ou "A1:B2")
   * @param value - O valor a ser inserido na célula.
   * @param options - Configurações opcionais.
   * @public
   */
  updateACell(range: string, value: any, options?: UpdateOptions): Worksheet {
    const valueInputOption = this._verifyInputOption(options?.valueInputOption);
    const cellRange = this.sheet.getRange(range);

    this._applyValues(cellRange, value, valueInputOption);

    return this;
  }

  /**
   * Retorna um objeto Cell correspondente a uma célula específica usando notação A1.
   *
   * @param label - A notação A1 da célula (ex: "B1").
   * @param options - Configurações opcionais.
   * @public
   */
  acell(label: string, options?: RenderOptions): Cell {
    const renderOption = this._verifyRenderOption(options?.valueRenderOption);

    const range = this.sheet.getRange(label);
    const row = range.getRow();
    const col = range.getColumn();

    let cellValue: any;

    if (renderOption === ValueRenderOption.formula) {
      cellValue = range.getFormula() || range.getValue();
    } else {
      cellValue =
        renderOption === ValueRenderOption.formatted
          ? range.getDisplayValue()
          : range.getValue();
    }

    return new Cell(row, col, cellValue);
  }

  /**
   * Retorna um objeto Cell correspondente a uma célula específica usando linha e coluna.
   *
   * @param row - O número da linha (começa em 1).
   * @param col - O número da coluna (começa em 1).
   * @param options - Configurações opcionais.
   * @public
   */
  cell(row: number, col: number, options?: RenderOptions): Cell {
    const renderOption = this._verifyRenderOption(options?.valueRenderOption);

    const range = this.sheet.getRange(row, col);

    let cellValue: any;

    if (
      renderOption === ValueRenderOption.formula ||
      renderOption === 'FORMULA'
    ) {
      cellValue = range.getFormula() || range.getValue();
    } else {
      cellValue =
        renderOption === ValueRenderOption.formatted ||
          renderOption === 'FORMATTED_VALUE'
          ? range.getDisplayValue()
          : range.getValue();
    }

    return new Cell(row, col, cellValue);
  }

  /**
   * Encontra a primeira célula que contém o valor ou que corresponda ao Regex.
   *
   * @param query - O valor ou expressão regular a ser buscada.
   * @public
   */
  find(query: string | number | RegExp | any): Cell | null {
    if (query === undefined || query === null) return null;

    const isRegex = query instanceof RegExp;
    const searchString = isRegex ? query.source : query.toString();

    const textFinder = this.sheet.createTextFinder(searchString);

    if (isRegex) {
      textFinder.useRegularExpression(true);
      textFinder.matchCase(!query.ignoreCase);
    }

    const result = textFinder.findNext();

    if (!result) {
      return null;
    }

    return new Cell(result.getRow(), result.getColumn(), result.getValue());
  }

  /**
   * Encontra todas as células que contêm o valor ou que correspondam ao Regex.
   *
   * @param query - O valor ou expressão regular a ser buscada.
   * @public
   */
  findAll(query: string | number | RegExp | any): Cell[] {
    if (query === undefined || query === null) return [];

    const isRegex = query instanceof RegExp;
    const searchString = isRegex ? query.source : query.toString();

    const textFinder = this.sheet.createTextFinder(searchString);

    if (isRegex) {
      textFinder.useRegularExpression(true);
      textFinder.matchCase(!query.ignoreCase);
    }

    const results = textFinder.findAll();

    if (results.length === 0) {
      return [];
    }

    return results.map(
      (range) => new Cell(range.getRow(), range.getColumn(), range.getValue())
    );
  }

  /**
   * Exclui uma ou mais linhas da planilha fisicamente.
   *
   * @param index - O número da linha a ser excluída (começa em 1).
   * @param numRows - A quantidade de linhas a excluir a partir do index.
   * @public
   */
  deleteRows(index: number, numRows?: number): Worksheet {
    this.sheet.deleteRows(index, numRows ?? 1);
    return this;
  }

  /**
   * Exclui uma ou mais colunas da planilha fisicamente.
   *
   * @param index - O número da coluna a ser excluída (começa em 1).
   * @param numCols - A quantidade de colunas a excluir a partir do index.
   * @public
   */
  deleteColumns(index: number, numCols?: number): Worksheet {
    this.sheet.deleteColumns(index, numCols ?? 1);
    return this;
  }

  /**
   * Limpa várias áreas específicas da planilha de uma só vez.
   *
   * @param ranges - Lista de strings em notação A1 (ex: ["A1:B2", "D5:E10"])
   * @param keepFormat - Se true, apaga apenas os valores. Se false, apaga valores e formatação.
   * @public
   */
  batchClear(ranges: string[], keepFormat?: boolean): Worksheet {
    if (!Array.isArray(ranges) || ranges.length === 0) {
      return this;
    }

    const rangeList = this.sheet.getRangeList(ranges);

    if (keepFormat ?? true) {
      rangeList.clearContent();
    } else {
      rangeList.clear();
    }

    return this;
  }

  /**
   * Limpa a aba inteira.
   *
   * @param keepFormat - Se true, apaga apenas os valores. Se false, apaga valores e formatação.
   * @public
   */
  clear(keepFormat?: boolean): Worksheet {
    if (keepFormat ?? true) {
      this.sheet.clearContents();
    } else {
      this.sheet.clear();
    }

    return this;
  }

  /**
   * Redimensiona a planilha para ter exatamente o número de linhas e colunas especificado.
   *
   * @param rows - Número total de linhas desejado.
   * @param cols - Número total de colunas desejado.
   * @public
   */
  resize(rows: number, cols: number): Worksheet {
    const currentRows = this.sheet.getMaxRows();
    const currentCols = this.sheet.getMaxColumns();

    const targetRows = Math.max(rows, this.sheet.getFrozenRows() + 1);
    const targetCols = Math.max(cols, this.sheet.getFrozenColumns() + 1);

    if (targetRows < currentRows) {
      this.sheet.deleteRows(targetRows + 1, currentRows - targetRows);
    } else if (targetRows > currentRows) {
      this.sheet.insertRowsAfter(currentRows, targetRows - currentRows);
    }

    if (targetCols < currentCols) {
      this.sheet.deleteColumns(targetCols + 1, currentCols - targetCols);
    } else if (targetCols > currentCols) {
      this.sheet.insertColumnsAfter(currentCols, targetCols - currentCols);
    }

    return this;
  }

  /** @public */
  getData(_range?: string | null, _getDisplayValues?: boolean): void {
    // Reservado para compatibilidade futura
  }

  /**
   * Copia todos os dados desta worksheet para uma worksheet de destino.
   * Se filtros forem fornecidos, apenas as linhas correspondentes serão copiadas.
   *
   * @param destWs - A aba (Worksheet) de destino.
   * @param filters - (Opcional) Array de regras (FilterRule) para filtrar linhas.
   * @param head - (Opcional) Número da linha que atua como cabeçalho (começa em 1). Padrão: 1.
   * @public
   */
  copyTo(
    destWs: Worksheet,
    filters?: FilterRule[],
    head?: number
  ): Worksheet {
    const targetFilters = filters ?? [];
    const targetHead = head ?? 1;
    const data = this.getAllValues();

    if (!data || data.length === 0) {
      destWs.clear();
      return this;
    }

    let result = data;
    if (targetFilters.length > 0) {
      const headers = data[targetHead - 1];
      const rows = data.slice(targetHead);

      const filtered = rows.filter((row) =>
        targetFilters.every((f) => {
          const cell = row[f.col];
          if (cell === '' || cell === null || cell === undefined) return false;

          if (f.val !== null && f.val !== undefined) {
            const cellStr = String(cell).trim();
            const isPartial = f.partial === true;

            if (Array.isArray(f.val)) {
              return f.val.some((v) => {
                const vStr = String(v).trim();
                return isPartial ? cellStr.includes(vStr) : cellStr === vStr;
              });
            }
            const vStr = String(f.val).trim();
            return isPartial ? cellStr.includes(vStr) : cellStr === vStr;
          }

          return true;
        })
      );

      result = [headers, ...filtered];
    }

    destWs.clear();
    if (result.length > 0 && result[0].length > 0) {
      destWs.sheet
        .getRange(1, 1, result.length, result[0].length)
        .setValues(result);
    }

    return this;
  }

  private _isSimpleArray(array: any, errorMsg: string | null = null): boolean {
    if (!Array.isArray(array) || array.length === 0) {
      if (errorMsg) throw new Error(errorMsg);
      return false;
    }

    if (Array.isArray(array[0])) {
      if (errorMsg) throw new Error(errorMsg);
      return false;
    }

    return true;
  }

  private _isValidMatrix(matrix: any, errorMsg: string | null = null): boolean {
    if (!Array.isArray(matrix) || matrix.length === 0) {
      if (errorMsg) throw new Error(errorMsg);
      return false;
    }

    if (!Array.isArray(matrix[0])) {
      if (errorMsg) throw new Error(errorMsg);
      return false;
    }

    return true;
  }

  private _getMaxColumns(matrix: any[][]): number {
    let maxCols = 0;
    for (let i = 0; i < matrix.length; i++) {
      const row = matrix[i];
      if (Array.isArray(row) && row.length > maxCols) {
        maxCols = row.length;
      }
    }
    return maxCols;
  }

  private _normalizeMatrix(matrix: any[][], maxColumns: number): any[][] {
    return matrix.map((row) => {
      const paddedRow = Array.isArray(row) ? [...row] : [row];
      while (paddedRow.length < maxColumns) {
        paddedRow.push('');
      }
      return paddedRow;
    });
  }

  private _applyValues(
    range: GoogleAppsScript.Spreadsheet.Range,
    data: any | any[][],
    valueInputOption: string
  ): void {
    const isMatrix = Array.isArray(data) && Array.isArray(data[0]);

    if (valueInputOption === ValueInputOption.raw) {
      range.setNumberFormat('@');

      if (isMatrix) {
        const stringMatrix = (data as any[][]).map((row) =>
          row.map((val) =>
            val !== null && val !== undefined ? val.toString() : ''
          )
        );
        range.setValues(stringMatrix);
      } else {
        const stringValue =
          data !== null && data !== undefined ? data.toString() : '';
        range.setValue(stringValue);
      }
    } else if (isMatrix) {
      range.setValues(data as any[][]);
    } else {
      range.setValue(data);
    }
  }

  private _verifyInputOption(valueInputOption?: string): string {
    if (!valueInputOption) {
      return ValueInputOption.user_entered;
    }

    const option = valueInputOption.toUpperCase();

    if (!Object.values(ValueInputOption).includes(option as any)) {
      throw new Error(
        `ValueError: Opção recebida '${valueInputOption}' é inválida. Use o objeto ValueInputOption.`
      );
    }

    return option;
  }

  private _verifyInsertOption(insertDataOption?: string): string {
    if (!insertDataOption) {
      return InsertDataOption.insert_rows;
    }

    const option = insertDataOption.toUpperCase();

    if (!Object.values(InsertDataOption).includes(option as any)) {
      throw new Error(
        `ValueError: Opção recebida '${insertDataOption}' é inválida. Use o objeto InsertDataOption.`
      );
    }

    return option;
  }

  private _verifyRenderOption(valueRenderOption?: string): string {
    if (!valueRenderOption) {
      return ValueRenderOption.formatted;
    }

    const option = valueRenderOption.toUpperCase();

    if (
      !Object.values(ValueRenderOption).includes(option as any) &&
      option !== 'FORMULA' &&
      option !== 'FORMATTED_VALUE' &&
      option !== 'UNFORMATTED_VALUE'
    ) {
      throw new Error(
        `ValueError: Opção recebida '${valueRenderOption}' é inválida. Use o objeto ValueRenderOption.`
      );
    }

    return option;
  }
}
