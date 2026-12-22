import { Worksheet } from './Worksheet';
import { ExportFormat } from '@/types/schemas';

/**
 * Inicializa o objeto da Planilha.
 * @class
 * @public
 */
export class Spreadsheet {
  /** @public */
  id: string | null;
  /** @public */
  file: GoogleAppsScript.Spreadsheet.Spreadsheet;

  /**
   * Inicializa o objeto da Planilha.
   *
   * @param id - O ID ou URL da planilha. Se não fornecido, usa a planilha ativa.
   * @public
   */
  constructor(id?: string | null) {
    let cleanId = id ? id.trim() : null;
    if (cleanId) {
      const match = cleanId.match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
      if (match) {
        cleanId = match[1];
      }
    }

    this.file = cleanId
      ? SpreadsheetApp.openById(cleanId)
      : SpreadsheetApp.getActiveSpreadsheet();
    this.id = cleanId || (this.file ? this.file.getId() : null);
  }

  /**
   * Retorna a URL direta da planilha.
   * @public
   */
  get url(): string {
    return this.file.getUrl();
  }

  /**
   * Retorna a URL direta da planilha.
   * @public
   */
  getUrl(): string {
    return this.file.getUrl();
  }

  /**
   * Retorna o título (nome) do arquivo da planilha.
   * @public
   */
  get title(): string {
    return this.file.getName();
  }

  /**
   * Retorna o título (nome) do arquivo da planilha.
   * @public
   */
  getTitle(): string {
    return this.file.getName();
  }

  /**
   * Retorna a 1ª worksheet do arquivo da planilha.
   * @public
   */
  get sheet1(): Worksheet {
    return this.getSheet1();
  }

  /**
   * Retorna a 1ª worksheet do arquivo da planilha.
   * @public
   */
  getSheet1(): Worksheet {
    const sheets = this.file.getSheets();
    if (sheets.length === 0) {
      throw new Error('WorksheetNotFound: A planilha não possui abas.');
    }
    return new Worksheet(this, sheets[0]);
  }

  /** @public */
  worksheet(title: string): Worksheet {
    const sheet = this.file.getSheetByName(title);
    if (!sheet) {
      throw new Error(`WorksheetNotFound: Aba '${title}' não encontrada.`);
    }
    return new Worksheet(this, sheet);
  }

  /**
   * Retorna uma lista com todas as abas da planilha.
   *
   * @param exclude_hidden - Se true, ignora as abas ocultas.
   * @public
   */
  worksheets(exclude_hidden?: boolean): Worksheet[] {
    let sheets = this.file.getSheets();

    if (exclude_hidden) {
      sheets = sheets.filter((sheet) => !sheet.isSheetHidden());
    }

    return sheets.map((sheet) => new Worksheet(this, sheet));
  }

  /** @public */
  getWorksheet(index: number): Worksheet {
    const sheets = this.file.getSheets();

    if (index < 0 || index >= sheets.length) {
      throw new Error(
        `WorksheetNotFound: Não existe aba no índice ${index}. A planilha tem ${sheets.length} aba(s).`
      );
    }

    return new Worksheet(this, sheets[index]);
  }

  /** @public */
  getWorksheetById(id: number): Worksheet {
    const sheets = this.file.getSheets();
    const sheet = sheets.find((s) => s.getSheetId() === id);

    if (!sheet) {
      throw new Error(`WorksheetNotFound: Aba com Id '${id}' não encontrada.`);
    }

    return new Worksheet(this, sheet);
  }

  /** @public */
  addWorksheet(
    title: string,
    rows?: number,
    cols?: number,
    index?: number | null
  ): Worksheet {
    const targetRows = rows ?? 1000;
    const targetCols = cols ?? 26;
    const targetIndex = index ?? null;
    let sheet: GoogleAppsScript.Spreadsheet.Sheet;

    try {
      if (targetIndex !== null) {
        sheet = this.file.insertSheet(title, targetIndex);
      } else {
        sheet = this.file.insertSheet(title);
      }
    } catch {
      throw new Error(
        `Erro ao criar aba: Já existe uma aba com o nome '${title}'.`
      );
    }

    const currentRows = sheet.getMaxRows();
    if (targetRows && targetRows < currentRows) {
      sheet.deleteRows(targetRows + 1, currentRows - targetRows);
    } else if (targetRows && targetRows > currentRows) {
      sheet.insertRowsAfter(currentRows, targetRows - currentRows);
    }

    const currentCols = sheet.getMaxColumns();
    if (targetCols && targetCols < currentCols) {
      sheet.deleteColumns(targetCols + 1, currentCols - targetCols);
    } else if (targetCols && targetCols > currentCols) {
      sheet.insertColumnsAfter(currentCols, targetCols - currentCols);
    }

    return new Worksheet(this, sheet);
  }

  /** @public */
  delWorksheet(worksheet: Worksheet | string): void {
    let sheet: GoogleAppsScript.Spreadsheet.Sheet | null = null;
    if (worksheet instanceof Worksheet) {
      sheet = worksheet.sheet;
    } else if (typeof worksheet === 'string') {
      sheet = this.file.getSheetByName(worksheet);

      if (!sheet) {
        throw new Error(
          `WorksheetNotFound: Aba '${worksheet}' não encontrada para exclusão.`
        );
      }
    } else {
      throw new Error(
        'TypeError: O parâmetro deve ser uma string (nome da aba) ou um objeto Worksheet.'
      );
    }

    this.file.deleteSheet(sheet);
  }

  /**
   * Tenta acessar uma aba pelo título. Se ela não existir, cria e a retorna.
   *
   * @param title - O nome da aba desejada.
   * @param rows - (Opcional) Número de linhas caso a aba seja criada.
   * @param cols - (Opcional) Número de colunas caso a aba seja criada.
   * @param index - (Opcional) Posição da aba caso seja criada.
   * @public
   */
  getOrCreate(
    title: string,
    rows?: number,
    cols?: number,
    index?: number | null
  ): Worksheet {
    try {
      return this.worksheet(title);
    } catch {
      return this.addWorksheet(title, rows, cols, index);
    }
  }

  /**
   * Exporta a planilha (ou uma aba específica) no formato especificado.
   *
   * @param format - O formato de exportação (use ExportFormat).
   * @param worksheet - (Opcional) A aba específica que deseja exportar.
   * @returns O arquivo exportado.
   * @public
   */
  export(
    format?: string,
    worksheet?: Worksheet | null
  ): GoogleAppsScript.Base.Blob {
    const targetFormat = format ?? ExportFormat.pdf;
    const targetWs = worksheet ?? null;

    if (!Object.values(ExportFormat).includes(targetFormat as ExportFormat)) {
      throw new Error(`ValueError: Formato '${targetFormat}' inválido.`);
    }

    let url = `https://docs.google.com/spreadsheets/d/${this.id}/export?format=${targetFormat}`;

    if (targetWs) {
      url += `&gid=${targetWs.id}`;
    }

    const options: GoogleAppsScript.URL_Fetch.URLFetchRequestOptions = {
      headers: { Authorization: `Bearer ${ScriptApp.getOAuthToken()}` },
      muteHttpExceptions: true,
    };

    const response = UrlFetchApp.fetch(url, options);

    if (response.getResponseCode() !== 200) {
      throw new Error(
        `Erro ao exportar planilha: ${response.getContentText()}`
      );
    }

    const blob = response.getBlob();
    const fileName = targetWs
      ? `${this.file.getName()} - ${targetWs.title}`
      : this.file.getName();
    blob.setName(`${fileName}.${targetFormat}`);

    return blob;
  }
}
