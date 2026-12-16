import { Cell } from '@/core/Cell';
import { Spreadsheet } from '@/core/Spreadsheet';
import type { Worksheet } from '@/core/Worksheet';

/**
 * Abre a planilha ativa (se omitido) ou uma planilha específica por ID ou URL.
 *
 * @param idOrUrl - (Opcional) O ID ou URL completa da planilha do Google Sheets.
 * @returns Instância da classe Spreadsheet.
 * @public
 */
export function open(idOrUrl?: string | null): Spreadsheet {
  return new Spreadsheet(idOrUrl ?? null);
}

/**
 * Abre uma planilha específica pelo seu ID.
 *
 * @param id - O ID da planilha do Google Sheets.
 * @returns Instância da classe Spreadsheet.
 * @public
 */
export function openById(id: string): Spreadsheet {
  return new Spreadsheet(id);
}

/**
 * Abre uma planilha específica pela sua URL completa.
 *
 * @param url - A URL completa da planilha do Google Sheets.
 * @returns Instância da classe Spreadsheet.
 * @public
 */
export function openByUrl(url: string): Spreadsheet {
  return new Spreadsheet(url);
}

/**
 * Abre diretamente uma aba (Worksheet) de uma planilha por ID/URL (ou da planilha ativa se null).
 *
 * @param idOrUrl - O ID ou URL da planilha, ou null para usar a planilha ativa.
 * @param title - O nome exato da aba desejada.
 * @returns Instância da classe Worksheet.
 * @public
 */
export function openWorksheet(
  idOrUrl: string | null,
  title: string
): Worksheet {
  return new Spreadsheet(idOrUrl).worksheet(title);
}

/**
 * Cria uma instância de Cell informando linha, coluna e valor opcional.
 *
 * @param row - O número da linha (começa em 1).
 * @param col - O número da coluna (começa em 1).
 * @param value - (Opcional) O valor contido na célula.
 * @returns Instância da classe Cell.
 * @public
 */
export function createCell(row: number, col: number, value?: any): Cell {
  return new Cell(row, col, value ?? '');
}

/**
 * Cria uma instância de Cell a partir de uma notação A1 (ex: "B5") e um valor opcional.
 *
 * @param label - A notação A1 da célula (ex: "B5").
 * @param value - (Opcional) O valor contido na célula.
 * @returns Instância da classe Cell.
 * @public
 */
export function cellFromAddress(label: string, value?: any): Cell {
  return Cell.fromAddress(label, value ?? '');
}
