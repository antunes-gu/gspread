function isValidDate(value: unknown): value is Date {
  return (
    value !== null &&
    typeof value === 'object' &&
    (value instanceof Date || Object.prototype.toString.call(value) === '[object Date]') &&
    !isNaN((value as Date).getTime())
  );
}

/**
 * Converte de forma segura qualquer formato de data e hora para um objeto Date válido.
 * Utiliza tolerância para números seriais do Sheets e strings BR/ISO.
 *
 * @param value - O valor bruto recebido da planilha.
 * @returns O objeto Date validado ou null se for impossível converter.
 * @public
 */
export function ensureDate(value: any): Date | null {
  if (value === null || value === undefined || value === '') return null;

  if (isValidDate(value)) {
    return value;
  }

  if (typeof value === 'number') {
    if (value > 20000 && value < 100000) {
      const d = new Date(Math.round((value - 25569) * 86400 * 1000));
      d.setMinutes(d.getMinutes() + d.getTimezoneOffset());
      return d;
    }

    const d = new Date(value);
    if (!isNaN(d.getTime())) return d;
  }

  if (typeof value === 'string') {
    const clean = value.trim();

    const br = clean.match(
      /^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})(?:\s+(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?)?/
    );
    if (br) {
      const fullYear = br[3].length === 2 ? `20${br[3]}` : br[3];
      const d = new Date(
        parseInt(fullYear, 10),
        parseInt(br[2], 10) - 1,
        parseInt(br[1], 10),
        br[4] ? parseInt(br[4], 10) : 0,
        br[5] ? parseInt(br[5], 10) : 0,
        br[6] ? parseInt(br[6], 10) : 0
      );
      if (!isNaN(d.getTime())) return d;
    }

    const us = clean.match(
      /^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})(?:\s+(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?)?/
    );
    if (us) {
      const d = new Date(
        parseInt(us[1], 10),
        parseInt(us[2], 10) - 1,
        parseInt(us[3], 10),
        us[4] ? parseInt(us[4], 10) : 0,
        us[5] ? parseInt(us[5], 10) : 0,
        us[6] ? parseInt(us[6], 10) : 0
      );
      if (!isNaN(d.getTime())) return d;
    }

    const d = new Date(value);
    if (!isNaN(d.getTime())) return d;
  }

  return null;
}

/**
 * Formata datas para strings de forma rápida (BR ou ISO).
 * Não utiliza a API do Google e nem o Intl do JS.
 *
 * @param value - Qualquer valor de data (String, Serial Numérico ou Date).
 * @param includeTime - Se true, inclui a hora (HH:mm). Padrão: false.
 * @param iso - Se true, formata como YYYY-MM-DD (padrão false: DD/MM/YYYY).
 * @returns A data formatada em String, ou null em caso de entrada inválida.
 * @public
 */
export function fmtData(
  value: any,
  includeTime?: boolean,
  iso?: boolean
): string | null {
  const d = ensureDate(value);
  if (!d) return null;

  const withTime = includeTime ?? false;
  const useIso = iso ?? false;
  const day = String(d.getDate()).padStart(2, '0');
  const month = String(d.getMonth() + 1).padStart(2, '0');
  const year = d.getFullYear();

  const datePart = useIso ? `${year}-${month}-${day}` : `${day}/${month}/${year}`;
  if (!withTime) return datePart;

  const hours = String(d.getHours()).padStart(2, '0');
  const minutes = String(d.getMinutes()).padStart(2, '0');

  return `${datePart} ${hours}:${minutes}`;
}

/**
 * Extrai a hora inteira (0 a 23) de valores de horário do Sheets
 * (Date, texto como "06:00", inteiro 0..23 ou fração de dia < 1).
 *
 * @param value - Valor bruto da célula de horário.
 * @param timeZone - (Opcional) Fuso horário para formatar objetos Date.
 * @returns Hora entre 0 e 23, ou null se inválido.
 * @public
 */
export function parseHour(value: any, timeZone?: string): number | null {
  if (value === null || value === undefined || value === '') return null;

  if (isValidDate(value)) {
    if (timeZone) {
      const h = parseInt(Utilities.formatDate(value, timeZone, 'H'), 10);
      return !isNaN(h) && h >= 0 && h <= 23 ? h : null;
    }
    return value.getHours();
  }

  if (typeof value === 'number' && !isNaN(value)) {
    if (value >= 0 && value < 1) {
      return Math.floor(value * 24) % 24;
    }
    const intHour = Math.floor(value);
    return intHour >= 0 && intHour <= 23 ? intHour : null;
  }

  const str = String(value).trim();
  const match = str.match(/^(\d{1,2})/);
  if (match) {
    const h = parseInt(match[1], 10);
    return !isNaN(h) && h >= 0 && h <= 23 ? h : null;
  }

  return null;
}

/**
 * Calcula a data operacional de referência subtraindo a hora de início do turno.
 * Por padrão, o dia operacional inicia às 06:00 e encerra às 05:59:59 do dia seguinte.
 *
 * @param value - (Opcional) Data/hora de referência. Se omitido ou null, utiliza o momento atual.
 * @param startHour - (Opcional) Hora de início do dia operacional (0 a 23). Padrão: 6.
 * @param iso - (Opcional) Se true, retorna YYYY-MM-DD; se false, DD/MM/YYYY. Padrão: true.
 * @param timeZone - (Opcional) Fuso horário para formatação via Utilities.formatDate.
 * @returns A data operacional formatada ou null se o valor informado for inválido.
 * @public
 */
export function getOperationalDate(
  value?: any,
  startHour?: number,
  iso?: boolean,
  timeZone?: string
): string | null {
  const baseDate = value === undefined || value === null ? new Date() : ensureDate(value);
  if (!baseDate) return null;

  const offsetHours =
    typeof startHour === 'number' && !isNaN(startHour) ? startHour : 6;
  const adjusted = new Date(baseDate.getTime() - offsetHours * 60 * 60 * 1000);
  const useIso = iso ?? true;

  if (timeZone) {
    return Utilities.formatDate(
      adjusted,
      timeZone,
      useIso ? 'yyyy-MM-dd' : 'dd/MM/yyyy'
    );
  }

  return fmtData(adjusted, false, useIso);
}

/**
 * Converte uma hora (0 a 23) no índice sequencial dentro do dia operacional (0 a 23).
 * Útil para ordenar ou comparar horas que atravessam a meia-noite.
 *
 * @param value - Hora bruta (número 0..23, Date, texto "06:00" ou fração de dia).
 * @param startHour - (Opcional) Hora de início do dia operacional (0 a 23). Padrão: 6.
 * @param timeZone - (Opcional) Fuso horário quando o valor for Date.
 * @returns Índice operacional entre 0 e 23, ou -1 se inválido.
 * @public
 */
export function getHourIndex(
  value: any,
  startHour?: number,
  timeZone?: string
): number {
  const parsed = parseHour(value, timeZone);
  if (parsed === null) return -1;

  const rawStart =
    typeof startHour === 'number' && !isNaN(startHour)
      ? Math.floor(startHour)
      : 6;

  const offset = ((rawStart % 24) + 24) % 24;
  return (parsed - offset + 24) % 24;
}

/**
 * Calcula o identificador da semana ISO-8601 no formato `W<NUMSEM>-<ANO>` (ex: "W51-2026").
 *
 * @param date - A data de referência.
 * @returns A semana formatada no padrão ISO-8601 (ex: "W01-2027").
 * @public
 */
export function getIsoWeek(date: Date): string {
  const utc = new Date(Date.UTC(date.getFullYear(), date.getMonth(), date.getDate()));
  // domingo é 0 e segunda..sábado são 1..6, mas na ISO-8601 a semana vai de segunda (1) a domingo (7), então 0 || 7 converte domingo para 7.
  const dayNum = utc.getUTCDay() || 7;

  utc.setUTCDate(utc.getUTCDate() + 4 - dayNum);

  const isoYear = utc.getUTCFullYear();
  const yearStart = Date.UTC(isoYear, 0, 1);
  const week = Math.ceil(((utc.getTime() - yearStart) / 86400000 + 1) / 7);

  return `W${String(week).padStart(2, '0')}-${isoYear}`;
}
