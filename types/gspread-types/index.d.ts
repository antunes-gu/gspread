// Type definitions for gs
// Generated using clasp-types

declare namespace gspread {

    /**
     * The main entry point to interact with gs
     * 
     * Script ID: **1mJmoX64rhmKabUDVYfPVt5xqaXEbS1JRTJCCMaTcqr9A5v_cmLiIo8ci**
     */
    export interface gs {

        ValueRenderOption: typeof ValueRenderOption;

        ValueInputOption: typeof ValueInputOption;

        InsertDataOption: typeof InsertDataOption;

        ExportFormat: typeof ExportFormat;

        /**
         * Cria uma instância de Cell a partir de uma notação A1 (ex: "B5") e um valor opcional.
         *
         * @returns Instância da classe Cell.
         */
        cellFromAddress(label: string, value?: any): Cell;

        /**
         * Cria uma instância de Cell informando linha, coluna e valor opcional.
         *
         * @returns Instância da classe Cell.
         */
        createCell(row: number, col: number, value?: any): Cell;

        /**
         * Abre a planilha ativa (se omitido) ou uma planilha específica por ID ou URL.
         *
         * @returns Instância da classe Spreadsheet.
         */
        open(idOrUrl?: string | null): Spreadsheet;

        /**
         * Abre uma planilha específica pelo seu ID.
         *
         * @returns Instância da classe Spreadsheet.
         */
        openById(id: string): Spreadsheet;

        /**
         * Abre uma planilha específica pela sua URL completa.
         *
         * @returns Instância da classe Spreadsheet.
         */
        openByUrl(url: string): Spreadsheet;

        /**
         * Abre diretamente uma aba (Worksheet) de uma planilha por ID/URL (ou da planilha ativa se null).
         *
         * @returns Instância da classe Worksheet.
         */
        openWorksheet(idOrUrl: string | null, title: string): Worksheet;

        /**
         * Converte de forma segura qualquer formato de data e hora para um objeto Date válido.
         * Utiliza tolerância para números seriais do Sheets e strings BR/ISO.
         *
         * @returns O objeto Date validado ou null se for impossível converter.
         */
        ensureDate(value: any): Date | null;

        /**
         * Formata datas para strings de forma rápida (BR ou ISO).
         * Não utiliza a API do Google e nem o Intl do JS.
         *
         * @returns A data formatada em String, ou null em caso de entrada inválida.
         */
        fmtData(value: any, includeTime?: boolean, iso?: boolean): string | null;

        /**
         * Converte uma hora (0 a 23) no índice sequencial dentro do dia operacional (0 a 23).
         * Útil para ordenar ou comparar horas que atravessam a meia-noite.
         *
         * @returns Índice operacional entre 0 e 23, ou -1 se inválido.
         */
        getHourIndex(value: any, startHour?: number, timeZone?: string): number;

        /**
         * Calcula o identificador da semana ISO-8601 no formato `W<NUMSEM>-<ANO>` (ex: "W51-2026").
         *
         * @returns A semana formatada no padrão ISO-8601 (ex: "W01-2027").
         */
        getIsoWeek(date: Date): string;

        /**
         * Calcula a data operacional de referência subtraindo a hora de início do turno.
         * Por padrão, o dia operacional inicia às 06:00 e encerra às 05:59:59 do dia seguinte.
         *
         * @returns A data operacional formatada ou null se o valor informado for inválido.
         */
        getOperationalDate(value?: any, startHour?: number, iso?: boolean, timeZone?: string): string | null;

        /**
         * Extrai a hora inteira (0 a 23) de valores de horário do Sheets
         * (Date, texto como "06:00", inteiro 0..23 ou fração de dia < 1).
         *
         * @returns Hora entre 0 e 23, ou null se inválido.
         */
        parseHour(value: any, timeZone?: string): number | null;

        /**
         * Normaliza textos para comparação e busca.
         * Remove acentos, converte para minúsculas e reduz múltiplos espaços.
         *
         * @returns O texto normalizado.
         */
        normalizeTxt(text: any, cleanSeparators?: boolean): string;

        /**
         * Limpa um valor bruto de célula, removendo espaços extras de strings
         * e convertendo null/undefined para string vazia.
         *
         * @returns O valor limpo (string aparada, string vazia ou o tipo original).
         */
        cleanCell(value: unknown): any;

        /**
         * Converte a letra de uma coluna do Sheets para seu número correspondente (começa em 1).
         * Ex: "A" -> 1, "J" -> 10, "AA" -> 27.
         *
         * @returns O número da coluna (base 1).
         */
        colToNumber(col: string): number;

        /**
         * Sobrecarga 1: Extrai propriedades específicas de uma Lista de Objetos.
         */
        extract<T extends Record<string, any>>(data: T[], columns: (string | keyof T)[]): Partial<T>[];

        /**
         * Sobrecarga 2: Extrai colunas específicas de uma Matriz 2D (por índices ou nomes de cabeçalho).
         */
        extract(data: any[][], columns: (string | number)[], head?: number): any[][];

        /**
         * Lê o valor de uma célula em uma matriz 2D usando coordenadas reais da planilha (linha e coluna),
         * compensando a célula de origem caso a matriz tenha sido lida de um intervalo específico.
         *
         * @returns O valor da célula ou string vazia se estiver fora dos limites.
         */
        getMatrixValue(matrix: any[][], row: number, col: string | number, originRow: number, originCol: string | number): any;

        /**
         * Sobrecarga 1: Mescla duas Listas de Objetos usando uma propriedade chave (LEFT JOIN).
         */
        merge<T extends Record<string, any>, U extends Record<string, any>>(target: T[], source: U[], keyTarget: string | keyof T, keySource?: string | keyof U): (T & Partial<U>)[];

        /**
         * Sobrecarga 2: Mescla duas Matrizes 2D anexando as colunas da matriz secundária (PROCV em memória).
         */
        merge(target: any[][], source: any[][], keyTarget: string | number, keySource?: string | number, headTarget?: number, headSource?: number): any[][];

    }

    /**
     * Inicializa o objeto da célula.
     */
    export interface Cell {

        col: number;

        row: number;

        value: any;

        /**
         * Retorna a notação A1 da célula (ex: linha 1, coluna 1 vira "A1").
         */
        getAddress(): string;

        /**
         * Retorna o valor da célula convertido para número, ou null se não for possível.
         */
        getNumericValue(): number | null;

        /**
         * Converte a célula em um objeto JSON puro.
         */
        toJSON(): object;

        /**
         * Retorna uma representação em string da célula para debug.
         */
        toString(): string;

    }

    /**
     * Inicializa o objeto da Planilha.
     */
    export interface Spreadsheet {

        file: GoogleAppsScript.Spreadsheet.Spreadsheet;

        id: string | null;

        addWorksheet(title: string, rows?: number, cols?: number, index?: number | null): Worksheet;

        delWorksheet(worksheet: string | Worksheet): void;

        /**
         * Exporta a planilha (ou uma aba específica) no formato especificado.
         *
         * @returns O arquivo exportado.
         */
        export(format?: string, worksheet?: Worksheet | null): GoogleAppsScript.Base.Blob;

        /**
         * Tenta acessar uma aba pelo título. Se ela não existir, cria e a retorna.
         */
        getOrCreate(title: string, rows?: number, cols?: number, index?: number | null): Worksheet;

        /**
         * Retorna a 1ª worksheet do arquivo da planilha.
         */
        getSheet1(): Worksheet;

        /**
         * Retorna o título (nome) do arquivo da planilha.
         */
        getTitle(): string;

        /**
         * Retorna a URL direta da planilha.
         */
        getUrl(): string;

        getWorksheet(index: number): Worksheet;

        getWorksheetById(id: number): Worksheet;

        worksheet(title: string): Worksheet;

        /**
         * Retorna uma lista com todas as abas da planilha.
         */
        worksheets(exclude_hidden?: boolean): Worksheet[];

    }

    /**
     * Inicializa o objeto da aba.
     */
    export interface Worksheet {

        sheet: GoogleAppsScript.Spreadsheet.Sheet;

        spreadsheet: Spreadsheet;

        /**
         * Retorna um objeto Cell correspondente a uma célula específica usando notação A1.
         */
        acell(label: string, options?: RenderOptions): Cell;

        /**
         * Adiciona uma única linha de dados ao final da planilha.
         */
        appendRow(values: any[], options?: InsertOptions): Worksheet;

        /**
         * Adiciona múltiplas linhas de dados de uma só vez ao final da planilha.
         */
        appendRows(rows: any[][], options?: InsertOptions): Worksheet;

        /**
         * Limpa várias áreas específicas da planilha de uma só vez.
         */
        batchClear(ranges: string[], keepFormat?: boolean): Worksheet;

        /**
         * Retorna um objeto Cell correspondente a uma célula específica usando linha e coluna.
         */
        cell(row: number, col: number, options?: RenderOptions): Cell;

        /**
         * Limpa a aba inteira.
         */
        clear(keepFormat?: boolean): Worksheet;

        /**
         * Retorna o número total de colunas preenchidas na aba.
         */
        columnCount(): number;

        /**
         * Retorna todos os valores de uma coluna específica.
         */
        colValues(index: number): any[];

        /**
         * Copia todos os dados desta worksheet para uma worksheet de destino.
         * Se filtros forem fornecidos, apenas as linhas correspondentes serão copiadas.
         */
        copyTo(destWs: Worksheet, filters?: FilterRule[], head?: number): Worksheet;

        /**
         * Exclui uma ou mais colunas da planilha fisicamente.
         */
        deleteColumns(index: number, numCols?: number): Worksheet;

        /**
         * Exclui uma ou mais linhas da planilha fisicamente.
         */
        deleteRows(index: number, numRows?: number): Worksheet;

        /**
         * Exporta exclusivamente esta aba no formato especificado.
         *
         * @returns O arquivo exportado.
         */
        export(format?: string): GoogleAppsScript.Base.Blob;

        /**
         * Encontra a primeira célula que contém o valor ou que corresponda ao Regex.
         */
        find(query: any): Cell | null;

        /**
         * Encontra todas as células que contêm o valor ou que correspondam ao Regex.
         */
        findAll(query: any): Cell[];

        /**
         * Retorna todos os valores da planilha como uma lista de objetos mapeados pelo cabeçalho.
         * Se a chave de agrupamento (groupKey) for fornecida, retorna um Dicionário contendo Arrays de objetos.
         */
        getAllRecords(head?: number, groupKey?: string | null, empty2zero?: boolean, default_blank?: any): Record<string, any>[] | Record<string, Record<string, any>[]>;

        /**
         * Retorna todos os valores da planilha como uma lista de listas.
         */
        getAllValues(): any[][];

        getData(_range?: string | null, _getDisplayValues?: boolean): void;

        /**
         * Retorna o ID único (GID) da aba.
         */
        getId(): string;

        /**
         * Retorna o índice numérico da aba na planilha (começa em 1).
         */
        getIndex(): number;

        /**
         * Mapeia os dados da planilha de forma dinâmica e inteligente, buscando pelos cabeçalhos configurados.
         */
        getMappedRecords(config: HeaderConfig[], groupKey?: string | null, empty2zero?: boolean, default_blank?: any, searchLimit?: number): Record<string, any>[] | Record<string, Record<string, any>[]>;

        /**
         * Retorna o nome da aba.
         */
        getTitle(): string;

        /**
         * Retorna a URL direta da aba.
         */
        getUrl(): string;

        /**
         * Retorna os valores de um intervalo específico da planilha.
         *
         * @returns Uma matriz bidimensional com os valores do intervalo.
         */
        getWithRange(range: string): any[][];

        /**
         * Insere uma linha de dados em uma posição específica, empurrando as demais para baixo.
         */
        insertRow(index: number, values: any[], options?: UpdateOptions): Worksheet;

        /**
         * Insere múltiplas linhas de dados em uma posição específica.
         */
        insertRows(index: number, rows: any[][], options?: UpdateOptions): Worksheet;

        /**
         * Retorna o número máximo de colunas alocadas na aba.
         */
        maxColumns(): number;

        /**
         * Retorna o número máximo de linhas alocadas na aba.
         */
        maxRows(): number;

        /**
         * Redimensiona a planilha para ter exatamente o número de linhas e colunas especificado.
         */
        resize(rows: number, cols: number): Worksheet;

        /**
         * Retorna o número total de linhas preenchidas na aba.
         */
        rowCount(): number;

        /**
         * Retorna todos os valores de uma linha específica.
         */
        rowValues(index: number): any[];

        /**
         * Atualiza um intervalo de células com novos valores.
         */
        update(range: string, values: any[][], options?: UpdateOptions): Worksheet;

        /**
         * Atualiza o valor de uma célula específica usando notação A1.
         */
        updateACell(range: string, value: any, options?: UpdateOptions): Worksheet;

        /**
         * Atualiza o valor de uma célula específica passando linha e coluna.
         */
        updateCell(row: number, col: number, value: any, options?: UpdateOptions): Worksheet;

    }

    export interface FilterRule {

        /**
         * O índice da coluna (começa em 0). Ex: Coluna A = 0
         */
        col: number;

        /**
         * Se true, o filtro será parcial (ex: procurar "João" dentro de "João Silva"). Padrão: false
         */
        partial?: boolean;

        /**
         * O valor exato para filtrar, ou um Array de valores aceitos.
         */
        val: string | number | boolean | (string | number | boolean)[];

    }

    export interface HeaderConfig {

        /**
         * O nome da chave que vai aparecer no seu Objeto final (Ex: 'idade')
         */
        id: string;

        /**
         * Se true, a função aborta caso não encontre esta coluna na planilha
         */
        required?: boolean;

        /**
         * Lista de palavras aceitas para achar essa coluna (Ex: ['Idade', 'Idades', 'Anos'])
         */
        terms: string[];

    }

    export interface InsertOptions {

        insertDataOption?: InsertDataOption;

        valueInputOption?: ValueInputOption;

    }

    export interface RenderOptions {

        valueRenderOption?: ValueRenderOption;

    }

    export interface UpdateOptions {

        valueInputOption?: ValueInputOption;

    }

    /**
     * Opções de formato para exportação.
     */
    export enum ExportFormat {

        csv,

        excel,

        open_office_sheet,

        pdf,

        tsv,

        zipped_html,

    }

    /**
     * Opções para o comportamento de inserção física de linhas.
     */
    export enum InsertDataOption {

        insert_rows,

        overwrite,

    }

    /**
     * Opções para a forma como os dados inseridos devem ser interpretados.
     */
    export enum ValueInputOption {

        raw,

        user_entered,

    }

    /**
     * Opções para a forma como os dados lidos devem ser renderizados.
     */
    export enum ValueRenderOption {

        formatted,

        formula,

        unformatted,

    }

}

declare var gs: gspread.gs;