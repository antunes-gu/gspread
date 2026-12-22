declare namespace google {

    namespace script {

        export interface Runner {

            withSuccessHandler(handler: Function): Runner;

            withFailureHandler(handler: (error: Error) => void): Runner;

            withUserObject(object: any): Runner;

            cellFromAddress(label: string, value?: any): void //Cell;

            createCell(row: number, col: number, value?: any): void //Cell;

            open(idOrUrl?: string | null): void //Spreadsheet;

            openById(id: string): void //Spreadsheet;

            openByUrl(url: string): void //Spreadsheet;

            openWorksheet(idOrUrl: string | null, title: string): void //Worksheet;

            ensureDate(value: any): void;

            fmtData(value: any, includeTime?: boolean, iso?: boolean): void;

            getHourIndex(value: any, startHour?: number, timeZone?: string): void //number;

            getIsoWeek(date: Date): void //string;

            getOperationalDate(value?: any, startHour?: number, iso?: boolean, timeZone?: string): void;

            parseHour(value: any, timeZone?: string): void;

            normalizeTxt(text: any, cleanSeparators?: boolean): void //string;

            cleanCell(value: unknown): void //any;

            colToNumber(col: string): void //number;

            extract<T extends Record<string, any>>(data: T[], columns: (string | keyof T)[]): void;

            getMatrixValue(matrix: any[][], row: number, col: string | number, originRow: number, originCol: string | number): void //any;

            merge<T extends Record<string, any>, U extends Record<string, any>>(target: T[], source: U[], keyTarget: string | keyof T, keySource?: string | keyof U): void;

        }

        export let run: Runner;

    }

}

