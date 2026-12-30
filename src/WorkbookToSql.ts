import { Workbook, Worksheet } from 'exceljs';
import { CellReference, Token, parseTemplate, referencesIn } from './SqlTemplate';

/**
 * Interface for a range of cells
 */
interface CellRange {
  startRow: number;
  startCol: number;
  endRow?: number;
  endCol?: number;
  isOpenRange: boolean;
}

/** Looks up the cell value for a reference */
type ReadCell = (ref: CellReference) => any;

/**
 * A SQL statement with its values kept separate
 */
export interface ParameterizedQuery {
  sql: string;
  values: any[];
}

export interface ParameterizedSqlOptions {
  /**
   * Writes the placeholder for a value, given its position starting at 1.
   * Defaults to PostgreSQL's $1, $2. Use () => '?' for MySQL and SQLite.
   */
  placeholder?: (position: number) => string;
}

/**
 * Converts Excel workbook and SQL templates to SQL queries
 *
 * Values are escaped with standard SQL quoting. MySQL also treats a backslash as
 * an escape by default, so use workbookToParameterizedSql there.
 *
 * @param workbook - The Excel workbook
 * @param templates - Array of SQL template strings with cell references
 * @returns Array of generated SQL queries
 */
export function workbookToSql(workbook: Workbook, templates: string[]): string[] {
  return expandTemplates(workbook, templates, renderInline);
}

/**
 * Converts Excel workbook and SQL templates to SQL queries with placeholders,
 * and the values to pass to the database driver alongside them
 *
 * @param workbook - The Excel workbook
 * @param templates - Array of SQL template strings with cell references
 * @param options - How to write placeholders
 * @returns Array of queries, each with its values
 */
export function workbookToParameterizedSql(
  workbook: Workbook,
  templates: string[],
  options: ParameterizedSqlOptions = {}
): ParameterizedQuery[] {
  const placeholder = options.placeholder ?? (position => `$${position}`);
  return expandTemplates(workbook, templates, (tokens, read) => renderParameterized(tokens, read, placeholder));
}

/**
 * Renders each template once, or once per row if it contains an open range
 */
function expandTemplates<T>(
  workbook: Workbook,
  templates: string[],
  render: (tokens: Token[], read: ReadCell) => T
): T[] {
  return templates.flatMap(template => {
    const tokens = parseTemplate(template);
    const references = referencesIn(tokens);

    if (!references.some(ref => ref.isOpenRange)) {
      return [render(tokens, ref => getCellValue(workbook, ref.sheetName, ref.startCell))];
    }

    const results: T[] = [];
    const rowCount = countRows(workbook, references);
    for (let rowIndex = 0; rowIndex < rowCount; rowIndex++) {
      results.push(render(tokens, ref => readRow(workbook, ref, rowIndex)));
    }
    return results;
  });
}

/**
 * Finds the length of the longest range
 */
function countRows(workbook: Workbook, references: CellReference[]): number {
  let rowCount = 0;

  for (const ref of references) {
    const range = parseCellRange(ref);
    if (range.isOpenRange) {
      const sheet = workbook.getWorksheet(ref.sheetName);
      if (sheet) {
        rowCount = Math.max(rowCount, findLastRowInColumn(sheet, range.startCol) - range.startRow + 1);
      }
    } else if (range.endRow !== undefined) {
      rowCount = Math.max(rowCount, range.endRow - range.startRow + 1);
    }
  }

  return rowCount;
}

/**
 * Reads the value of a reference for one row of the expansion
 */
function readRow(workbook: Workbook, ref: CellReference, rowIndex: number): any {
  if (!ref.isOpenRange && !ref.endCell) {
    return getCellValue(workbook, ref.sheetName, ref.startCell);
  }

  const range = parseCellRange(ref);
  const row = range.startRow + rowIndex;
  if (range.endRow !== undefined && row > range.endRow) {
    throw new Error(`Range ${ref.source} is shorter than the other ranges in its template`);
  }
  return getCellValue(workbook, ref.sheetName, getCellId(range.startCol, row));
}

/**
 * Writes a statement with its values escaped in place
 */
function renderInline(tokens: Token[], read: ReadCell): string {
  let sql = '';

  for (const token of tokens) {
    if (token.kind === 'sql') {
      sql += token.text;
    } else if (token.kind === 'quoted') {
      sql += renderQuoted(token, read);
    } else {
      const value = formatBareValue(read(token.ref), token.ref);
      // Keep a minus sign and a negative number from becoming a -- comment
      sql += sql.endsWith('-') && value.startsWith('-') ? ` ${value}` : value;
    }
  }

  return sql;
}

/**
 * Writes a statement with placeholders, and collects its values
 */
function renderParameterized(
  tokens: Token[],
  read: ReadCell,
  placeholder: (position: number) => string
): ParameterizedQuery {
  const values: any[] = [];
  const bind = (value: any) => {
    values.push(value);
    return placeholder(values.length);
  };

  const sql = tokens.map(token => {
    if (token.kind === 'sql') return token.text;
    if (token.kind === 'bare') return bind(bareParameter(read(token.ref)));

    // An identifier can't be a parameter
    if (token.quote !== "'") return renderQuoted(token, read);

    if (token.prefix && token.prefix !== 'N') {
      throw new Error(`Cell references are not supported inside ${token.prefix}'...' strings when using parameters`);
    }
    // The placeholder stands for the whole string, including any text around the reference
    return bind(token.parts
      .map(part => typeof part === 'string' ? part.replace(/''/g, "'") : toText(read(part)))
      .join(''));
  }).join('');

  return { sql, values };
}

/**
 * Writes a quoted string or identifier, escaping the values inside it
 */
function renderQuoted(token: Extract<Token, { kind: 'quoted' }>, read: ReadCell): string {
  const { quote, prefix, parts } = token;
  const content = parts.map(part => {
    if (typeof part === 'string') return part;
    const text = toText(read(part)).split(quote).join(quote + quote);
    return prefix === 'E' ? text.replace(/\\/g, '\\\\') : text;
  }).join('');
  return prefix + quote + content + quote;
}

/**
 * Formats a value for a reference that isn't inside quotes. Only numbers, booleans
 * and empty cells can be written there safely.
 */
function formatBareValue(value: any, ref: CellReference): string {
  if (value === null || value === undefined) return 'NULL';

  const text = toText(value);
  if (text === '') return "''";
  if (typeof value === 'boolean' || /^[+-]?(\d+\.?\d*|\.\d+)(e[+-]?\d+)?$/i.test(text)) return text;

  throw new Error(`${ref.source} is not quoted in its template, but the cell contains text: ${JSON.stringify(text)}`);
}

/**
 * Keeps the types a driver understands, and turns anything else into text
 */
function bareParameter(value: any): any {
  if (value === null || value === undefined) return null;
  if (typeof value === 'number' || typeof value === 'boolean' || value instanceof Date) return value;
  return toText(value);
}

/**
 * Converts a cell value to text
 */
function toText(value: any): string {
  return value === null || value === undefined ? '' : String(value);
}

/**
 * Parses a cell reference into a range
 * 
 * @param ref - Cell reference
 * @returns Cell range with row and column indices
 */
function parseCellRange(ref: CellReference): CellRange {
  const startCoords = parseCellCoordinates(ref.startCell);
  let endCoords = undefined;
  
  if (ref.endCell) {
    endCoords = parseCellCoordinates(ref.endCell);
  }
  
  return {
    startRow: startCoords.row,
    startCol: startCoords.col,
    endRow: endCoords?.row,
    endCol: endCoords?.col,
    isOpenRange: ref.isOpenRange
  };
}

/**
 * Parses cell coordinates from a cell ID (e.g., 'A1' -> {col: 0, row: 1})
 * 
 * @param cellId - Cell ID (e.g., 'A1')
 * @returns Object with row and column indices (0-based)
 */
function parseCellCoordinates(cellId: string): { col: number; row: number } {
  // Extract column letters and row number
  const match = cellId.match(/([A-Z]+)(\d+)/);
  if (!match) throw new Error(`Invalid cell ID: ${cellId}`);
  
  const colLetters = match[1];
  const rowNumber = parseInt(match[2], 10);
  
  // Convert column letters to 0-based index (A=0, B=1, ..., Z=25, AA=26, ...)
  let colIndex = 0;
  for (let i = 0; i < colLetters.length; i++) {
    colIndex = colIndex * 26 + (colLetters.charCodeAt(i) - 'A'.charCodeAt(0) + 1);
  }
  colIndex--; // Adjust to 0-based index
  
  // Return coordinates (0-based)
  return {
    col: colIndex,
    row: rowNumber - 1 // Convert to 0-based index
  };
}

/**
 * Converts column index and row index to cell ID (e.g., 0,0 -> 'A1')
 * 
 * @param colIndex - Column index (0-based)
 * @param rowIndex - Row index (0-based)
 * @returns Cell ID (e.g., 'A1')
 */
function getCellId(colIndex: number, rowIndex: number): string {
  let colId = '';
  let col = colIndex + 1; // Convert to 1-based for the calculation
  
  while (col > 0) {
    const remainder = (col - 1) % 26;
    colId = String.fromCharCode('A'.charCodeAt(0) + remainder) + colId;
    col = Math.floor((col - 1) / 26);
  }
  
  return `${colId}${rowIndex + 1}`; // Convert row back to 1-based
}

/**
 * Finds the last row with data in a specific column
 * 
 * @param sheet - Excel worksheet
 * @param colIndex - Column index (0-based)
 * @returns Last row index with data (0-based)
 */
function findLastRowInColumn(sheet: Worksheet, colIndex: number): number {
  let lastRow = 0;
  
  // Iterate through all rows in the sheet
  sheet.eachRow((row, rowNumber) => {
    const cell = row.getCell(colIndex + 1); // ExcelJS uses 1-based column indices
    if (cell.value !== null && cell.value !== undefined) {
      lastRow = Math.max(lastRow, rowNumber - 1); // Convert to 0-based index
    }
  });
  
  return lastRow;
}

/**
 * Gets the value of a cell from the workbook
 * 
 * @param workbook - Excel workbook
 * @param sheetName - Name of the sheet
 * @param cellId - Cell ID (e.g., 'A1')
 * @returns Cell value as string
 */
function getCellValue(workbook: Workbook, sheetName: string, cellId: string): any {
  const sheet = workbook.getWorksheet(sheetName);
  if (!sheet) return '';
  
  const coords = parseCellCoordinates(cellId);
  const cell = sheet.getRow(coords.row + 1).getCell(coords.col + 1); // ExcelJS uses 1-based indices
  if (!cell) return '';
  
  return cell.value;
}
