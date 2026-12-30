/**
 * Splits a SQL template into plain SQL and the places where cell values go.
 *
 * Where a reference sits decides how its value can be written safely, so the
 * template is scanned once, before any value is read. Values are never scanned.
 */

/**
 * Matches a cell reference at the current position:
 * - <SheetName>!A1
 * - <SheetName>!A1:A10
 * - <SheetName>!A1:
 */
const CELL_REFERENCE_REGEX = /<([^>]+)>!([A-Z]+\d+)(?::([A-Z]+\d+)?)?/y;

/** SQL that is copied through untouched: comments */
const COMMENT_REGEX = /--[^\n]*|\/\*[\s\S]*?(?:\*\/|$)/y;

/** PostgreSQL dollar-quoted string, e.g. $$text$$ or $tag$text$tag$ */
const DOLLAR_QUOTED_REGEX = /\$((?:[A-Za-z_]\w*)?)\$[\s\S]*?(?:\$\1\$|$)/y;

/** String literal prefix directly before the opening quote, e.g. E'...' or N'...' */
const STRING_PREFIX_REGEX = /(?:^|[^\w$])(E|N|B|X|U&)$/i;

export interface CellReference {
  source: string;
  sheetName: string;
  startCell: string;
  endCell?: string;
  isOpenRange: boolean;
}

/** SQL source text, or a reference to be filled in */
export type Part = string | CellReference;

export type Token =
  /** SQL copied through as it is */
  | { kind: 'sql'; text: string }
  /** A reference outside any quotes */
  | { kind: 'bare'; ref: CellReference }
  /** A quoted string or identifier that contains at least one reference */
  | { kind: 'quoted'; quote: string; prefix: string; parts: Part[] };

/** Runs a sticky regex at one position */
function matchAt(regex: RegExp, text: string, position: number): RegExpExecArray | null {
  regex.lastIndex = position;
  return regex.exec(text);
}

function readReference(template: string, position: number): CellReference | null {
  const match = matchAt(CELL_REFERENCE_REGEX, template, position);
  if (!match) return null;
  const [source, sheetName, startCell, endCell] = match;
  return { source, sheetName, startCell, endCell, isOpenRange: source.endsWith(':') };
}

/**
 * Reads a quoted string or identifier, starting at its opening quote
 */
function readQuoted(template: string, start: number, backslashEscapes: boolean): { parts: Part[]; end: number } {
  const quote = template[start];
  const parts: Part[] = [];
  let text = '';
  let position = start + 1;

  while (position < template.length) {
    const ref = readReference(template, position);
    if (ref) {
      if (text) parts.push(text);
      text = '';
      parts.push(ref);
      position += ref.source.length;
      continue;
    }

    const char = template[position];
    if (char === quote && template[position + 1] !== quote) {
      if (text) parts.push(text);
      return { parts, end: position + 1 };
    }

    // A doubled quote or a backslash escape is two characters of content
    const length = char === quote || (backslashEscapes && char === '\\') ? 2 : 1;
    text += template.slice(position, position + length);
    position += length;
  }

  throw new Error(`Unterminated ${quote} in SQL template: ${template}`);
}

/**
 * Parses a SQL template
 *
 * @param template - SQL template string
 * @returns The template's tokens, in order
 */
export function parseTemplate(template: string): Token[] {
  const tokens: Token[] = [];
  let sql = '';
  let position = 0;

  const flush = () => {
    if (sql) tokens.push({ kind: 'sql', text: sql });
    sql = '';
  };

  while (position < template.length) {
    const ref = readReference(template, position);
    if (ref) {
      flush();
      tokens.push({ kind: 'bare', ref });
      position += ref.source.length;
      continue;
    }

    const char = template[position];

    if (char === "'" || char === '"' || char === '`') {
      const prefix = char === "'" ? sql.match(STRING_PREFIX_REGEX)?.[1].toUpperCase() ?? '' : '';
      const { parts, end } = readQuoted(template, position, prefix === 'E');
      if (parts.some(part => typeof part !== 'string')) {
        sql = sql.slice(0, sql.length - prefix.length);
        flush();
        tokens.push({ kind: 'quoted', quote: char, prefix, parts });
      } else {
        sql += template.slice(position, end);
      }
      position = end;
      continue;
    }

    const comment = matchAt(COMMENT_REGEX, template, position);
    if (comment) {
      sql += comment[0];
      position += comment[0].length;
      continue;
    }

    const dollarQuoted = /[\w$]$/.test(sql) ? null : matchAt(DOLLAR_QUOTED_REGEX, template, position);
    if (dollarQuoted) {
      // There is no way to escape a value inside a dollar-quoted string
      if (new RegExp(CELL_REFERENCE_REGEX.source).test(dollarQuoted[0])) {
        throw new Error(`Cell references are not supported inside dollar-quoted strings: ${dollarQuoted[0]}`);
      }
      sql += dollarQuoted[0];
      position += dollarQuoted[0].length;
      continue;
    }

    sql += char;
    position++;
  }

  flush();
  return tokens;
}

/** The references in a parsed template, in order */
export function referencesIn(tokens: Token[]): CellReference[] {
  return tokens.flatMap(token => {
    if (token.kind === 'bare') return [token.ref];
    if (token.kind === 'quoted') return token.parts.filter((part): part is CellReference => typeof part !== 'string');
    return [];
  });
}
