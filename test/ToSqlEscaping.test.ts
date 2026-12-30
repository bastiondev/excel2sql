/**
 * Tests that cell values can't change the SQL they are placed in
 */

import { Workbook } from 'exceljs';
// sql.js ships no type declarations
const initSqlJs = require('sql.js');
import { workbookToSql, workbookToParameterizedSql } from '../src/index';

const INJECTION = "x'; DELETE FROM reports; --";

/** Builds a one-sheet workbook from rows of values */
function sheet(...rows: any[][]): Workbook {
  const workbook = new Workbook();
  workbook.addWorksheet('S').addRows(rows);
  return workbook;
}

/** Renders one template against one row of values */
const inline = (template: string, ...row: any[]) => workbookToSql(sheet(row), [template])[0];
const parameterized = (template: string, ...row: any[]) => workbookToParameterizedSql(sheet(row), [template])[0];

describe('workbookToSql escaping', () => {
  test.each([
    ['apostrophe', "SELECT '<S>!A1'", "O'Brien", "SELECT 'O''Brien'"],
    ['injection', "SELECT '<S>!A1'", INJECTION, "SELECT 'x''; DELETE FROM reports; --'"],
    ['replacement pattern', "SELECT '<S>!A1'", "$& $' $$", "SELECT '$& $'' $$'"],
    ['text around the reference', "SELECT 'it''s <S>!A1!'", "O'Brien", "SELECT 'it''s O''Brien!'"],
    ['quoted identifier', 'SELECT "<S>!A1"', 'a"b', 'SELECT "a""b"'],
    ['backslash in an E string', "SELECT E'\\'<S>!A1'", "\\'", "SELECT E'\\'\\\\'''"],
    ['reference after a comment with an apostrophe', "-- it's\nSELECT '<S>!A1'", "O'Brien", "-- it's\nSELECT 'O''Brien'"],
    ['empty cell in quotes', "SELECT '<S>!A1'", null, "SELECT ''"],
    ['empty cell outside quotes', 'SELECT <S>!A1', null, 'SELECT NULL'],
    ['number', 'SELECT <S>!A1', -1.5, 'SELECT -1.5'],
    ['negative number after a minus', 'SELECT 5-<S>!A1', -1, 'SELECT 5- -1'],
    ['boolean', 'SELECT <S>!A1', true, 'SELECT true'],
  ])('%s', (_name, template, value, expected) => {
    expect(inline(template, value)).toBe(expected);
  });

  test('a value that looks like a reference is left alone', () => {
    expect(inline("SELECT '<S>!A1', '<S>!B1'", '<S>!B1', 'secret')).toBe("SELECT '<S>!B1', 'secret'");
  });

  test.each(['1; DELETE FROM reports', 'name', '1 OR 1=1', '1\n'])('text outside quotes is refused: %j', value => {
    expect(() => inline('SELECT <S>!A1', value)).toThrow('<S>!A1 is not quoted');
  });

  test('a reference inside a dollar-quoted string is refused', () => {
    expect(() => inline('SELECT $$<S>!A1$$', 'x')).toThrow('dollar-quoted');
  });

  test('a range shorter than the others is refused', () => {
    expect(() => workbookToSql(sheet([1, 1], [2, 2]), ['SELECT <S>!A1:, <S>!B1:B1'])).toThrow('shorter');
  });
});

describe('workbookToParameterizedSql', () => {
  test('returns one statement per row, with values separate', () => {
    const queries = workbookToParameterizedSql(sheet([INJECTION, 1], ["O'Brien", null]), [
      "INSERT INTO t (a, b) VALUES ('<S>!A1:', <S>!B1:)"
    ]);
    const sql = 'INSERT INTO t (a, b) VALUES ($1, $2)';
    expect(queries).toEqual([{ sql, values: [INJECTION, 1] }, { sql, values: ["O'Brien", null] }]);
  });

  test('a string with text around the reference becomes one value', () => {
    expect(parameterized("SELECT 'it''s <S>!A1'", "O'Brien")).toEqual({ sql: 'SELECT $1', values: ["it's O'Brien"] });
  });

  test('text outside quotes is a value like any other', () => {
    expect(parameterized('SELECT <S>!A1', '1 OR 1=1')).toEqual({ sql: 'SELECT $1', values: ['1 OR 1=1'] });
  });

  test('placeholders can be changed', () => {
    const options = { placeholder: () => '?' };
    expect(workbookToParameterizedSql(sheet([1, 2]), ['SELECT <S>!A1, <S>!B1'], options))
      .toEqual([{ sql: 'SELECT ?, ?', values: [1, 2] }]);
  });
});

test('values reach a real database unchanged, and run nothing', async () => {
  const names = [INJECTION, "O'Brien", '$& <S>!B1 \\', '-- "`'];
  const workbook = sheet(...names.map((name, i) => [name, i]));
  const template = "INSERT INTO reports VALUES ('<S>!A1:', <S>!B1:)";
  const SQL = await initSqlJs();

  for (const insert of [
    (db: any) => workbookToSql(workbook, [template]).forEach(sql => db.exec(sql)),
    (db: any) => workbookToParameterizedSql(workbook, [template], { placeholder: () => '?' })
      .forEach(({ sql, values }) => db.run(sql, values)),
  ]) {
    const db = new SQL.Database();
    db.run('CREATE TABLE reports (name TEXT, id INTEGER)');
    insert(db);
    expect(db.exec('SELECT name FROM reports ORDER BY id')[0].values.flat()).toEqual(names);
    db.close();
  }
});
