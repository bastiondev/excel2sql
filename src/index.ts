/**
 * excel2sql - A TypeScript library for translating Excel workbooks to SQL queries
 */

export { workbookToSql, workbookToParameterizedSql } from './WorkbookToSql';
export type { ParameterizedQuery, ParameterizedSqlOptions } from './WorkbookToSql';
export { sqlToWorkbook } from './SqlToWorkbook';
