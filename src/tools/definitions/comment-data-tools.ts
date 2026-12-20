/**
 * Comment and Data Tool Definitions
 * Single Responsibility: Comments, hyperlinks, and data validation operations
 */

import { ToolDefinition } from '../../types/index.js';

export const COMMENT_DATA_TOOLS: ToolDefinition[] = [
  {
    name: 'excel_add_comment',
    description:
      'Attach a note (comment) to a cell, visible on hover in Excel. For input restrictions use excel_add_data_validation; for clickable links use excel_add_hyperlink.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
      { name: 'cellAddress', type: 'string', description: 'Cell address (e.g. A1)', required: true },
      { name: 'comment', type: 'string', description: 'Comment text', required: true },
      { name: 'author', type: 'string', description: 'Author name shown in the note', required: false },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_remove_comment',
    description:
      'Remove the hover note (comment) from a cell without altering the cell value (destructive to the note text). Counterpart: excel_add_comment.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
      { name: 'cellAddress', type: 'string', description: 'Cell address (e.g. A1)', required: true },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_add_hyperlink',
    description:
      'Make a cell a clickable hyperlink to a URL or an internal reference, optionally with display text. For explanatory notes use excel_add_comment.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
      { name: 'cellAddress', type: 'string', description: 'Cell address (e.g. A1)', required: true },
      { name: 'url', type: 'string', description: 'Target URL or reference', required: true },
      { name: 'display', type: 'string', description: 'Display text (optional)', required: false },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_add_data_validation',
    description:
      'Restrict what can be entered in a cell: a dropdown list, whole/decimal number bounds, a date, or a text length, with an optional error message. To remove an existing rule use excel_remove_data_validation.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
      { name: 'cellAddress', type: 'string', description: 'Cell address (e.g. A1)', required: true },
      {
        name: 'type',
        type: 'string',
        description: 'Validation type',
        required: true,
        enum: ['list', 'whole', 'decimal', 'date', 'textLength'],
      },
      {
        name: 'formula1',
        type: 'string',
        description: 'Rule value: for list, the comma-separated choices (e.g. "Active,Inactive"); otherwise the lower bound',
        required: true,
      },
      { name: 'formula2', type: 'string', description: 'Upper bound (for between operators)', required: false },
      {
        name: 'operator',
        type: 'string',
        description: 'Comparison operator (not used for list)',
        required: false,
        enum: ['between', 'notBetween', 'equal', 'notEqual', 'greaterThan', 'lessThan', 'greaterThanOrEqual', 'lessThanOrEqual'],
      },
      { name: 'errorMessage', type: 'string', description: 'Error shown when input is invalid', required: false },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_remove_data_validation',
    description:
      'Remove the data-validation rule from a cell so any value can be entered again. Counterpart of excel_add_data_validation.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
      { name: 'cellAddress', type: 'string', description: 'Cell address (e.g. A1)', required: true },
    ],
    requiredPermissions: ['write'],
  },
];
