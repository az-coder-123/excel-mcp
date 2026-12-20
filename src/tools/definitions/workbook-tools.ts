/**
 * Workbook Tool Definitions
 * Single Responsibility: Workbook lifecycle operations
 */

import { ToolDefinition } from '../../types/index.js';

export const WORKBOOK_TOOLS: ToolDefinition[] = [
  {
    name: 'excel_open_workbook',
    description: 'Open an existing Excel file (.xlsx/.xls) for editing. Required first step before any cell/worksheet operation on that file — other tools reference it by the returned workbook name. To start a new spreadsheet use excel_create_workbook.',
    parameters: [
      {
        name: 'filePath',
        type: 'string',
        description: 'Absolute path to Excel file (.xlsx, .xls)',
        required: true,
      },
    ],
    requiredPermissions: ['read'],
  },
  {
    name: 'excel_create_workbook',
    description: 'Create a brand-new empty workbook (with one worksheet) at the given path and open it for editing. To open an existing file use excel_open_workbook.',
    parameters: [
      {
        name: 'filename',
        type: 'string',
        description: 'Workbook name (without extension)',
        required: true,
      },
      {
        name: 'outputPath',
        type: 'string',
        description: 'Directory path for saving',
        required: true,
      },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_save_workbook',
    description: 'Persist all in-memory changes of an opened workbook to disk. Overwrites the original file unless outputPath is provided (which saves a copy at the new path). Changes stay in memory until this is called.',
    parameters: [
      {
        name: 'filename',
        type: 'string',
        description: 'Opened workbook name',
        required: true,
      },
      {
        name: 'outputPath',
        type: 'string',
        description: 'Optional: Different save path',
        required: false,
      },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_close_workbook',
    description: 'Close an opened workbook and free its resources. Unsaved in-memory changes are discarded — save first with excel_save_workbook.',
    parameters: [
      {
        name: 'filename',
        type: 'string',
        description: 'Opened workbook name',
        required: true,
      },
    ],
    requiredPermissions: ['read'],
  },
  {
    name: 'excel_export_worksheet_to_new_file',
    description: 'Copy one worksheet of the opened workbook into a new standalone .xlsx file. To save the whole workbook use excel_save_workbook.',
    parameters: [
      {
        name: 'filename',
        type: 'string',
        description: 'Opened workbook name',
        required: true,
      },
      {
        name: 'worksheet',
        type: 'string',
        description: 'Worksheet name to export',
        required: true,
      },
      {
        name: 'newFilePath',
        type: 'string',
        description: 'Full path for new file (e.g., /path/to/newfile.xlsx)',
        required: true,
      },
    ],
    requiredPermissions: ['read', 'write'],
  },
  {
    name: 'excel_get_workbook_context',
    description: 'Get an opened workbook\'s state: worksheet list with dimensions and visibility, and open status. Use it to discover sheet names before reading or writing.',
    parameters: [
      {
        name: 'filename',
        type: 'string',
        description: 'Workbook name to check',
        required: true,
      },
    ],
    requiredPermissions: ['read'],
  },
];
