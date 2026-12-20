/**
 * Analysis Tool Definitions
 * Single Responsibility: Data analysis, statistics, filtering, and profiling operations
 */

import { ToolDefinition } from '../../types/index.js';

export const ANALYSIS_TOOLS: ToolDefinition[] = [
  {
    name: 'excel_get_column_stats',
    description: 'Compute statistics for one column: count, sum, min/max, mean, median, standard deviation (read-only). For a plain sum or average use excel_financial_sum / excel_financial_average.',
    parameters: [
      {
        name: 'filename',
        type: 'string',
        description: 'Workbook name',
        required: true,
      },
      {
        name: 'worksheet',
        type: 'string',
        description: 'Worksheet name',
        required: true,
      },
      {
        name: 'column',
        type: 'string',
        description: 'Column letter',
        required: true,
      },
      {
        name: 'hasHeader',
        type: 'boolean',
        description: 'Has header',
        required: false,
      },
    ],
    requiredPermissions: ['read'],
  },
  {
    name: 'excel_filter_data',
    description: 'Query rows matching conditions (column/operator/value) and return them read-only. To add filter dropdown buttons use excel_add_filter; to extract rows into new sheets use excel_split_data_to_worksheets.',
    parameters: [
      {
        name: 'filename',
        type: 'string',
        description: 'Workbook name',
        required: true,
      },
      {
        name: 'worksheet',
        type: 'string',
        description: 'Worksheet name',
        required: true,
      },
      {
        name: 'startCell',
        type: 'string',
        description: 'Range start',
        required: true,
      },
      {
        name: 'endCell',
        type: 'string',
        description: 'Range end',
        required: true,
      },
      {
        name: 'filters',
        type: 'array',
        description: 'Filter conditions',
        required: true,
        items: {
          name: 'filter',
          type: 'object',
          description: 'Filter',
          required: true,
          properties: {
            column: {
              type: 'string',
              description: 'Column',
            },
            operator: {
              type: 'string',
              description: 'Operator',
            },
            value: {
              type: 'string',
              description: 'Value',
            },
            matchCase: {
              type: 'boolean',
              description: 'Match case',
            },
          },
        },
      },
      {
        name: 'hasHeader',
        type: 'boolean',
        description: 'Has header',
        required: false,
      },
    ],
    requiredPermissions: ['read'],
  },
  {
    name: 'excel_group_aggregate',
    description: 'Group rows by a column and aggregate (count/sum/avg/max/min) — a read-only summary. For a full pivot table written to a sheet use excel_create_pivot_table.',
    parameters: [
      {
        name: 'filename',
        type: 'string',
        description: 'Workbook name',
        required: true,
      },
      {
        name: 'worksheet',
        type: 'string',
        description: 'Worksheet name',
        required: true,
      },
      {
        name: 'startCell',
        type: 'string',
        description: 'Range start',
        required: true,
      },
      {
        name: 'endCell',
        type: 'string',
        description: 'Range end',
        required: true,
      },
      {
        name: 'groupByColumn',
        type: 'string',
        description: 'Group column',
        required: true,
      },
      {
        name: 'aggregateColumn',
        type: 'string',
        description: 'Aggregate column',
        required: false,
      },
      {
        name: 'operation',
        type: 'string',
        description: 'Aggregation operation',
        required: true,
        enum: ['count', 'sum', 'avg', 'max', 'min'],
      },
      {
        name: 'hasHeader',
        type: 'boolean',
        description: 'Has header',
        required: false,
      },
    ],
    requiredPermissions: ['read'],
  },
  {
    name: 'excel_profile_data',
    description: 'Profile a data range: per-column types, fill rates, distinct counts, and quality metrics (read-only). For single-column statistics use excel_get_column_stats.',
    parameters: [
      {
        name: 'filename',
        type: 'string',
        description: 'Workbook name',
        required: true,
      },
      {
        name: 'worksheet',
        type: 'string',
        description: 'Worksheet name',
        required: true,
      },
      {
        name: 'startCell',
        type: 'string',
        description: 'Range start',
        required: true,
      },
      {
        name: 'endCell',
        type: 'string',
        description: 'Range end',
        required: true,
      },
      {
        name: 'hasHeader',
        type: 'boolean',
        description: 'Has header',
        required: false,
      },
    ],
    requiredPermissions: ['read'],
  },
  {
    name: 'excel_search',
    description: 'Find cells by text across a worksheet (exact/contains/prefix/suffix/regex) and return their addresses — read-only. To modify the matches use excel_find_replace.',
    parameters: [
      {
        name: 'filename',
        type: 'string',
        description: 'Workbook name',
        required: true,
      },
      {
        name: 'worksheet',
        type: 'string',
        description: 'Worksheet name',
        required: true,
      },
      {
        name: 'searchQuery',
        type: 'string',
        description: 'Search query',
        required: true,
      },
      {
        name: 'searchType',
        type: 'string',
        description: 'Type (exact/contains/startsWith/endsWith/regex)',
        required: false,
      },
      {
        name: 'columnRange',
        type: 'string',
        description: 'Column range',
        required: false,
      },
      {
        name: 'matchCase',
        type: 'boolean',
        description: 'Match case',
        required: false,
      },
      {
        name: 'maxResults',
        type: 'number',
        description: 'Max results',
        required: false,
      },
    ],
    requiredPermissions: ['read'],
  },
  {
    name: 'excel_compare_ranges',
    description: 'Compare two ranges cell-by-cell (values, formulas, or formats) and report the differences (read-only).',
    parameters: [
      {
        name: 'filename',
        type: 'string',
        description: 'Workbook name',
        required: true,
      },
      {
        name: 'worksheet1',
        type: 'string',
        description: 'First worksheet',
        required: true,
      },
      {
        name: 'range1Start',
        type: 'string',
        description: 'Range 1 start',
        required: true,
      },
      {
        name: 'range1End',
        type: 'string',
        description: 'Range 1 end',
        required: true,
      },
      {
        name: 'worksheet2',
        type: 'string',
        description: 'Second worksheet',
        required: false,
      },
      {
        name: 'range2Start',
        type: 'string',
        description: 'Range 2 start',
        required: true,
      },
      {
        name: 'range2End',
        type: 'string',
        description: 'Range 2 end',
        required: true,
      },
      {
        name: 'compareType',
        type: 'string',
        description: 'Type (values/formulas/formats)',
        required: false,
      },
    ],
    requiredPermissions: ['read'],
  },
];