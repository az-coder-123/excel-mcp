/**
 * Accounting Tool Definitions
 * Single Responsibility: Everyday accounting operations — sums, totals, comparisons, checks
 *
 * TDQS consolidation note: vnd_currency_format, negative_red_format, and
 * show_zeros_instead_of_empty were folded into excel_accounting_format
 * (currencySymbol / showNegativeInRed) and excel_set_number_format (custom codes).
 */

import { ToolDefinition } from '../../types/index.js';

export const ACCOUNTING_TOOLS: ToolDefinition[] = [
  // Financial Calculations
  {
    name: 'excel_financial_sum',
    description:
      'Sum numeric cells in a range (ignoring empty and non-numeric cells), optionally filtered by a criteria column/value (like SUMIF). Read-only: returns the computed total without modifying the sheet. For a statistical breakdown (min/max/avg) use excel_get_column_stats; to place totals in cells use excel_write_cell with a SUM formula.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
      { name: 'rangeStart', type: 'string', description: 'Values range start', required: true },
      { name: 'rangeEnd', type: 'string', description: 'Values range end', required: true },
      { name: 'criteriaColumn', type: 'string', description: 'Filter column letter (optional)', required: false },
      { name: 'criteriaValue', type: 'string', description: 'Filter value (optional)', required: false },
    ],
    requiredPermissions: ['read'],
  },
  {
    name: 'excel_financial_average',
    description:
      'Average numeric values in a range (ignoring empty and non-numeric cells) and return the result without modifying the sheet. For full column statistics (count/min/max/avg/stddev) use excel_get_column_stats.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
      { name: 'rangeStart', type: 'string', description: 'Values range start', required: true },
      { name: 'rangeEnd', type: 'string', description: 'Values range end', required: true },
    ],
    requiredPermissions: ['read'],
  },
  {
    name: 'excel_running_total',
    description:
      'Write a running (cumulative) total next to a value column — each output cell sums everything above it. Writes formulas into the sheet. For a single grand total use excel_financial_sum.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
      { name: 'valueStartCell', type: 'string', description: 'Values start', required: true },
      { name: 'valueEndCell', type: 'string', description: 'Values end', required: true },
      { name: 'outputStartCell', type: 'string', description: 'First cell of the running-total column', required: true },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_percentage_of_total',
    description:
      'Write each value\'s share of the range total as a percentage into an output column. Related: excel_period_comparison for change percentages between two periods.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
      { name: 'valueStartCell', type: 'string', description: 'Values start', required: true },
      { name: 'valueEndCell', type: 'string', description: 'Values end', required: true },
      { name: 'outputStartCell', type: 'string', description: 'First cell of the percentage column', required: true },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_year_to_date',
    description:
      'Write year-to-date cumulative totals per year into an output column, based on a date column and a value column. For a simple running total regardless of year use excel_running_total.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
      { name: 'dateColumn', type: 'string', description: 'Date column letter', required: true },
      { name: 'valueColumn', type: 'string', description: 'Value column letter', required: true },
      { name: 'rangeStart', type: 'string', description: 'Data start row cell', required: true },
      { name: 'rangeEnd', type: 'string', description: 'Data end row cell', required: true },
      { name: 'outputColumn', type: 'string', description: 'YTD output column letter', required: true },
    ],
    requiredPermissions: ['write'],
  },
  // Accounting Formats
  {
    name: 'excel_accounting_format',
    description:
      'Apply accounting-style number formatting to a range: thousands separators, decimal places, a currency symbol (any currency — e.g. "$", "€", "₫" for VND), and negative-number display in red and/or parentheses. For quick presets or custom format codes use excel_set_number_format.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
      { name: 'startCell', type: 'string', description: 'Range start', required: true },
      { name: 'endCell', type: 'string', description: 'Range end', required: true },
      { name: 'decimalPlaces', type: 'number', description: 'Decimal places (default: 2)', required: false },
      { name: 'useSeparator', type: 'boolean', description: 'Thousands separator (default: true)', required: false },
      { name: 'showNegativeInRed', type: 'boolean', description: 'Negative numbers in red', required: false },
      { name: 'showNegativeInParentheses', type: 'boolean', description: 'Negative numbers in parentheses', required: false },
      { name: 'currencySymbol', type: 'string', description: 'Currency symbol (e.g. $, €, ₫)', required: false },
    ],
    requiredPermissions: ['write'],
  },
  // Financial Analysis
  {
    name: 'excel_period_comparison',
    description:
      'Compare current vs previous period values range-by-range and write the absolute/percentage change into an output range. For budget-vs-actual specifically use excel_variance_analysis; for share-of-total use excel_percentage_of_total.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
      { name: 'currentValueRange', type: 'string', description: 'Current period range', required: true },
      { name: 'previousValueRange', type: 'string', description: 'Previous period range', required: true },
      { name: 'outputRange', type: 'string', description: 'Output range for the comparison', required: true },
      { name: 'showPercentage', type: 'boolean', description: 'Also write percentage change', required: false },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_variance_analysis',
    description:
      'Compute budget-vs-actual variance (difference and optional percentage) and write it into an output range. For generic period-over-period change use excel_period_comparison.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
      { name: 'budgetRange', type: 'string', description: 'Budget range', required: true },
      { name: 'actualRange', type: 'string', description: 'Actual range', required: true },
      { name: 'outputRange', type: 'string', description: 'Output range for the variance', required: true },
      { name: 'showPercentage', type: 'boolean', description: 'Also write percentage variance', required: false },
    ],
    requiredPermissions: ['write'],
  },
  // Validation & Checks
  {
    name: 'excel_check_balance',
    description:
      'Verify that debits and credits balance: sums both ranges and reports the difference (read-only). To scan for statistical outliers instead use excel_find_anomalies.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
      { name: 'debitRange', type: 'string', description: 'Debit range', required: true },
      { name: 'creditRange', type: 'string', description: 'Credit range', required: true },
    ],
    requiredPermissions: ['read'],
  },
  {
    name: 'excel_find_anomalies',
    description:
      'Detect statistical outliers (values beyond N standard deviations, default 2) in a numeric range (read-only). For debit/credit equality checks use excel_check_balance.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
      { name: 'rangeStart', type: 'string', description: 'Values range start', required: true },
      { name: 'rangeEnd', type: 'string', description: 'Values range end', required: true },
      { name: 'stdDevThreshold', type: 'number', description: 'Outlier threshold in standard deviations (default: 2)', required: false },
    ],
    requiredPermissions: ['read'],
  },
];
