/**
 * Advanced Accounting Tool Definitions
 * Financial calculations and analysis tools
 */

import { ToolDefinition } from '../../types/index.js';

export const ADVANCED_ACCOUNTING_TOOLS: ToolDefinition[] = [
  {
    name: 'excel_calculate_npv',
    description: 'Calculate the Net Present Value of a cash-flow range at a discount rate (decimal) and write the result into the sheet. For irregular-date cash flows use excel_calculate_xirr.',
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
        name: 'rate',
        type: 'number',
        description: 'Discount rate (decimal)',
        required: true,
      },
      {
        name: 'valuesRange',
        type: 'string',
        description: 'Cash flow range',
        required: true,
      },
    ],
    requiredPermissions: ['read', 'write'],
  },
  {
    name: 'excel_calculate_irr',
    description: 'Calculate the Internal Rate of Return for a regular cash-flow range (optional guess) and write the result into the sheet. For irregular-date cash flows use excel_calculate_xirr.',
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
        name: 'valuesRange',
        type: 'string',
        description: 'Cash flow range',
        required: true,
      },
      {
        name: 'guess',
        type: 'number',
        description: 'Initial guess',
        required: false,
      },
    ],
    requiredPermissions: ['read', 'write'],
  },
  {
    name: 'excel_calculate_financial_ratio',
    description: 'Compute one financial ratio (current, quick, debt-to-equity, return-on-equity, profit-margin) from numerator and denominator ranges and write it into the sheet.',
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
        name: 'ratioType',
        type: 'string',
        description: 'Ratio type',
        required: true,
        enum: ['current', 'quick', 'debt-to-equity', 'return-on-equity', 'profit-margin'],
      },
      {
        name: 'numeratorRange',
        type: 'string',
        description: 'Numerator range',
        required: true,
      },
      {
        name: 'denominatorRange',
        type: 'string',
        description: 'Denominator range',
        required: true,
      },
    ],
    requiredPermissions: ['read', 'write'],
  },
  {
    name: 'excel_create_amortization_schedule',
    description: 'Write a full loan amortization schedule (period, payment, interest, principal, remaining balance) starting at a cell, from principal, annual rate, and number of months.',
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
        description: 'Start cell',
        required: true,
      },
      {
        name: 'principal',
        type: 'number',
        description: 'Principal amount',
        required: true,
      },
      {
        name: 'annualRate',
        type: 'number',
        description: 'Annual rate (decimal)',
        required: true,
      },
      {
        name: 'numberOfPeriods',
        type: 'number',
        description: 'Periods (months)',
        required: true,
      },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_create_aging_report',
    description: 'Write an accounts-receivable aging report (0-30/31-60/61-90/90+ day buckets) from invoice date and amount columns, as of a given date.',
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
        name: 'invoiceDateColumn',
        type: 'string',
        description: 'Date column',
        required: true,
      },
      {
        name: 'amountColumn',
        type: 'string',
        description: 'Amount column',
        required: true,
      },
      {
        name: 'asOfDate',
        type: 'string',
        description: 'As-of date (ISO)',
        required: true,
      },
      {
        name: 'outputStartCell',
        type: 'string',
        description: 'Output start',
        required: true,
      },
    ],
    requiredPermissions: ['read', 'write'],
  },
  {
    name: 'excel_calculate_tax',
    description: 'Write tax amounts for an amount range at a flat rate — e.g. VAT 10% (taxRate: 10) — into an output range. For bracketed income tax use excel_calculate_progressive_tax.',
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
        name: 'amountRange',
        type: 'string',
        description: 'Amount range',
        required: true,
      },
      {
        name: 'taxRate',
        type: 'number',
        description: 'Tax rate (%)',
        required: true,
      },
      {
        name: 'outputRange',
        type: 'string',
        description: 'Output range',
        required: true,
      },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_convert_currency',
    description: 'Convert an amount range at a given exchange rate and write the converted values into an output range. For currency display formatting (symbols, separators) use excel_accounting_format.',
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
        name: 'amountRange',
        type: 'string',
        description: 'Amount range',
        required: true,
      },
      {
        name: 'exchangeRate',
        type: 'number',
        description: 'Exchange rate',
        required: true,
      },
      {
        name: 'outputRange',
        type: 'string',
        description: 'Output range',
        required: true,
      },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_calculate_depreciation',
    description: 'Write an asset depreciation schedule — straight-line, double-declining, or sum-of-years-digits — from cost, salvage value, and useful life in years.',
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
        description: 'Output start cell',
        required: true,
      },
      {
        name: 'cost',
        type: 'number',
        description: 'Asset cost',
        required: true,
      },
      {
        name: 'salvageValue',
        type: 'number',
        description: 'Salvage/residual value',
        required: true,
      },
      {
        name: 'usefulLife',
        type: 'number',
        description: 'Useful life in years',
        required: true,
      },
      {
        name: 'method',
        type: 'string',
        description: 'Depreciation method',
        required: true,
        enum: ['straight-line', 'double-declining', 'sum-of-years-digits'],
      },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_calculate_progressive_tax',
    description: 'Write graduated (bracketed) tax amounts for an income range using [{threshold, rate}] brackets. For a flat rate (e.g. VAT) use excel_calculate_tax.',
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
        name: 'amountRange',
        type: 'string',
        description: 'Taxable income range',
        required: true,
      },
      {
        name: 'brackets',
        type: 'array',
        description: 'Tax brackets [{threshold, rate}]',
        required: true,
        items: {
          name: 'bracket',
          type: 'object',
          description: 'Tax bracket',
          required: true,
          properties: {
            threshold: {
              type: 'number',
              description: 'Income threshold',
            },
            rate: {
              type: 'number',
              description: 'Tax rate (%)',
            },
          },
        },
      },
      {
        name: 'outputRange',
        type: 'string',
        description: 'Output range',
        required: true,
      },
    ],
    requiredPermissions: ['write'],
  },
  {
    name: 'excel_calculate_xirr',
    description: 'Calculate the XIRR for cash flows with irregular dates (date range + values range) and write the result into the sheet. For regular-period cash flows use excel_calculate_irr.',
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
        name: 'dateRange',
        type: 'string',
        description: 'Date range',
        required: true,
      },
      {
        name: 'valuesRange',
        type: 'string',
        description: 'Cash flow values range',
        required: true,
      },
      {
        name: 'guess',
        type: 'number',
        description: 'Initial guess (decimal)',
        required: false,
      },
    ],
    requiredPermissions: ['read', 'write'],
  },
];