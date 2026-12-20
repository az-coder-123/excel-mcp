/**
 * Formula Analysis Tool Definitions
 * Single Responsibility: Formula inspection, explanation, and auditing
 *
 * TDQS consolidation note: explain/get_dependencies/trace_precedents/
 * trace_dependents were merged into excel_analyze_formula (with explanation)
 * and excel_trace_references (direction param); check_circular was folded
 * into excel_audit_formulas.
 */

import { ToolDefinition } from '../../types/index.js';

export const FORMULA_ANALYSIS_TOOLS: ToolDefinition[] = [
  {
    name: 'excel_list_formulas',
    description:
      'List every formula cell on a worksheet with its address, formula text, cached value, and type. Use it for a quick inventory — to dissect one formula use excel_analyze_formula, and for worksheet-wide quality checks use excel_audit_formulas.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
    ],
    requiredPermissions: ['read'],
  },
  {
    name: 'excel_analyze_formula',
    description:
      'Dissect one formula cell: returns the formula text, the functions it uses, referenced cells, named ranges, complexity, and errors — plus a plain-language step-by-step explanation when includeExplanation is true (default). To audit every formula at once use excel_audit_formulas.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
      { name: 'cellAddress', type: 'string', description: 'Formula cell address (e.g. B5)', required: true },
      {
        name: 'includeExplanation',
        type: 'boolean',
        description: 'Include the plain-language explanation (default: true)',
        required: false,
      },
    ],
    requiredPermissions: ['read'],
  },
  {
    name: 'excel_trace_references',
    description:
      'Trace which cells a formula depends on and which cells depend on it. direction "precedents" lists the input cells feeding this formula, "dependents" lists the formulas consuming its value, "both" (default) returns the full picture including circular-chain detection. For a structural breakdown of the formula itself use excel_analyze_formula.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
      { name: 'cellAddress', type: 'string', description: 'Formula cell address (e.g. B5)', required: true },
      {
        name: 'direction',
        type: 'string',
        description: 'precedents (inputs), dependents (consumers), or both (default)',
        required: false,
        enum: ['precedents', 'dependents', 'both'],
      },
    ],
    requiredPermissions: ['read'],
  },
  {
    name: 'excel_audit_formulas',
    description:
      'Audit every formula on a worksheet at once: totals, complexity statistics, most-used functions, error cells, and a circular-reference scan (hasCircularReferences + circularCells). Use this for worksheet-wide quality checks — for a single formula use excel_analyze_formula or excel_trace_references.',
    parameters: [
      { name: 'filename', type: 'string', description: 'Opened workbook name', required: true },
      { name: 'worksheet', type: 'string', description: 'Worksheet name', required: true },
    ],
    requiredPermissions: ['read'],
  },
];
