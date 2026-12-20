/**
 * MCP Tool Annotations & Schema Builder
 * Single Responsibility: Derive accurate MCP ToolAnnotations and build complete
 * JSON Schema definitions (including nested array items and object properties)
 * for every tool in the registry.
 */

import { Tool } from '@modelcontextprotocol/sdk/types.js';
import { ToolAnnotations, ToolDefinition, ToolParameter } from '../types/index.js';

/**
 * Tools that only need `read` permission (no disk writes) but still mutate
 * in-memory workbook state, so `readOnlyHint` must be `false`.
 */
const IN_MEMORY_STATE_MUTATORS: ReadonlySet<string> = new Set([
  'excel_open_workbook',
  'excel_close_workbook',
  'excel_recalculate_formulas',
]);

/**
 * Tools that can delete, overwrite files on disk, discard unsaved state, or
 * destructively alter cell contents.
 */
const DESTRUCTIVE_TOOLS: ReadonlySet<string> = new Set([
  'excel_save_workbook',
  'excel_close_workbook',
  'excel_create_workbook',
  'excel_export_worksheet_to_new_file',
  'excel_delete_worksheet',
  'excel_delete_rows',
  'excel_delete_columns',
  'excel_delete_chart',
  'excel_merge_cells',
  'excel_find_replace',
  'excel_manage_duplicates',
  'excel_remove_comment',
  'excel_remove_filter',
  'excel_remove_conditional_format',
  'excel_remove_data_validation',
  'excel_unprotect_worksheet',
  'excel_unprotect_workbook',
]);

/**
 * Tools where repeated identical calls produce different outcomes (e.g., insert
 * more rows, delete additional rows, create duplicate charts/sheets).
 */
const NON_IDEMPOTENT_TOOLS: ReadonlySet<string> = new Set([
  'excel_add_worksheet',
  'excel_copy_worksheet',
  'excel_rename_worksheet',
  'excel_insert_rows',
  'excel_insert_columns',
  'excel_delete_rows',
  'excel_delete_columns',
  'excel_add_chart',
  'excel_delete_chart',
  'excel_add_table',
  'excel_add_conditional_format',
  'excel_split_data_to_worksheets',
  'excel_import_csv',
]);

/**
 * Convert a snake_case tool name like `excel_read_range` to a human-readable
 * title like `Excel: Read Range`.
 */
export function formatToolTitle(toolName: string): string {
  const withoutPrefix = toolName.replace(/^excel_/, '');
  const words = withoutPrefix
    .split('_')
    .map((w) => {
      const upper = w.toUpperCase();
      if (['CSV', 'NPV', 'IRR', 'XIRR', 'YTD', 'VND'].includes(upper)) {
        return upper;
      }
      return w.charAt(0).toUpperCase() + w.slice(1);
    });
  return `Excel: ${words.join(' ')}`;
}

/**
 * Derive accurate MCP ToolAnnotations for a ToolDefinition, honoring any
 * explicit overrides set directly on the tool definition.
 */
export function getToolAnnotations(def: ToolDefinition): ToolAnnotations {
  const isPureRead =
    def.requiredPermissions.length === 1 &&
    def.requiredPermissions[0] === 'read' &&
    !IN_MEMORY_STATE_MUTATORS.has(def.name);

  const isDestructive =
    !isPureRead &&
    (def.requiredPermissions.includes('delete') || DESTRUCTIVE_TOOLS.has(def.name));

  const isIdempotent = isPureRead || !NON_IDEMPOTENT_TOOLS.has(def.name);

  return {
    title: formatToolTitle(def.name),
    readOnlyHint: isPureRead,
    destructiveHint: isDestructive,
    idempotentHint: isIdempotent,
    openWorldHint: false,
    ...def.annotations,
  };
}

/**
 * Recursively serialize a ToolParameter into a complete JSON Schema property.
 */
export function buildParameterSchema(param: ToolParameter): Record<string, unknown> {
  const schema: Record<string, unknown> = {
    type: param.type,
    description: param.description,
  };

  if (param.enum && param.enum.length > 0) {
    schema.enum = param.enum;
  }

  if (param.type === 'array' && param.items) {
    schema.items = buildParameterSchema(param.items);
  }

  if (param.type === 'object') {
    if (param.properties && Object.keys(param.properties).length > 0) {
      const nestedProps: Record<string, Record<string, unknown>> = {};
      for (const [key, propDef] of Object.entries(param.properties)) {
        const propSchema: Record<string, unknown> = { type: propDef.type };
        if (propDef.description) {
          propSchema.description = propDef.description;
        }
        if (propDef.enum && propDef.enum.length > 0) {
          propSchema.enum = propDef.enum;
        }
        nestedProps[key] = propSchema;
      }
      schema.properties = nestedProps;
    }

    if (param.additionalProperties !== undefined) {
      schema.additionalProperties = param.additionalProperties;
    }
  }

  return schema;
}

/**
 * Build the complete MCP Tool object (inputSchema + annotations) for tools/list.
 */
export function buildMcpTool(def: ToolDefinition): Tool {
  const properties: Record<string, object> = {};
  const required: string[] = [];

  for (const param of def.parameters) {
    properties[param.name] = buildParameterSchema(param);
    if (param.required) {
      required.push(param.name);
    }
  }

  return {
    name: def.name,
    description: def.description,
    inputSchema: {
      type: 'object',
      properties,
      required,
    },
    annotations: getToolAnnotations(def),
  };
}
