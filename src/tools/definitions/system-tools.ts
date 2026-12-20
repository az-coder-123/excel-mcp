/**
 * System Tools - Health check and diagnostics
 * Single Responsibility: System-level operations like health checks
 */

import { ToolDefinition } from '../../types/index.js';

/**
 * Server health check
 * Verifies server status, dependencies, and configuration
 */
export const SYSTEM_TOOLS: ToolDefinition[] = [
  {
    name: 'excel_check_server_health',
    description:
      'Check that the Excel MCP server is running correctly: verifies the ExcelJS engine, filesystem access, permission configuration, and basic workbook operations, then returns a status report (healthy/degraded). Call this first when diagnosing connection or permission issues. Takes no parameters.',
    parameters: [],
    requiredPermissions: [],
  },
];
