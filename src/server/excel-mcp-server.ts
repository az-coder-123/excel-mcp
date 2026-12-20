/**
 * Excel MCP Server - Main server implementation
 * Single Responsibility: MCP protocol handling and server lifecycle
 */

import { Server } from '@modelcontextprotocol/sdk/server/index.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import {
  CallToolRequestSchema,
  ListToolsRequestSchema,
  Tool,
  CallToolResult,
} from '@modelcontextprotocol/sdk/types.js';

import { Logger } from '../utils/logger.js';
import { PermissionChecker } from '../security/permission-checker.js';
import { ExcelService } from '../services/excel-service.js';
import { ToolHandler } from '../tools/tool-handler.js';
import { buildMcpTool } from '../tools/tool-annotations.js';
import { getActiveToolDefinitions, getToolProfileInfo, resolveToolProfile } from '../tools/tool-profiles.js';
import { ServerConfig, PermissionConfig } from '../types/index.js';

export class ExcelMCPServer {
  private server: Server;
  private logger: Logger;
  private permissionChecker: PermissionChecker;
  private excelService: ExcelService;
  private toolHandler: ToolHandler;
  private config: ServerConfig;

  constructor(config?: Partial<ServerConfig>) {
    // Initialize configuration
    this.config = this.mergeConfig(config);

    // Initialize logger
    this.logger = new Logger(this.config.logLevel);

    // Initialize permission checker
    this.permissionChecker = new PermissionChecker(this.config.permissions);

    // Initialize Excel service
    this.excelService = new ExcelService(this.permissionChecker, this.logger);

    // Initialize tool handler
    this.toolHandler = new ToolHandler(
      this.excelService,
      this.permissionChecker,
      this.logger
    );

    // Initialize MCP server
    this.server = new Server(
      {
        name: this.config.name,
        version: this.config.version,
      },
      {
        capabilities: {
          tools: {},
        },
        instructions: [
          'Excel MCP Server operates on local Excel files (.xlsx, .xls, .xlsm, .xlsb) inside configured allowed paths.',
          'Standard workflow: call excel_open_workbook (or excel_create_workbook) first to load a workbook into memory, use excel_list_worksheets or excel_get_workbook_context to inspect sheet names, perform read/write/format/analysis operations referencing the opened workbook name, call excel_save_workbook to persist changes to disk, and call excel_close_workbook when finished.',
          'All edits stay in memory until excel_save_workbook is called; closing without saving discards unsaved changes.',
          'By default the lean 20-tool profile is advertised; set MCP_TOOL_PROFILE=standard or MCP_TOOL_PROFILE=full to advertise additional formatting, accounting, protection, and formula-auditing tools (all 103 tools remain callable in every profile).',
        ].join(' '),
      }
    );

    this.setupHandlers();
    const profileInfo = getToolProfileInfo(this.config.toolProfile);
    this.logger.info(
      `Excel MCP Server initialized (profile: ${profileInfo.profile}, advertising ${profileInfo.advertisedToolCount}/${profileInfo.totalToolCount} tools)`
    );
  }

  /**
   * Merge user config with defaults
   */
  private mergeConfig(userConfig?: Partial<ServerConfig>): ServerConfig {
    const defaultPermissions: PermissionConfig = {
      allowedPaths: [process.cwd()], // Default to process.cwd() for secure default-deny containment
      deniedPaths: [
        '/etc/*',
        '/sys/*',
        '/proc/*',
        'C:\\Windows\\*',
        'C:\\Program Files\\*',
      ],
      maxFileSize: 50 * 1024 * 1024, // 50MB
      allowedExtensions: ['.xlsx', '.xls', '.xlsm', '.xlsb'],
      permissions: ['read', 'write', 'delete'],
    };

    const defaultConfig: ServerConfig = {
      name: 'excel-mcp',
      version: '1.0.0',
      permissions: defaultPermissions,
      logLevel: 'info',
      maxConcurrentOperations: 10,
      operationTimeout: 30000,
      toolProfile: resolveToolProfile(process.env.MCP_TOOL_PROFILE),
    };

    return {
      ...defaultConfig,
      ...userConfig,
      permissions: {
        ...defaultConfig.permissions,
        ...userConfig?.permissions,
      },
    };
  }

  /**
   * Set up MCP request handlers
   */
  private setupHandlers(): void {
    // Handle list tools request (advertises only the active tool profile)
    this.server.setRequestHandler(ListToolsRequestSchema, async () => {
      const activeTools = getActiveToolDefinitions(this.config.toolProfile);
      this.logger.debug(`Listing available tools (${activeTools.length} advertised)`);

      const tools: Tool[] = activeTools.map((def) => buildMcpTool(def));

      return { tools };
    });

    // Handle call tool request
    this.server.setRequestHandler(CallToolRequestSchema, async (request) => {
      const { name, arguments: args } = request.params;
      this.logger.info(`Tool call received: ${name}`);

      const result = await this.toolHandler.executeTool(name, args || {});

      return this.formatToolResult(result);
    });

    // Error handling
    this.server.onerror = (error) => {
      this.logger.error('Server error', { error: error.message });
    };
  }

  /**
   * Return the exact MCP Tool objects advertised for the active profile.
   */
  public getAdvertisedTools(): Tool[] {
    return getActiveToolDefinitions(this.config.toolProfile).map((def) => buildMcpTool(def));
  }

  /**
   * Format tool result for MCP response
   */
  private formatToolResult(result: {
    success: boolean;
    data?: unknown;
    error?: string;
  }): CallToolResult {
    if (!result.success) {
      return {
        content: [
          {
            type: 'text',
            text: `Error: ${result.error}`,
          },
        ],
        isError: true,
      };
    }

    const text = typeof result.data === 'string' 
      ? result.data 
      : JSON.stringify(result.data, null, 2);

    return {
      content: [
        {
          type: 'text',
          text,
        },
      ],
    };
  }

  /**
   * Start the server
   */
  public async start(): Promise<void> {
    try {
      const transport = new StdioServerTransport();
      await this.server.connect(transport);
      this.logger.info('Excel MCP Server started and listening on stdio');
    } catch (error) {
      this.logger.error('Failed to start server', {
        error: error instanceof Error ? error.message : 'Unknown error',
      });
      throw error;
    }
  }

  /**
   * Stop the server
   */
  public async stop(): Promise<void> {
    try {
      await this.server.close();
      this.logger.info('Excel MCP Server stopped');
    } catch (error) {
      this.logger.error('Failed to stop server', {
        error: error instanceof Error ? error.message : 'Unknown error',
      });
      throw error;
    }
  }

  /**
   * Get server configuration
   */
  public getConfig(): ServerConfig {
    return { ...this.config };
  }

  /**
   * Update permission configuration
   */
  public updatePermissions(permissions: Partial<PermissionConfig>): void {
    this.permissionChecker.updateConfig(permissions);
    this.logger.info('Permissions updated');
  }
}