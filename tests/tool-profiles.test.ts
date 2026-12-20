/**
 * Tool Profile & TDQS Consolidation Tests
 * Verifies the tool-exposure profiles (minimal/standard/full), legacy alias
 * execution, retired-tool guidance, and tool-registry naming integrity.
 */
import ExcelJS from 'exceljs';
import { TOOL_DEFINITIONS, getAllToolNames } from '../src/tools/tool-definitions.js';
import {
  DEFAULT_TOOL_PROFILE,
  LEGACY_TOOL_ALIASES,
  RETIRED_TOOL_SUGGESTIONS,
  getActiveToolCount,
  getActiveToolDefinitions,
  getToolProfileFromEnv,
  getToolProfileInfo,
  resolveToolProfile,
  validateToolProfiles,
} from '../src/tools/tool-profiles.js';
import { ExcelService } from '../src/services/excel-service.js';
import { ToolHandler } from '../src/tools/tool-handler.js';
import { PermissionChecker } from '../src/security/permission-checker.js';
import { Logger } from '../src/utils/logger.js';
import { PermissionConfig } from '../src/types/index.js';

const config = (overrides: Partial<PermissionConfig> = {}): PermissionConfig => ({
  allowedPaths: [],
  deniedPaths: [],
  maxFileSize: 50 * 1024 * 1024,
  allowedExtensions: ['.xlsx', '.xls', '.xlsm', '.xlsb'],
  permissions: ['read', 'write', 'delete'],
  ...overrides,
});

describe('Tool profiles', () => {
  it('default profile is standard', () => {
    expect(DEFAULT_TOOL_PROFILE).toBe('standard');
    expect(resolveToolProfile(undefined)).toBe('standard');
    expect(resolveToolProfile('bogus')).toBe('standard');
    expect(resolveToolProfile('minimal')).toBe('minimal');
    expect(resolveToolProfile('full')).toBe('full');
  });

  it('reads MCP_TOOL_PROFILE from the environment (case/space tolerant)', () => {
    expect(getToolProfileFromEnv({})).toBe('standard');
    expect(getToolProfileFromEnv({ MCP_TOOL_PROFILE: 'FULL' })).toBe('full');
    expect(getToolProfileFromEnv({ MCP_TOOL_PROFILE: ' minimal ' })).toBe('minimal');
    expect(getToolProfileFromEnv({ MCP_TOOL_PROFILE: 'nonsense' })).toBe('standard');
  });

  it('profile membership references only existing tools', () => {
    expect(validateToolProfiles()).toEqual([]);
  });

  it('advertises nested tool counts: minimal < standard < full', () => {
    const minimal = getActiveToolDefinitions('minimal').map((t) => t.name);
    const standard = getActiveToolDefinitions('standard').map((t) => t.name);
    const full = getActiveToolDefinitions('full').map((t) => t.name);

    expect(full).toHaveLength(TOOL_DEFINITIONS.length);
    expect(standard.length).toBeLessThan(full.length);
    expect(minimal.length).toBeLessThan(standard.length);
    expect(minimal.length).toBeLessThanOrEqual(20);

    for (const name of minimal) {
      expect(standard).toContain(name);
    }
    for (const name of standard) {
      expect(full).toContain(name);
    }
  });

  it('reports profile info with counts', () => {
    const info = getToolProfileInfo('standard');
    expect(info.profile).toBe('standard');
    expect(info.totalToolCount).toBe(TOOL_DEFINITIONS.length);
    expect(info.advertisedToolCount).toBe(getActiveToolCount('standard'));
  });

  it('full registry has no duplicate tool names', () => {
    const names = getAllToolNames();
    expect(new Set(names).size).toBe(names.length);
  });

  it('every tool name follows the excel_<verb_noun> snake_case convention', () => {
    for (const tool of TOOL_DEFINITIONS) {
      expect(tool.name).toMatch(/^excel_[a-z][a-z0-9]*(_[a-z0-9]+)*$/);
    }
  });

  it('every tool has a substantive, disambiguated description', () => {
    for (const tool of TOOL_DEFINITIONS) {
      expect(tool.description.length).toBeGreaterThan(40);
      expect(tool.description.trim()).toBe(tool.description);
    }
  });

  it('every legacy alias points at an existing canonical tool', () => {
    const known = new Set(getAllToolNames());
    for (const [legacy, alias] of Object.entries(LEGACY_TOOL_ALIASES)) {
      expect(known.has(alias.target)).toBe(true);
      // Aliases must not collide with canonical names.
      expect(known.has(legacy)).toBe(false);
    }
  });

  it('every retired tool is no longer advertised', () => {
    const known = new Set(getAllToolNames());
    for (const legacy of Object.keys(RETIRED_TOOL_SUGGESTIONS)) {
      expect(known.has(legacy)).toBe(false);
    }
  });
});

describe('Legacy alias execution through the real ToolHandler', () => {
  let excelService: ExcelService;
  let handler: ToolHandler;
  const fileName = 'profiles.xlsx';
  const sheetName = 'Sheet1';

  beforeEach(() => {
    const permChecker = new PermissionChecker(config());
    const logger = new Logger('silent');
    excelService = new ExcelService(permChecker, logger);
    handler = new ToolHandler(excelService, permChecker, logger);
    // Register an in-memory workbook under the expected name.
    excelService.getActiveWorkbooks().set(fileName, new ExcelJS.Workbook());
    excelService.getActiveWorkbooks().get(fileName)!.addWorksheet(sheetName);
  });

  it('legacy vlookup alias writes the identical formula', async () => {
    const res = await handler.executeTool('excel_vlookup', {
      filename: fileName, worksheet: sheetName, targetCell: 'D5',
      lookupValue: 'Alice', tableArray: 'A1:B10', colIndex: 2, rangeLookup: false,
    });
    expect(res.success).toBe(true);
    expect((res.data as { formula?: string }).formula).toBe('VLOOKUP("Alice",A1:B10,2,false)');
  });

  it('legacy data-bar alias routes through add_conditional_format', async () => {
    const res = await handler.executeTool('excel_add_data_bar', {
      filename: fileName, worksheet: sheetName, startCell: 'A1', endCell: 'A5', color: '638EC6',
    });
    expect(res.success).toBe(true);
  });

  it('legacy check_circular alias answers with circular-reference fields', async () => {
    const res = await handler.executeTool('excel_check_circular', {
      filename: fileName, worksheet: sheetName,
    });
    expect(res.success).toBe(true);
    const data = res.data as { hasCircularReferences: boolean };
    expect(data.hasCircularReferences).toBe(false);
  });

  it('retired tools return an actionable error with their replacement', async () => {
    const res = await handler.executeTool('excel_vnd_currency_format', {
      filename: fileName, worksheet: sheetName, startCell: 'A1', endCell: 'A5',
    });
    expect(res.success).toBe(false);
    expect(res.error).toContain('excel_accounting_format');
    expect(res.error).toContain('₫');
  });

  it('canonical manage_duplicates + apply_lookup work directly', async () => {
    const ws = excelService.getActiveWorkbooks().get(fileName)!.getWorksheet(sheetName)!;
    ws.getCell('A1').value = 'x';
    ws.getCell('A2').value = 'y';
    ws.getCell('A3').value = 'x';

    const dup = await handler.executeTool('excel_manage_duplicates', {
      filename: fileName, worksheet: sheetName, action: 'count',
      startCell: 'A1', endCell: 'A3',
    });
    expect(dup.success).toBe(true);
    expect((dup.data as { duplicateValues: number }).duplicateValues).toBe(1);

    const lookup = await handler.executeTool('excel_apply_lookup', {
      filename: fileName, worksheet: sheetName, targetCell: 'E1', lookupType: 'vlookup',
      lookupValue: 'x', tableArray: 'A1:A3', colIndex: 1,
    });
    expect(lookup.success).toBe(true);
  });
});
