import * as fs from 'fs';
import * as os from 'os';
import * as Path from 'path';
import Excel from 'exceljs';
import { Constants, ExcelToCfg, Role } from '../index';

async function waitForFile(filePath: string, timeoutMs = 5000): Promise<string> {
    const start = Date.now();
    while (Date.now() - start < timeoutMs) {
        if (fs.existsSync(filePath)) {
            const content = fs.readFileSync(filePath, 'utf8');
            if (content.trim().length > 0) {
                return content;
            }
        }
        await new Promise((resolve) => setTimeout(resolve, 50));
    }
    throw new Error(`等待文件超时: ${filePath}`);
}

function createTempDir(prefix: string): string {
    return fs.mkdtempSync(Path.join(os.tmpdir(), prefix));
}

describe('Constants', () => {
    it('ejsTemplateDir 指向用户目录下的 .dTools/ejs', () => {
        expect(Constants.ejsTemplateDir()).toBe(
            Path.join(os.homedir(), Constants.SETTING_DIR, Constants.EJS_TEMPLATE_DIR),
        );
    });
});

describe('ExcelToCfg 基础方法', () => {
    it('getFileName / getCfgPrefix 能正确解析文件名', () => {
        const cfg = new ExcelToCfg(
            Role.SERVER,
            'subdir/G全局表_global_setting.xlsx',
            '/tmp',
            ['/tmp/out'],
        );
        expect(cfg.getFileName()).toBe('G全局表_global_setting.xlsx');
        expect(cfg.getCfgPrefix()).toBe('global_setting');
    });

    it('输出路径为空时 convert 直接终止且不抛错', () => {
        const logs: string[] = [];
        const cfg = new ExcelToCfg(Role.SERVER, 'a.xlsx', '/tmp', [], (info) => logs.push(info));
        expect(() => cfg.convert()).not.toThrow();
        expect(logs.some((line) => line.includes('项目输出路径为空'))).toBe(true);
    });

    it('非 xlsx 文件 convert 抛错', () => {
        const cfg = new ExcelToCfg(Role.SERVER, 'a.xls', '/tmp', ['/tmp/out']);
        expect(() => cfg.convert()).toThrow('不是xlsx文件');
    });
});

describe('ExcelToCfg 转换集成', () => {
    const sampleDir = __dirname;
    const sampleFile = 'G全局表_global_setting.xlsx';

    it('SERVER 角色可转换示例表并跳过 .ignore 行', async () => {
        const outDir = createTempDir('excel-to-cfg-sample-');
        const logs: string[] = [];

        ExcelToCfg.roleConvert(Role.SERVER, sampleDir, sampleFile, [outDir], (info) => logs.push(info));

        const outFile = Path.join(outDir, 'global_setting_data.json');
        const content = await waitForFile(outFile);
        const rows = JSON.parse(content) as Array<{ id: number; val: string }>;

        expect(logs.some((line) => line.includes('global_setting_data'))).toBe(true);
        expect(rows.map((row) => row.id)).toEqual([1, 2, 4, 5, 6, 7, 8, 9, 10, 11, 12]);
        expect(rows[0]).toEqual({ id: 1, val: '200' });
        expect(rows.find((row) => row.id === 3)).toBeUndefined();

        fs.rmSync(outDir, { recursive: true, force: true });
    });

    it('按 CLIENT / SERVER 列过滤输出字段', async () => {
        const workDir = createTempDir('excel-to-cfg-role-');
        const fileName = 'T测试_role_filter.xlsx';
        const filePath = Path.join(workDir, fileName);

        const workbook = new Excel.Workbook();
        const sheet = workbook.addWorksheet('data');
        sheet.addRow(['编号', '客户端', '服务器']);
        sheet.addRow(['id', 'clientVal', 'serverVal']);
        sheet.addRow(['int', 'string', 'string']);
        sheet.addRow(['ALL', 'CLIENT', 'SERVER']);
        sheet.addRow([1, 'c1', 's1']);
        sheet.addRow([2, 'c2', 's2']);
        await workbook.xlsx.writeFile(filePath);

        const clientOut = Path.join(workDir, 'client');
        const serverOut = Path.join(workDir, 'server');
        fs.mkdirSync(clientOut);
        fs.mkdirSync(serverOut);

        ExcelToCfg.roleConvert(Role.CLIENT, workDir, fileName, [clientOut]);
        ExcelToCfg.roleConvert(Role.SERVER, workDir, fileName, [serverOut]);

        const clientRows = JSON.parse(
            await waitForFile(Path.join(clientOut, 'role_filter_data.json')),
        ) as Array<Record<string, unknown>>;
        const serverRows = JSON.parse(
            await waitForFile(Path.join(serverOut, 'role_filter_data.json')),
        ) as Array<Record<string, unknown>>;

        expect(clientRows).toEqual([
            { id: 1, clientVal: 'c1' },
            { id: 2, clientVal: 'c2' },
        ]);
        expect(serverRows).toEqual([
            { id: 1, serverVal: 's1' },
            { id: 2, serverVal: 's2' },
        ]);

        fs.rmSync(workDir, { recursive: true, force: true });
    });

    it('sheet 名含 c. 时 SERVER 角色忽略该 sheet', async () => {
        const workDir = createTempDir('excel-to-cfg-csheet-');
        const fileName = 'T测试_client_sheet.xlsx';
        const filePath = Path.join(workDir, fileName);

        const workbook = new Excel.Workbook();
        const sheet = workbook.addWorksheet('c.data');
        sheet.addRow(['编号', '值']);
        sheet.addRow(['id', 'val']);
        sheet.addRow(['int', 'string']);
        sheet.addRow(['ALL', 'ALL']);
        sheet.addRow([1, 'only-client']);
        await workbook.xlsx.writeFile(filePath);

        const outDir = Path.join(workDir, 'out');
        fs.mkdirSync(outDir);
        const logs: string[] = [];

        ExcelToCfg.roleConvert(Role.SERVER, workDir, fileName, [outDir], (info) => logs.push(info));

        await new Promise((resolve) => setTimeout(resolve, 800));
        expect(fs.existsSync(Path.join(outDir, 'client_sheet_data.json'))).toBe(false);
        expect(logs.some((line) => line.includes('没有字段符合[SERVER]角色'))).toBe(true);

        fs.rmSync(workDir, { recursive: true, force: true });
    });

    it('roleConvert 遇到非 xlsx 文件直接跳过', () => {
        const workDir = createTempDir('excel-to-cfg-skip-');
        fs.writeFileSync(Path.join(workDir, 'readme.txt'), 'skip me');
        expect(() =>
            ExcelToCfg.roleConvert(Role.SERVER, workDir, 'readme.txt', [workDir]),
        ).not.toThrow();
        fs.rmSync(workDir, { recursive: true, force: true });
    });
});
