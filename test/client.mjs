/**
 * Offline harness for the browser half of dsh-preview-plus.
 *
 * Loads the REAL lib/client.js through a fake ModuleLoader, gives it a fake
 * Client context (slots / locale / documentPreviews), then checks both what it
 * registers and what it renders: the registration shapes must match what
 * ui-sidebar-documentpreview expects, and the spreadsheet body must turn real
 * workbook bytes into a table.
 *
 *   node test/client.mjs "<workbook path>"
 *
 * Needs jsdom, react and react-dom; see README (test deps are not shipped).
 */
import fs from 'node:fs';
import path from 'node:path';
import { createRequire } from 'node:module';
import { fileURLToPath } from 'node:url';

const here = path.dirname(fileURLToPath(import.meta.url));

// Test-only dependencies (jsdom, react, react-dom) are installed OUTSIDE the
// plugin so nothing extra ships with it; point PP_TEST_DEPS at that directory.
const depsDir = process.env.PP_TEST_DEPS ?? path.join(here, '_deps');
const requireFromDeps = createRequire(path.join(depsDir, 'noop.cjs'));
const { JSDOM } = requireFromDeps('jsdom');
const React = requireFromDeps('react');
const { createRoot } = requireFromDeps('react-dom/client');
const act = React.act ?? requireFromDeps('react-dom/test-utils').act;

const CLIENT = path.join(here, '..', 'lib', 'client.js');
const WORKBOOK = process.argv[2]
	?? 'F:/1 工作/2627财年/豪能股份/5、综合类/风险评估-成果包-豪能股份/E1006-JC-其他项目检查程序-2026-成都豪能.xlsm';

const results = [];
function check(name, ok, detail = '') {
	results.push({ name, ok });
	console.log(`${ok ? 'ok   ' : 'FAIL '} ${name}${detail === '' ? '' : ` — ${detail}`}`);
}

// ── DOM ──────────────────────────────────────────────────────────────────────
const dom = new JSDOM('<!doctype html><html><body><div id="root"></div></body></html>', {
	url: 'http://127.0.0.1:3080/',
	pretendToBeVisual: true,
});
globalThis.window = dom.window;
globalThis.document = dom.window.document;
Object.defineProperty(globalThis, 'navigator', { value: dom.window.navigator, configurable: true, writable: true });
globalThis.HTMLElement = dom.window.HTMLElement;
globalThis.IS_REACT_ACT_ENVIRONMENT = true;

const posted = [];
globalThis.fetch = async (url, init) => {
	posted.push({ url: String(url), body: init?.body });
	return { ok: true };
};

// ── load the plugin's real client module ─────────────────────────────────────
let factory;
window.__ModuleLoader__ = { load: (definition) => { factory = definition.factory; } };
const source = fs.readFileSync(CLIENT, 'utf8');
new Function('window', 'require', source)(window, (name) => {
	if (name === 'react') return React;
	throw new Error(`unexpected require(${name})`);
});
check('module registers itself with the ModuleLoader', typeof factory === 'function');

const module_ = factory((name) => {
	if (name === 'react') return React;
	throw new Error(`unexpected require(${name})`);
});
check('plugin injects the services it uses', Array.isArray(module_.inject)
	&& ['slots', 'locale', 'documentPreviews'].every((name) => module_.inject.includes(name)),
	JSON.stringify(module_.inject));

// ── fake Client context ──────────────────────────────────────────────────────
const definitions = [];
const listeners = new Set();
const slots = [];
const dictionaries = new Map();
const effects = [];
const notifyPreviews = () => { for (const listener of listeners) listener(); };
const ctx = {
	effect(fn, label) {
		const dispose = fn();
		effects.push({ label, dispose });
		return dispose;
	},
	locale: {
		register(ns, dicts) {
			dictionaries.set(ns, dicts);
			return () => { dictionaries.delete(ns); };
		},
		bind(ns) {
			return (key, vars) => {
				const dict = dictionaries.get(ns)?.zh ?? {};
				const template = dict[key] ?? key;
				return vars === undefined ? template : template.replace(/\{(\w+)\}/g, (all, name) => String(vars[name] ?? all));
			};
		},
	},
	documentPreviews: {
		register(definition) {
			if (definitions.some((entry) => entry.id === definition.id)) throw new Error(`duplicate implementation "${definition.id}"`);
			definitions.push(definition);
			notifyPreviews();
			return () => {
				const at = definitions.indexOf(definition);
				if (at >= 0) definitions.splice(at, 1);
				notifyPreviews();
			};
		},
		getSnapshot() { return [...definitions]; },
		subscribe(listener) {
			listeners.add(listener);
			return () => { listeners.delete(listener); };
		},
	},
	slots: {
		inject(name, register) {
			const dispose = register();
			return dispose;
		},
		register(options, component) {
			slots.push({ ...options, component });
			return () => { slots.splice(slots.findIndex((entry) => entry.key === options.key), 1); };
		},
	},
};

await module_.apply(ctx);

// ── registration shape ───────────────────────────────────────────────────────
check('four renderers registered', definitions.length === 4, definitions.map((entry) => entry.id).join(', '));
const spreadsheet = definitions.find((entry) => entry.id === 'dsh-preview-plus/spreadsheet');
check('xlsm family claims .xlsm .xltx .xltm',
	spreadsheet !== undefined && ['xlsm', 'xltx', 'xltm'].every((suffix) => spreadsheet.extensions.includes(suffix)),
	JSON.stringify(spreadsheet?.extensions));
check('every renderer reads complete bytes', definitions.every((entry) => entry.loading === 'bytes-complete'));
check('binary suffixes are declared inside extensions', definitions.every(
	(entry) => entry.binaryExtensions.every((suffix) => entry.extensions.includes(suffix))));
check('renderers stay in the extension priority band', definitions.every((entry) => entry.priority === 'extension'));
check('titles come from the locale dictionary', definitions.every((entry) => typeof entry.title() === 'string' && entry.title() !== ''));
check('a body is registered per renderer under its own key',
	slots.length === 4 && definitions.every((entry) => slots.some((slot) => slot.key === entry.id && slot.name === 'sidebar.right.tab.document')),
	JSON.stringify(slots.map((slot) => slot.key)));
check('every body carries the locale namespace', slots.every((slot) => slot.locale === 'previewPlus'));
check('media suffixes exclude the spreadsheet family',
	definitions.find((entry) => entry.id === 'dsh-preview-plus/media').extensions.includes('xlsm') === false);
check('unviewable formats get a card renderer',
	['7z', 'rar', 'sqlite', 'ttf', 'xlsb'].every((suffix) => definitions.find((entry) => entry.id === 'dsh-preview-plus/binary').extensions.includes(suffix)));

// ── ownership hand-off ───────────────────────────────────────────────────────
// Quire's editor claims the workbook family once its table is widened; the two
// plugins must not fight over the suffix, so preview-plus yields and returns.
const competitor = ctx.documentPreviews.register({
	id: 'test/quire-like-editor',
	extensions: ['docx', 'docm', 'dotx', 'dotm', 'xlsx', 'xlsm', 'xltx', 'xltm'],
	binaryExtensions: ['docx', 'xlsx', 'xlsm'],
	priority: 'extension',
	title: () => 'Quire 编辑',
	loading: 'renderer',
});
check('a competing workbook editor makes the built-in grid stand down',
	definitions.some((entry) => entry.id === 'dsh-preview-plus/spreadsheet') === false,
	definitions.map((entry) => entry.id).join(', '));
check('the other renderers keep working while the grid stands down',
	['dsh-preview-plus/media', 'dsh-preview-plus/archive', 'dsh-preview-plus/binary']
		.every((id) => definitions.some((entry) => entry.id === id)));
competitor();
check('the grid comes back when the competitor leaves',
	definitions.some((entry) => entry.id === 'dsh-preview-plus/spreadsheet'));

// ── rendering ────────────────────────────────────────────────────────────────
const container = document.getElementById('root');
const root = createRoot(container);
const t = ctx.locale.bind('previewPlus');

async function renderBody(id, props) {
	const slot = slots.find((entry) => entry.key === id);
	await act(async () => {
		root.render(React.createElement(slot.component, { t, ...props }));
	});
	return slot;
}

async function settle(predicate, budgetMs = 4000) {
	const started = Date.now();
	while (Date.now() - started < budgetMs) {
		if (predicate()) return true;
		await act(async () => { await new Promise((resolve) => setTimeout(resolve, 25)); });
	}
	return predicate();
}

const bytes = new Uint8Array(fs.readFileSync(WORKBOOK));
check('workbook fixture exists', bytes.length > 1000, `${bytes.length} bytes`);
const address = `dsh-resource://file/session-1/${WORKBOOK.replaceAll('\\', '/')}`;
await renderBody('dsh-preview-plus/spreadsheet', { content: { kind: 'bytes', data: bytes }, resourceAddress: address, sessionId: 'session-1' });
await settle(() => container.textContent.includes('检查程序-FPYSTDLY-JC001'));
const html = container.innerHTML;
check('spreadsheet body renders the first worksheet name', container.textContent.includes('FPYSTDLY-JC001'));
check('values from the workbook reach the table', container.textContent.includes('成都豪能科技股份有限公司'));
check('date-formatted cells render as dates', container.textContent.includes('2026-11-18'));
check('every worksheet becomes a tab', container.textContent.includes('FPYSTDLY-JC007'));
check('the grid is a real table', /<table/.test(html) && /<td/.test(html), `${(html.match(/<td/g) ?? []).length} cells`);
check('merged ranges render as spanning cells', container.querySelector('td[colspan="6"]') !== null,
	String(container.querySelector('td[colspan]')?.getAttribute('colspan')));
check('column widths become explicit columns', container.querySelectorAll('table > colgroup > col').length > 2,
	String(container.querySelectorAll('table > colgroup > col').length));
check('the sheet keeps a fixed layout sized by its columns',
	/<table[^>]*table-layout:\s*fixed/.test(html.replaceAll('tableLayout', 'table-layout')),
	html.slice(0, 200));
check('parse telemetry reached the host route', posted.some((entry) => String(entry.body).includes('spreadsheet-parsed')),
	posted.map((entry) => entry.url).join(','));
check('no error line is shown', container.textContent.includes('读取失败') === false);

// broken bytes fall back to a readable line instead of throwing
await renderBody('dsh-preview-plus/spreadsheet', { content: { kind: 'bytes', data: new Uint8Array([1, 2, 3, 4]) }, resourceAddress: 'dsh-resource://file/s/notes.xlsm' });
await settle(() => container.textContent.includes('读取失败'));
check('unreadable workbook reports a failure line', container.textContent.includes('读取失败'), container.textContent.slice(0, 120));

// ── editing and saving ───────────────────────────────────────────────────────
const realPath = 'dsh-resource://file/session-1/' + WORKBOOK.replaceAll('\\', '/');
let saveRequest;
await renderBody('dsh-preview-plus/spreadsheet', {
	content: { kind: 'bytes', data: bytes },
	resourceAddress: realPath,
	sessionId: 'session-1',
});
await settle(() => container.querySelectorAll('td[data-r]').length > 0);
check('an absolute address makes cells editable',
	container.querySelector('td[data-r="3"][data-c="3"]')?.getAttribute('contenteditable') === 'true');

const cell = container.querySelector('td[data-r="3"][data-c="3"]');
cell.textContent = '面板改的值'
await act(async () => { cell.dispatchEvent(new window.FocusEvent('focusout', { bubbles: true })) });
check('editing a cell marks the sheet dirty',
	container.querySelector('[data-preview-plus-dirty]')?.textContent?.includes('1') === true,
	String(container.querySelector('[data-preview-plus-dirty]')?.textContent));

const pasteCell = container.querySelector('td[data-r="3"][data-c="3"]');
pasteCell.textContent = '甲\t乙'
const pasteEvent = new window.Event('paste', { bubbles: true, cancelable: true });
pasteEvent.clipboardData = { getData: () => 'a\tb\n1\t2' };
await act(async () => { pasteCell.dispatchEvent(pasteEvent) });
const dirtyAfterPaste = container.querySelector('[data-preview-plus-dirty]')?.textContent ?? '';
check('a pasted block becomes several edits', /(4|5|6)/.test(dirtyAfterPaste), dirtyAfterPaste);

const saveButton = [...container.querySelectorAll('button')].find((button) => button.textContent === '保存');
check('the save bar offers a save button', saveButton !== undefined);
globalThis.fetch = async (url, init) => {
	if (String(url).includes('/preview-plus/save')) {
		saveRequest = JSON.parse(init.body);
		return { ok: true, status: 200, json: async () => ({ ok: true, mode: 'inplace', path: saveRequest.path, backup: 'x.bak-1.xlsm', changed: saveRequest.edits.length, sha256: 'deadbeef' }) };
	}
	posted.push({ url: String(url), body: init?.body });
	return { ok: true, status: 200, json: async () => ({ ok: true }) };
};
await act(async () => { saveButton.dispatchEvent(new window.MouseEvent('click', { bubbles: true })) });
await settle(() => container.querySelector('[data-preview-plus-dirty]') === null);
check('saving sends the absolute path and the conflict token',
	typeof saveRequest?.path === 'string' && /^[A-Za-z]:\//.test(saveRequest.path) && saveRequest.path.endsWith('.xlsm')
		&& typeof saveRequest.sha256 === 'string',
	String(saveRequest?.path));
check('saving sends typed edit kinds',
	Array.isArray(saveRequest?.edits) && saveRequest.edits.length > 0 && saveRequest.edits.every((entry) => ['number', 'text'].includes(entry.kind)),
	JSON.stringify(saveRequest?.edits?.slice(0, 2)));
check('a successful save clears the dirty badge', container.querySelector('[data-preview-plus-dirty]') === null);
check('a successful save reports the backup', /已保存/.test(container.textContent), String(container.querySelector('[data-preview-plus-status]')?.textContent));

// A refused save keeps the edits and shows why.
const secondCell = container.querySelector('td[data-r="3"][data-c="5"]');
secondCell.textContent = '再改一次';
await act(async () => { secondCell.dispatchEvent(new window.FocusEvent('focusout', { bubbles: true })) });
globalThis.fetch = async (url, init) => {
	if (String(url).includes('/preview-plus/save')) {
		return { ok: false, status: 409, json: async () => ({ ok: false, message: '文件已被其他程序改动（或用 Excel 存过），刷新预览后再改，避免互相覆盖' }) };
	}
	posted.push({ url: String(url), body: init?.body });
	return { ok: true, status: 200, json: async () => ({ ok: true }) };
};
const saveAgain = [...container.querySelectorAll('button')].find((button) => button.textContent === '保存');
await act(async () => { saveAgain.dispatchEvent(new window.MouseEvent('click', { bubbles: true })) });
await settle(() => container.querySelector('[data-preview-plus-status]')?.textContent?.includes('改动') === true);
check('a refused save keeps the edits', container.querySelector('[data-preview-plus-dirty]') !== null);
check('a refused save explains why', /改动|覆盖/.test(String(container.querySelector('[data-preview-plus-status]')?.textContent)));

const discard = [...container.querySelectorAll('button')].find((button) => button.textContent === '放弃修改');
await act(async () => { discard?.dispatchEvent(new window.MouseEvent('click', { bubbles: true })) });
check('discarding clears every edit', container.querySelector('[data-preview-plus-dirty]') === null);

// binary card
await renderBody('dsh-preview-plus/binary', {
	content: { kind: 'bytes', data: new Uint8Array([0x25, 0x50, 0x44, 0x46, 0x2d, 0x31, 0x2e, 0x37, 0, 1, 2]) },
	resourceAddress: 'dsh-resource://file/s/sample.bin',
});
await settle(() => container.textContent.includes('PDF'));
check('binary card names the sniffed kind', container.textContent.includes('PDF'));
check('binary card shows size and leading bytes', container.textContent.includes('Leading bytes') || container.textContent.includes('开头字节'));
check('binary card shows a hex dump', /000000\s+25 50 44 46/.test(container.textContent));

// archive listing (a workbook is a zip, so the same bytes prove the reader)
await renderBody('dsh-preview-plus/archive', { content: { kind: 'bytes', data: bytes }, resourceAddress: 'dsh-resource://file/s/bundle.zip' });
await settle(() => container.textContent.includes('xl/workbook.xml'));
check('archive body lists real entries', container.textContent.includes('xl/sharedStrings.xml'), container.textContent.slice(0, 120));

// media body hands the bytes to the browser player
await renderBody('dsh-preview-plus/media', { content: { kind: 'bytes', data: new Uint8Array([0, 0, 0, 32]) }, resourceAddress: 'dsh-resource://file/s/clip.mp4' });
await settle(() => container.querySelector('video') !== null);
check('media body renders a video element with a blob url',
	container.querySelector('video')?.getAttribute('src')?.startsWith('blob:') === true,
	String(container.querySelector('video')?.getAttribute('src')));

// empty content is not an exception
await renderBody('dsh-preview-plus/media', { content: { kind: 'bytes', data: new Uint8Array() }, resourceAddress: 'dsh-resource://file/s/x.mp3' });

const failed = results.filter((entry) => !entry.ok);
console.log(`\n${results.length - failed.length}/${results.length} checks passed`);
if (failed.length > 0) process.exitCode = 1;
