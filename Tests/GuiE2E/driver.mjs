// Run in node_repl with the supported @oai/sky client. No SendInput/PInvoke fallback.
import fs from 'node:fs/promises';
import path from 'node:path';
import crypto from 'node:crypto';
import { isDeepStrictEqual } from 'node:util';

export const cases = ['select-all', 'copy', 'navigate', 'paste', 'copy-refresh', 'copy-hashes',
  'delete', 'delete-refresh', 'undo', 'undo-refresh', 'rename', 'rename-refresh',
  'open-file', 'open-folder', 'multiple-selection', 'escape', 'cut-paste', 'overwrite-hashes'];

export class GuiRun {
  constructor(sky, repository, config = {}) {
    this.sky = sky; this.repository = repository;
    this.config = { Split: false, Tabs: 'Top', View: 'Details', ExtraFiles: 0, ...config };
    if (!Number.isInteger(this.config.ExtraFiles) || this.config.ExtraFiles < 0 || this.config.ExtraFiles > 10000)
      throw new Error('ExtraFiles must be between 0 and 10000');
    this.id = crypto.randomUUID(); this.root = path.join(repository, 'logs', 'gui-e2e', this.id);
    this.actions = []; this.results = cases.map(name => ({ name, status: 'NOT RUN',
      conditions: this.config, steps: [], expected: null, actual: null, durationMs: 0 }));
    this.started = Date.now(); this.observation = null;
  }
  async prepare() {
    for (const dir of ['source/06-folder', 'target', 'moved', 'overwrite'])
      await fs.mkdir(path.join(this.root, dir), { recursive: true });
    const files = {
      '01-text.txt': 'Fast Explorer GUI input fixture\n', '03-日本語.txt': '日本語の内容\n',
      '04-Unicode-😀.txt': 'Unicode é 😀\n', '05-empty.bin': Buffer.alloc(0),
      '02-image.png': Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aK2kAAAAASUVORK5CYII=', 'base64'),
      '06-folder/nested.txt': 'nested fixture\n'
    };
    for (const [name, content] of Object.entries(files)) await fs.writeFile(path.join(this.root, 'source', name), content);
    for (let i = 0; i < this.config.ExtraFiles; i++)
      await fs.writeFile(path.join(this.root, 'source', `bulk-${String(i).padStart(4, '0')}.txt`), 'bulk fixture ' + i);
    await fs.writeFile(path.join(this.root, 'overwrite', '01-text.txt'), 'old overwrite target\n');
    await fs.writeFile(path.join(this.root, 'fixture.json'), JSON.stringify({ id: this.id, configuration: this.config, manifest: await this.manifest('source') }, null, 2));
    this.exe = path.join(this.repository, 'Tests', 'GuiE2E', 'bin', 'Debug', 'net10.0-windows10.0.22621.0', 'GuiE2E.exe');
    await fs.writeFile(path.join(path.dirname(this.exe), 'launch.json'), JSON.stringify({ Root: this.root, Id: this.id, ...this.config }, null, 2));
    await this.save(); return { id: this.id, root: this.root, exe: this.exe };
  }
  async manifest(relative) {
    const base = path.join(this.root, relative), result = {};
    const walk = async (dir, prefix = '') => {
      for (const entry of (await fs.readdir(dir, { withFileTypes: true })).sort((a, b) => a.name.localeCompare(b.name))) {
        const name = prefix + entry.name, full = path.join(dir, entry.name);
        if (entry.isSymbolicLink()) throw new Error('Unexpected fixture link');
        if (entry.isDirectory()) { result[name + '/'] = { directory: true }; await walk(full, name + '/'); }
        else { const bytes = await fs.readFile(full); result[name] = { bytes: bytes.length, sha256: crypto.createHash('sha256').update(bytes).digest('hex') }; }
      }
    };
    await walk(base); return result;
  }
  async snapshot() { return JSON.parse(await fs.readFile(path.join(this.root, 'ui-state.json'), 'utf8')); }
  async waitForState(predicate, timeoutMs = 30000) {
    const started = Date.now();
    while (true) {
      const state = await this.snapshot();
      if (predicate(state)) return state;
      if (Date.now() - started >= timeoutMs) throw new Error('GUI state is still pending; inspect before retrying input');
      await new Promise(resolve => setTimeout(resolve, 200));
    }
  }
  async selectWindow() {
    const windows = await this.sky.list_windows();
    const matches = windows.filter(w => w.title === 'Fast Explorer GUI E2E ' + this.id);
    if (matches.length !== 1) throw new Error('Expected one returned fixture window: ' + JSON.stringify(matches));
    this.window = await this.sky.get_window({ id: matches[0].id, app: matches[0].app });
    return this.observe();
  }
  async observe(screenshot = false) {
    this.observation = await this.sky.get_window_state({ window: this.window, include_screenshot: screenshot, include_text: true });
    this.window = this.observation.window;
    return this.observation;
  }
  async act(kind, value) {
    const observed = this.observation;
    if (!observed || (!observed.accessibility && !observed.screenshots?.length))
      throw new Error('Observe, inspect, then act; no stale-index retry');
    const state = await this.snapshot();
    if (!state.ready || state.Tabs.some(t => !path.resolve(t.CurrentPath).startsWith(path.resolve(this.root) + path.sep)))
      throw new Error('Input blocked: target is outside the isolated fixture');
    if (kind === 'type' && !observed.accessibility?.focused_element) throw new Error('Inspect input focus before typing');
    if (kind === 'key' && /(?:windows|meta|super|cmd|command|\bwin\b)/i.test(value)) throw new Error('Windows shortcuts are not permitted');
    const action = { kind, value, timestamp: new Date().toISOString(), focusedBefore: observed.accessibility?.focused_element,
      accessibilityBefore: observed.accessibility?.tree };
    this.observation = null;
    try {
      if (kind === 'key') await this.sky.press_key({ window: observed.window, key: value });
      else if (kind === 'type') await this.sky.type_text({ window: observed.window, text: value });
      else if (kind === 'click') await this.sky.click({ window: observed.window, ...value });
      else throw new Error('Unsupported GUI action');
      const refreshed = await this.observe(); action.focusedAfter = refreshed.accessibility?.focused_element;
      action.accessibilityAfter = refreshed.accessibility?.tree;
      this.actions.push(action); await this.save(); return refreshed;
    } catch (error) {
      action.error = String(error); this.actions.push(action); await this.save();
      throw new Error('Unknown input/refresh outcome; reobserve before retry', { cause: error });
    }
  }
  async verify(name, expected, actual, status = undefined) {
    const entry = { name, conditions: this.config, expected, actual,
      status: status ?? (isDeepStrictEqual(expected, actual) ? 'PASS' : 'FAIL'),
      durationMs: Date.now() - this.started, steps: this.actions.slice() };
    const index = this.results.findIndex(r => r.name === name);
    if (index >= 0) this.results[index] = entry; else this.results.push(entry);
    await this.save(); return entry;
  }
  async verifyCopies(name, source = 'source', destination = 'target') {
    return this.verify(name, await this.manifest(source), await this.manifest(destination));
  }
  async verifyRenameCommitted(caseName, directory, oldName, newName, tab = 0) {
    const state = await this.snapshot();
    const view = state.Tabs[tab];
    const focused = state.Grids.find(grid => grid.IsKeyboardFocusWithin);
    const entries = await fs.readdir(directory);
    return this.verify(caseName, {
      path: directory, oldNamePresent: oldName === newName, newNamePresent: true, visible: true,
      selected: [newName], editing: false, committing: false, focus: 'DataGridCell',
      grid: { Selected: newName, Current: newName, Cell: newName, FocusedRow: newName,
        IsKeyboardFocusWithin: true, Editing: false }
    }, {
      path: view.CurrentPath, oldNamePresent: entries.includes(oldName), newNamePresent: entries.includes(newName),
      visible: view.Rows.includes(newName), selected: view.Selected, editing: state.Renaming,
      committing: state.CommittingRename, focus: state.Focus, grid: focused ?? null
    });
  }
  async verifyRenamedFolderOpened(directory, folder, tab = 0) {
    const state = await this.snapshot();
    return this.verify('rename-enter-open-folder', path.join(directory, folder), state.Tabs[tab].CurrentPath);
  }
  async verifyRenamedFileOpened(directory, file, tab = 0) {
    const state = await this.snapshot();
    return this.verify('rename-enter-open-file', path.join(directory, file), state.Tabs[tab].LastOpenedFile);
  }
  async save() {
    await fs.mkdir(this.root, { recursive: true });
    let state; try { state = await this.snapshot(); } catch { state = null; }
    await fs.writeFile(path.join(this.root, 'results.json'), JSON.stringify({
      id: this.id, configuration: this.config,
      input: '@oai/sky real Windows input to the production ExplorerPage in an isolated GUI host',
      notCovered: 'resident startup, production MainWindow startup/exit and external association success require separate checks',
      results: this.results, actions: this.actions, lastUiState: state
    }, null, 2));
  }
}
