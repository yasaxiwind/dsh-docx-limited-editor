/**
 * dsh-docx-limited-editor — browser half.
 *
 * Registers a document renderer for `.docx` in the right Sidebar's preview tab
 * and its body in the keyed document slot. The body reads and writes through
 * the plugin's own Host actions; the renderer dropdown lets the user fall back
 * to the stock read-only Office preview for layout review.
 *
 * All visible copy goes through the Client locale service under the
 * `docxLimitedEditor` namespace (Chinese and English baselines).
 */
window.__ModuleLoader__.load({
  id: 'dsh-docx-limited-editor',
  factory(require) {
    const React = require('react');
    const h = React.createElement;
    const { useCallback, useEffect, useMemo, useRef, useState } = React;

    const RENDERER_ID = 'dsh-docx-limited-editor';
    const NS = 'docxLimitedEditor';
    const API = '/docx-edit/api';
    const FILE_PREFIX = 'dsh-resource://file/';

    const PAGE_CSS = [
      '.docx-wrapper { background: transparent !important; padding: 8px 0 !important; display: flex; flex-direction: column; align-items: center; gap: 16px; }',
      '.docx-wrapper > section.docx { margin: 0 !important; box-shadow: 0 2px 12px rgba(0,0,0,0.3); }',
      '.docx-wrapper p.dxp-editable { cursor: text; }',
      '.docx-wrapper p.dxp-locked { cursor: default; }',
      '.docx-wrapper p.dxp-editing { outline: 2px solid rgba(64,128,255,0.65); outline-offset: 2px; background: rgba(64,128,255,0.06); }',
      '.docx-wrapper p.dxp-modified { background: rgba(201,138,0,0.18); }',
    ].join('\n');


    const ZH = {
      'renderer.title': 'DOCX 受限编辑',
      'action.refresh': '刷新',
      'action.save': '保存',
      'action.saveAs': '另存为',
      'action.saveCopy': '保存副本',
      'action.cancel': '取消',
      'status.unsaved': '未保存 {count} 处',
      'status.noChanges': '无改动',
      'status.outsideWorkspace': '工作区外',
      'status.reading': '读取中…',
      'status.loading': '正在解析文档…',
      'status.saved': '已保存 {count} 处修改',
      'status.savedAs': '已另存为 {path}（原文档未改动）',
      'status.restored': '已恢复 {count} 处未保存修改',
      'saveAs.hint': '目标路径：相对文档目录，或绝对路径；已存在的文件不会被覆盖',
      'saveAs.suffix': '副本',
      'saveAs.title': '另存为副本',
      'mode.text': '文本',
      'mode.page': '页面',
      'page.loading': '正在渲染页面…',
      'page.error': '页面渲染失败。',
      'error.dialog-unavailable': '无法弹出系统保存对话框，已改为手动输入路径。',
      'error.dialog-timeout': '系统保存对话框超时，已改为手动输入路径。',
      'error.target-exists': '目标文件已存在，请换一个文件名。',
      'error.same-path': '目标路径不能与原文档相同。',
      'error.target-missing': '目标目录不存在。',
      'error.save-busy': '这个文档正在保存，请稍候。',
      'error.dialog-busy': '已有一个保存对话框在等待，请先完成它。',
      'diff.title': '本次保存的改动',
      'footer.editable': '可编辑 {editable} / 共 {total} 段 · 只编辑正文与表格文字，样式、编号、图片、页眉页脚不动',
      'label.paragraph': '段落 {n}',
      'label.cell': '表格 {table} · 第 {row} 行第 {column} 列',
      'empty.text': '（空）',
      'error.address': '无法解析这个文件的地址',
      'error.conflictHint': '（点击“刷新”载入磁盘上的版本）',
      'error.refused': '这次修改无法安全写回，请保留原有标记或先在 Word 中修改。',
      'error.control-character': '文字里不能包含换行、制表符或控制字符，请去掉后再保存。',
      'error.http': '请求失败（HTTP {status}）',
      'error.unknown': '未知文件',
      'reason.tracked-changes': '含修订标记',
      'reason.field': '含域代码',
      'reason.drawing': '含图片或对象',
      'reason.content-control': '含内容控件',
      'reason.hyperlink': '含超链接',
      'reason.inline-mark': '含批注锚点、书签或特殊符号等行内标记',
      'reason.line-break': '含换行或制表符',
      'reason.empty-paragraph': '空段落',
      'reason.merged-cell': '合并单元格',
      'reason.note-reference': '含脚注或尾注引用',
    };

    const EN = {
      'renderer.title': 'DOCX restricted editor',
      'action.refresh': 'Refresh',
      'action.save': 'Save',
      'action.saveAs': 'Save as',
      'action.saveCopy': 'Save copy',
      'action.cancel': 'Cancel',
      'status.unsaved': '{count} unsaved',
      'status.noChanges': 'No changes',
      'status.outsideWorkspace': 'Outside workspace',
      'status.reading': 'Loading…',
      'status.loading': 'Parsing the document…',
      'status.saved': 'Saved {count} change(s)',
      'status.savedAs': 'Saved a copy to {path} (the original is unchanged)',
      'status.restored': 'Restored {count} unsaved change(s)',
      'saveAs.hint': 'Target path: relative to the document folder, or absolute; an existing file is never overwritten',
      'saveAs.suffix': 'copy',
      'saveAs.title': 'Save a copy as',
      'mode.text': 'Text',
      'mode.page': 'Page',
      'page.loading': 'Rendering pages…',
      'page.error': 'The page view could not render this document.',
      'error.dialog-unavailable': 'The system save dialog is unavailable; enter the path manually.',
      'error.dialog-timeout': 'The system save dialog timed out; enter the path manually.',
      'error.target-exists': 'The target file already exists; choose another name.',
      'error.same-path': 'The target must differ from the source document.',
      'error.target-missing': 'The target directory does not exist.',
      'error.save-busy': 'A save is already running for this document.',
      'error.dialog-busy': 'Another save dialog is already open.',
      'diff.title': 'Changes in this save',
      'footer.editable': 'Editable {editable} of {total} blocks · text only; styles, numbering, images, headers and footers are untouched',
      'label.paragraph': 'Paragraph {n}',
      'label.cell': 'Table {table} · row {row}, column {column}',
      'empty.text': '(empty)',
      'error.address': 'Cannot resolve this file address',
      'error.conflictHint': ' (choose Refresh to load the version on disk)',
      'error.refused': 'This edit cannot be written back safely; keep the original marks or change it in Word.',
      'error.control-character': 'Text cannot contain line breaks, tabs or control characters; remove them before saving.',
      'error.http': 'Request failed (HTTP {status})',
      'error.unknown': 'Unknown file',
      'reason.tracked-changes': 'contains tracked changes',
      'reason.field': 'contains a field',
      'reason.drawing': 'contains an image or object',
      'reason.content-control': 'contains a content control',
      'reason.hyperlink': 'contains a hyperlink',
      'reason.inline-mark': 'contains an inline comment anchor, bookmark or special symbol',
      'reason.line-break': 'contains a line break or tab',
      'reason.empty-paragraph': 'empty paragraph',
      'reason.merged-cell': 'merged table cell',
      'reason.note-reference': 'contains a footnote or endnote reference',
    };

    /** Set by `apply`; components read the current locale through it. */
    let locale = null;

    /** Unsaved edits per document address, kept while the panel switches files. */
    const unsavedByKey = new Map();

    /** Re-render once whenever the active locale or the dictionaries change. */
    function useLocaleRevision() {
      const [revision, setRevision] = useState(0);
      useEffect(() => {
        if (!locale) return undefined;
        return locale.subscribe(() => setRevision(value => value + 1));
      }, []);
      return revision;
    }

    function translate(key, params) {
      return locale ? locale.t(key, params) : key;
    }

    /** Read a `dsh-resource://file/session/<id>/<path>` address into its two parts. */
    function parseAddress(address) {
      if (typeof address !== 'string' || !address.startsWith(FILE_PREFIX)) return null;
      const rest = address.slice(FILE_PREFIX.length);
      const scopeEnd = rest.indexOf('/');
      if (scopeEnd < 0 || rest.slice(0, scopeEnd) !== 'session') return null;
      const tail = rest.slice(scopeEnd + 1);
      const idEnd = tail.indexOf('/');
      if (idEnd <= 0) return null;
      try {
        const sessionId = decodeURIComponent(tail.slice(0, idEnd));
        const filePath = tail.slice(idEnd + 1).split('/').map(decodeURIComponent).join('/');
        if (sessionId === '' || filePath === '') return null;
        return { sessionId, path: filePath };
      } catch {
        return null;
      }
    }

    async function callApi(action, payload) {
      const response = await fetch(`${API}/${action}`, {
        method: 'POST',
        headers: { 'content-type': 'application/json' },
        body: JSON.stringify(payload),
        credentials: 'same-origin',
      });
      let data = null;
      try {
        data = await response.json();
      } catch {
        data = null;
      }
      if (!response.ok || data === null || data.ok !== true) {
        const error = (data && data.error) || {};
        const failure = new Error(error.message || translate('error.http', { status: response.status }));
        failure.code = error.code || `http-${response.status}`;
        failure.status = response.status;
        throw failure;
      }
      return data;
    }

    let vendorPromise = null;

    function loadScript(source) {
      return new Promise((resolve, reject) => {
        const script = document.createElement('script');
        script.src = source;
        script.async = true;
        script.onload = () => resolve();
        script.onerror = () => reject(new Error(`cannot load ${source}`));
        document.head.appendChild(script);
      });
    }

    /** Load the page-view libraries once, from this Host plugin's vendor route. */
    function ensureVendor() {
      if (vendorPromise === null) {
        vendorPromise = (async () => {
          if (!window.JSZip) await loadScript(`${API}/vendor/jszip.min.js`);
          if (!window.docx) await loadScript(`${API}/vendor/docx-preview.min.js`);
        })().catch(error => {
          vendorPromise = null;
          throw error;
        });
      }
      return vendorPromise;
    }

    /** Whether a file path is absolute in either Windows or POSIX spelling. */
    function isAbsolutePath(value) {
      return /^[A-Za-z]:[\\/]/u.test(value) || value.startsWith('/');
    }

    function blockLabel(block) {
      if (block.kind === 'cell') {
        return translate('label.cell', {
          table: block.table + 1,
          row: block.row + 1,
          column: block.column + 1,
        });
      }
      return translate('label.paragraph', { n: block.index + 1 });
    }

    function blockTitle(block) {
      const label = blockLabel(block);
      return block.style ? `${label} · ${block.style}` : label;
    }

    function reasonText(reason) {
      if (typeof reason !== 'string' || reason === '') return '';
      const key = `reason.${reason}`;
      const text = translate(key);
      return text === key ? reason : text;
    }

    function localizedError(failure) {
      if (!failure) return '';
      const key = `error.${failure.code}`;
      const text = translate(key);
      return text === key ? failure.message : text;
    }

    /** Suggest a sibling path for Save As: "<name> (copy).docx". */
    function copySuggestion(filePath) {
      const slash = Math.max(filePath.lastIndexOf('/'), filePath.lastIndexOf('\\'));
      const directory = filePath.slice(0, slash + 1);
      const name = filePath.slice(slash + 1);
      const dot = name.toLowerCase().lastIndexOf('.docx');
      const stem = dot > 0 ? name.slice(0, dot) : name;
      const extension = dot > 0 ? name.slice(dot) : '';
      return `${directory}${stem} (${translate('saveAs.suffix')})${extension}`;
    }

    /** The file-name part of the Save As suggestion, for the native dialog. */
    function copySuggestionName(filePath) {
      const suggestion = copySuggestion(filePath);
      const slash = Math.max(suggestion.lastIndexOf('/'), suggestion.lastIndexOf('\\'));
      return suggestion.slice(slash + 1);
    }

    const styles = {
      root: {
        display: 'flex', flexDirection: 'column', height: '100%', minHeight: 0,
        fontSize: 13, color: 'inherit',
      },
      toolbar: {
        display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 8,
        padding: '8px 10px', borderBottom: '1px solid rgba(127,127,127,0.25)', flex: '0 0 auto',
      },
      meta: { display: 'flex', flexDirection: 'column', gap: 2, minWidth: 0 },
      path: {
        display: 'flex', alignItems: 'center', gap: 6, minWidth: 0,
        fontSize: 12, opacity: 0.75,
      },
      pathText: { overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' },
      badge: {
        flex: '0 0 auto', fontSize: 10, lineHeight: 1.4, padding: '0 5px',
        border: '1px solid rgba(127,127,127,0.45)', borderRadius: 4, opacity: 0.85,
      },
      dirty: { fontSize: 11, color: '#c98a00' },
      clean: { fontSize: 11, opacity: 0.55 },
      actions: { display: 'flex', gap: 6, flex: '0 0 auto' },
      button: {
        background: 'transparent', color: 'inherit', border: '1px solid rgba(127,127,127,0.35)',
        borderRadius: 6, padding: '3px 10px', fontSize: 12, cursor: 'pointer',
      },
      primary: {
        background: 'transparent', color: 'inherit', border: '1px solid currentColor',
        borderRadius: 6, padding: '3px 12px', fontSize: 12, fontWeight: 600, cursor: 'pointer',
      },
      error: { padding: '6px 10px', fontSize: 12, color: 'var(--dsw-alias-label-error, #c0392b)', background: 'rgba(192,57,43,0.08)', flex: '0 0 auto' },
      notice: { padding: '6px 10px', fontSize: 12, background: 'rgba(127,127,127,0.12)', flex: '0 0 auto' },
      saveAs: {
        padding: '8px 10px', display: 'flex', flexDirection: 'column', gap: 6,
        borderBottom: '1px solid rgba(127,127,127,0.25)', flex: '0 0 auto',
      },
      saveAsLabel: { fontSize: 11, opacity: 0.6 },
      saveAsRow: { display: 'flex', flexDirection: 'column', gap: 6 },
      saveAsError: { fontSize: 12, color: 'var(--dsw-alias-label-error, #c0392b)' },
      segmented: {
        display: 'flex', border: '1px solid rgba(127,127,127,0.35)', borderRadius: 6,
        overflow: 'hidden', flex: '0 0 auto',
      },
      segment: {
        background: 'transparent', color: 'inherit', border: 0, padding: '3px 10px',
        fontSize: 12, cursor: 'pointer', opacity: 0.7,
      },
      segmentActive: {
        background: 'rgba(127,127,127,0.2)', color: 'inherit', border: 0, padding: '3px 10px',
        fontSize: 12, cursor: 'pointer', fontWeight: 600,
      },
      pageWrap: {
        flex: '1 1 auto', minHeight: 0, overflow: 'auto', padding: '12px 8px',
        background: 'rgba(127,127,127,0.16)', display: 'flex', flexDirection: 'column',
        alignItems: 'stretch', gap: 8,
      },
      pageCanvas: { display: 'flex', justifyContent: 'center', alignItems: 'flex-start' },
      pageNote: { fontSize: 12, opacity: 0.65, padding: '4px 8px' },
      pageError: { fontSize: 12, color: 'var(--dsw-alias-label-error, #c0392b)', padding: '4px 8px', whiteSpace: 'pre-wrap' },
      loading: { padding: 14, opacity: 0.7 },
      list: {
        flex: '1 1 auto', minHeight: 0, overflow: 'auto', padding: '8px 10px',
        display: 'flex', flexDirection: 'column', gap: 10,
      },
      row: { display: 'flex', flexDirection: 'column', gap: 3 },
      rowLabel: { fontSize: 11, opacity: 0.5 },
      rowLabelChanged: { fontSize: 11, color: '#c98a00' },
      input: {
        width: '100%', boxSizing: 'border-box', resize: 'vertical', font: 'inherit', fontSize: 13,
        lineHeight: 1.5, padding: '6px 8px', borderRadius: 6, color: 'inherit',
        border: '1px solid rgba(127,127,127,0.3)', background: 'transparent',
      },
      inputDirty: { borderColor: 'rgba(201,138,0,0.8)', background: 'rgba(201,138,0,0.08)' },
      locked: {
        display: 'flex', flexDirection: 'column', gap: 2, opacity: 0.55,
        borderLeft: '2px solid rgba(127,127,127,0.35)', paddingLeft: 8,
      },
      lockedLabel: { fontSize: 11 },
      lockedText: { whiteSpace: 'pre-wrap', fontSize: 13, lineHeight: 1.5 },
      footer: { padding: '6px 10px', fontSize: 11, opacity: 0.55, borderTop: '1px solid rgba(127,127,127,0.2)', flex: '0 0 auto' },
      diff: { padding: '6px 10px', borderTop: '1px solid rgba(127,127,127,0.2)', flex: '0 0 auto', maxHeight: 180, overflow: 'auto' },
      diffTitle: { fontSize: 11, opacity: 0.6, marginBottom: 4 },
      diffRow: { fontSize: 12, marginBottom: 4 },
      diffLabel: { fontSize: 11, opacity: 0.5 },
      diffBefore: { color: 'var(--dsw-alias-label-error, #c0392b)', textDecoration: 'line-through' },
      diffAfter: { color: '#1e8449' },
    };

    function EditorBody(props) {
      useLocaleRevision();
      const content = props && props.content;
      const target = useMemo(() => parseAddress(props && props.resourceAddress), [props && props.resourceAddress]);
      const outside = target !== null && isAbsolutePath(target.path);
      const revision = content && content.kind === 'renderer' ? content.revision : 0;
      const key = target ? `${target.sessionId}\u0000${target.path}` : '';

      const [doc, setDoc] = useState(null);
      const [edits, setEdits] = useState({});
      const editsRef = useRef({});
      editsRef.current = edits;
      const [error, setError] = useState(null);
      const [notice, setNotice] = useState(null);
      const [saveAs, setSaveAs] = useState(null);
      const [mode, setMode] = useState('text');
      const pageContainerRef = useRef(null);
      const pageEditRef = useRef(null);
      const pageScrollRef = useRef({ key: '', top: 0 });
      const [pageStatus, setPageStatus] = useState({ state: 'idle', error: null });
      const [busy, setBusy] = useState(false);
      const [lastDiff, setLastDiff] = useState(null);

      const contentRef = useRef(content);
      contentRef.current = content;
      const targetRef = useRef(target);
      targetRef.current = target;
      const readSequence = useRef(0);
      const reported = useRef({ revision: -1, ended: false });

      const load = useCallback(async () => {
        const current = targetRef.current;
        const owner = contentRef.current;
        if (!current) {
          setError(new Error(translate('error.address')));
          return;
        }
        const sequence = readSequence.current + 1;
        readSequence.current = sequence;
        setBusy(true);
        setError(null);
        try {
          const result = await callApi('read', { sessionId: current.sessionId, path: current.path });
          if (sequence !== readSequence.current) return;
          setDoc({ version: result.version, blocks: result.blocks, stats: result.stats, layout: result.layout ?? null });
          if (owner && owner.kind === 'renderer' && reported.current.revision !== owner.revision) {
            reported.current = { revision: owner.revision, ended: true };
            owner.loaded(result.version);
          }
        } catch (failure) {
          if (sequence !== readSequence.current) return;
          setError(failure);
          if (owner && owner.kind === 'renderer' && reported.current.revision !== owner.revision) {
            reported.current = { revision: owner.revision, ended: true };
            owner.failed();
          }
        } finally {
          if (sequence === readSequence.current) setBusy(false);
        }
      }, []);

      useEffect(() => {
        const cached = unsavedByKey.get(key);
        if (cached === undefined) {
          setEdits({});
          setNotice(null);
        } else {
          setEdits({ ...cached });
          setNotice(translate('status.restored', { count: Object.keys(cached).length }));
        }
        setLastDiff(null);
      }, [key]);

      useEffect(() => () => {
        if (key === '') return;
        const pending = editsRef.current;
        if (Object.keys(pending).length > 0) unsavedByKey.set(key, pending);
        else unsavedByKey.delete(key);
      }, [key]);

      useEffect(() => {
        let cancelled = false;
        void (async () => {
          if (cancelled) return;
          await load();
        })();
        return () => { cancelled = true; };
        // key + revision identify a fresh document read
      }, [key, revision, load]);

      const dirty = useMemo(() => {
        if (!doc) return [];
        const list = [];
        for (const block of doc.blocks) {
          if (!block.editable) continue;
          const value = Object.prototype.hasOwnProperty.call(edits, block.id) ? edits[block.id] : block.text;
          if (value !== block.text) list.push({ id: block.id, text: value });
        }
        return list;
      }, [doc, edits]);

      const collectDirty = useCallback(() => {
        if (!doc) return [];
        const current = editsRef.current;
        const list = [];
        for (const block of doc.blocks) {
          if (!block.editable) continue;
          const value = Object.prototype.hasOwnProperty.call(current, block.id) ? current[block.id] : block.text;
          if (value !== block.text) list.push({ id: block.id, text: value });
        }
        return list;
      }, [doc]);

      const save = useCallback(async () => {
        const pending = collectDirty();
        if (!doc || pending.length === 0) return;
        const current = targetRef.current;
        if (!current) return;
        setBusy(true);
        setError(null);
        setNotice(null);
        try {
          const result = await callApi('save', {
            sessionId: current.sessionId,
            path: current.path,
            expectedVersion: doc.version,
            edits: pending.map(item => ({ id: item.id, text: item.text })),
          });
          const sent = pending.map(item => ({ id: item.id, text: item.text }));
          const sentText = new Map(sent.map(item => [item.id, item.text]));
          const applied = new Set(Array.isArray(result.applied) ? result.applied : sent.map(item => item.id));
          setDoc(previous => previous === null ? previous : {
            version: result.version,
            stats: previous.stats,
            blocks: previous.blocks.map(block => (applied.has(block.id) && sentText.has(block.id)
              ? { ...block, text: sentText.get(block.id) }
              : block)),
          });
          // Only the edits that were actually sent and still match can be cleared;
          // text typed while the save was in flight stays dirty.
          setEdits(previous => {
            const next = { ...previous };
            for (const item of sent) {
              if (applied.has(item.id) && next[item.id] === item.text) delete next[item.id];
            }
            return next;
          });
          unsavedByKey.delete(key);
          setLastDiff(Array.isArray(result.changed) ? result.changed : []);
          setNotice(translate('status.saved', { count: result.applied.length }));
          void load();
        } catch (failure) {
          setError(failure);
        } finally {
          setBusy(false);
        }
      }, [doc, key, collectDirty]);

      useEffect(() => {
        const onKeyDown = event => {
          if (!(event.ctrlKey || event.metaKey) || event.key.toLowerCase() !== 's') return;
          event.preventDefault();
          if (!busy) void save();
        };
        window.addEventListener('keydown', onKeyDown);
        return () => window.removeEventListener('keydown', onKeyDown);
      }, [busy, save]);

      const pickSavePath = useCallback(async () => {
        if (!doc || !target) return;
        setBusy(true);
        setError(null);
        setNotice(null);
        try {
          const picked = await callApi('pick-save-path', {
            sessionId: target.sessionId,
            path: target.path,
            suggestedName: copySuggestionName(target.path),
            title: translate('saveAs.title'),
          });
          if (picked.canceled) return;
          const result = await callApi('save-as', {
            sessionId: target.sessionId,
            path: target.path,
            targetPath: picked.targetPath,
            overwrite: true,
            expectedVersion: doc.version,
            edits: dirty.map(item => ({ id: item.id, text: item.text })),
          });
          setSaveAs(null);
          setNotice(translate('status.savedAs', { path: result.target }));
        } catch (failure) {
          if (failure.code === 'dialog-unavailable' || failure.code === 'dialog-timeout') {
            setSaveAs({ path: copySuggestion(target.path), error: null });
          }
          setError(failure);
        } finally {
          setBusy(false);
        }
      }, [doc, dirty, target]);

      const submitSaveAs = useCallback(async () => {
        if (!doc || !target || saveAs === null) return;
        const wanted = saveAs.path.trim();
        if (wanted === '') return;
        setBusy(true);
        setSaveAs(current => (current === null ? current : { ...current, error: null }));
        try {
          const result = await callApi('save-as', {
            sessionId: target.sessionId,
            path: target.path,
            targetPath: wanted,
            expectedVersion: doc.version,
            edits: dirty.map(item => ({ id: item.id, text: item.text })),
          });
          setNotice(translate('status.savedAs', { path: result.target }));
          setSaveAs(null);
        } catch (failure) {
          setSaveAs(current => (current === null ? current : { ...current, error: failure }));
        } finally {
          setBusy(false);
        }
      }, [doc, dirty, saveAs, target]);

      const labelById = useMemo(() => {
        const map = new Map();
        if (doc) for (const block of doc.blocks) map.set(block.id, blockTitle(block));
        return map;
      }, [doc]);

      const blockNodes = [];
      if (doc) {
        for (const block of doc.blocks) {
          if (!block.editable) {
            blockNodes.push(h('div', { key: block.id, style: styles.locked },
              h('div', { style: styles.lockedLabel },
                `${blockTitle(block)}${block.reason ? ` · ${reasonText(block.reason)}` : ''}`),
              h('div', { style: styles.lockedText },
                block.text === '' ? translate('empty.text') : block.text)));
            continue;
          }
          const value = Object.prototype.hasOwnProperty.call(edits, block.id) ? edits[block.id] : block.text;
          const changed = value !== block.text;
          blockNodes.push(h('div', { key: block.id, style: styles.row },
            h('div', { style: changed ? styles.rowLabelChanged : styles.rowLabel }, blockTitle(block)),
            h('textarea', {
              value,
              rows: Math.min(8, Math.max(1, Math.ceil(value.length / 42))),
              style: changed ? { ...styles.input, ...styles.inputDirty } : styles.input,
              spellCheck: false,
              'aria-label': blockTitle(block),
              onKeyDown: event => {
                // A paragraph is one line of text; a newline would be rejected
                // by the Host, so keep it out of the textarea in the first place.
                if (event.key === 'Enter') event.preventDefault();
              },
              onChange: event => {
                const text = event.target.value.replace(/[\u0000-\u001f\u007f]/gu, ' ');
                setEdits(previous => ({ ...previous, [block.id]: text }));
                setNotice(null);
              },
            })));
        }
      }

      const pageSequence = useMemo(() => {
        if (!doc || !doc.layout) return [];
        const sequence = [];
        for (const item of doc.layout.items) {
          if (item.kind === 'paragraph') {
            sequence.push({ id: item.id, text: item.text, reason: item.reason });
            continue;
          }
          if (item.kind !== 'table') continue;
          for (const row of item.rows) {
            for (const cell of row.cells) {
              for (const paragraph of cell.paragraphs) {
                sequence.push({ id: paragraph.id, text: paragraph.text, reason: paragraph.reason });
              }
            }
          }
        }
        return sequence;
      }, [doc]);

      const loadBytes = useCallback(async (sessionId, filePath) => {
        const response = await fetch(`${API}/bytes`, {
          method: 'POST',
          headers: { 'content-type': 'application/json' },
          body: JSON.stringify({ sessionId, path: filePath }),
          credentials: 'same-origin',
        });
        if (!response.ok) {
          let data = null;
          try {
            data = await response.json();
          } catch {
            data = null;
          }
          const failure = new Error((data && data.error && data.error.message) || translate('error.http', { status: response.status }));
          failure.code = (data && data.error && data.error.code) || `http-${response.status}`;
          throw failure;
        }
        return response.arrayBuffer();
      }, []);

      useEffect(() => {
        if (mode !== 'page' || !doc || !target) return undefined;
        const container = pageContainerRef.current;
        if (!container) return undefined;
        const scrollHost = container.parentElement ?? container;
        let cancelled = false;
        let observer = null;

        const applyEdit = (id, text) => {
          const next = { ...editsRef.current };
          if (text === undefined) delete next[id];
          else next[id] = text;
          editsRef.current = next;
          setEdits(next);
        };

        const setTextPreservingFormatting = (node, text) => {
          if ((node.textContent || '') === text) return;
          const textNodes = [];
          const walker = document.createTreeWalker(node, NodeFilter.SHOW_TEXT);
          let current = walker.nextNode();
          while (current !== null) {
            textNodes.push(current);
            current = walker.nextNode();
          }
          if (text === '' || textNodes.length === 0) {
            node.textContent = text;
            return;
          }
          const oldText = textNodes.map(item => item.nodeValue || '').join('');
          if (oldText === text) return;
          let prefix = 0;
          while (prefix < oldText.length && prefix < text.length && oldText[prefix] === text[prefix]) prefix += 1;
          let suffix = 0;
          while (suffix < oldText.length - prefix && suffix < text.length - prefix
            && oldText[oldText.length - 1 - suffix] === text[text.length - 1 - suffix]) suffix += 1;
          const oldEnd = oldText.length - suffix;
          const inserted = text.slice(prefix, text.length - suffix);
          const locate = target => {
            let offset = 0;
            for (const textNode of textNodes) {
              const length = (textNode.nodeValue || '').length;
              if (target <= offset + length) return { node: textNode, offset: target - offset };
              offset += length;
            }
            const last = textNodes[textNodes.length - 1];
            return { node: last, offset: (last.nodeValue || '').length };
          };
          const start = locate(prefix);
          const end = locate(oldEnd);
          const range = document.createRange();
          range.setStart(start.node, start.offset);
          range.setEnd(end.node, end.offset);
          range.deleteContents();
          if (inserted !== '') range.insertNode(document.createTextNode(inserted));
        };

        const endEdit = commit => {
          const active = pageEditRef.current;
          if (active === null) return;
          pageEditRef.current = null;
          active.cleanup();
          const node = active.node;
          node.removeAttribute('contenteditable');
          node.classList.remove('dxp-editing');
          if (!commit) {
            node.innerHTML = active.baseHTML;
            applyEdit(active.id, active.previous);
            return;
          }
          const text = (node.innerText || '').replace(/\r/g, '');
          if (text === active.blockText) {
            node.classList.remove('dxp-modified');
            applyEdit(active.id, undefined);
            return;
          }
          node.classList.add('dxp-modified');
          applyEdit(active.id, text);
        };

        const beginEdit = (node, item, event) => {
          if (pageEditRef.current !== null) {
            if (pageEditRef.current.node === node) return;
            endEdit(true);
          }
          if (node.getAttribute('contenteditable') === 'true') return;
          const current = editsRef.current;
          const previous = Object.prototype.hasOwnProperty.call(current, item.id) ? current[item.id] : undefined;
          if (previous !== undefined) setTextPreservingFormatting(node, previous);
          const baseHTML = node.innerHTML;
          node.setAttribute('contenteditable', 'true');
          node.classList.add('dxp-editing');
          node.focus();
          let range = null;
          if (event && typeof document.caretRangeFromPoint === 'function') {
            const point = document.caretRangeFromPoint(event.clientX, event.clientY);
            if (point !== null && node.contains(point.startContainer)) range = point;
          }
          if (range === null) {
            range = document.createRange();
            range.selectNodeContents(node);
            range.collapse(false);
          }
          const selection = window.getSelection();
          if (selection !== null) {
            selection.removeAllRanges();
            selection.addRange(range);
          }
          const onInput = () => {
            const value = (node.innerText || '').replace(/\r/g, '');
            applyEdit(item.id, value === item.text ? undefined : value);
            node.classList.toggle('dxp-modified', value !== item.text);
          };
          const onKeyDown = event => {
            if (event.key === 'Enter' && !event.isComposing) {
              event.preventDefault();
              node.blur();
            }
            if (event.key === 'Escape') {
              event.preventDefault();
              endEdit(false);
            }
          };
          const onBlur = () => { endEdit(true); };
          node.addEventListener('input', onInput);
          node.addEventListener('keydown', onKeyDown);
          node.addEventListener('blur', onBlur, { once: true });
          pageEditRef.current = {
            node,
            id: item.id,
            blockText: item.text,
            baseHTML,
            previous,
            cleanup: () => {
              node.removeEventListener('input', onInput);
              node.removeEventListener('keydown', onKeyDown);
              node.removeEventListener('blur', onBlur);
            },
          };
        };

        const normalize = value => value.replace(/\s+/g, ' ').trim();

        const decorate = () => {
          const bodyParagraphs = container.querySelectorAll('.docx-wrapper section.docx article p');
          const nodes = bodyParagraphs.length > 0
            ? Array.from(bodyParagraphs)
            : Array.from(container.querySelectorAll('.docx-wrapper p'));
          const pairs = [];
          if (nodes.length === pageSequence.length) {
            nodes.forEach((node, index) => pairs.push([node, pageSequence[index]]));
          } else {
            let cursor = 0;
            for (const node of nodes) {
              const text = normalize(node.textContent || '');
              if (text === '') continue;
              const index = pageSequence.findIndex((item, position) => position >= cursor && normalize(item.text) === text);
              if (index >= 0) {
                pairs.push([node, pageSequence[index]]);
                cursor = index + 1;
              }
            }
          }
          const current = editsRef.current;
          for (const [node, item] of pairs) {
            node.dataset.docxBlockId = item.id;
            if (Object.prototype.hasOwnProperty.call(current, item.id)) {
              setTextPreservingFormatting(node, current[item.id]);
              node.classList.add('dxp-modified');
            }
            if (item.reason !== null) {
              node.classList.add('dxp-locked');
              node.title = reasonText(item.reason);
              node.addEventListener('click', event => {
                event.stopPropagation();
                setNotice(reasonText(item.reason));
              });
              continue;
            }
            node.classList.add('dxp-editable');
            node.addEventListener('click', event => beginEdit(node, item, event));
          }
        };

        const splitPages = () => {
          const wrapper = container.querySelector('.docx-wrapper');
          if (wrapper === null) return;
          wrapper.style.zoom = '1';
          const lengthToPx = value => {
            const match = /^\s*([\d.]+)\s*(pt|px)?\s*$/u.exec(value || '');
            if (match === null) return 0;
            const number = Number(match[1]);
            return match[2] === 'pt' ? (number * 4) / 3 : number;
          };
          const sections = Array.from(wrapper.querySelectorAll('section.docx'));
          for (const section of sections) {
            const article = section.querySelector(':scope > article');
            if (article === null) continue;
            const children = Array.from(article.children);
            if (children.length === 0) continue;
            const style = getComputedStyle(section);
            const paddingTop = parseFloat(style.paddingTop) || 0;
            const paddingBottom = parseFloat(style.paddingBottom) || 0;
            const pageHeight = lengthToPx(section.style.minHeight) || ((792 * 4) / 3);
            const articleStyle = getComputedStyle(article);
            const marginTop = parseFloat(articleStyle.marginTop) || 0;
            const marginBottom = parseFloat(articleStyle.marginBottom) || 0;
            const available = pageHeight - paddingTop - paddingBottom - marginTop - marginBottom;
            if (available <= 0) continue;
            const articleRect = article.getBoundingClientRect();
            const tops = children.map(child => child.getBoundingClientRect().top - articleRect.top);
            const heights = children.map((child, index) => {
              const next = index + 1 < children.length ? tops[index + 1] : articleRect.height;
              return Math.max(1, next - tops[index]);
            });
            const chunks = [];
            let current = [];
            let used = 0;
            children.forEach((child, index) => {
              const height = heights[index];
              if (current.length > 0 && used + height > available) {
                chunks.push({ children: current, height: used });
                current = [];
                used = 0;
              }
              current.push(child);
              used += height;
            });
            if (current.length > 0) chunks.push({ children: current, height: used });
            if (chunks.length <= 1) continue;
            const parent = section.parentElement;
            for (const chunk of chunks) {
              // A single block taller than the page makes this sheet grow instead
              // of being clipped; splitting a paragraph or a table row is out of
              // scope, so the page is allowed to be taller than the paper.
              const boxHeight = Math.max(
                pageHeight,
                chunk.height + paddingTop + paddingBottom + marginTop + marginBottom,
              );
              const clone = section.cloneNode(false);
              clone.style.height = `${boxHeight}px`;
              clone.style.minHeight = `${boxHeight}px`;
              clone.style.overflow = 'hidden';
              // Keep the header/footer (and any other non-article children) on
              // every page; only the body article is split.
              for (const child of Array.from(section.children)) {
                if (child === article) {
                  const clonedArticle = article.cloneNode(false);
                  for (const chunkChild of chunk.children) clonedArticle.appendChild(chunkChild);
                  clone.appendChild(clonedArticle);
                } else {
                  clone.appendChild(child.cloneNode(true));
                }
              }
              parent.insertBefore(clone, section);
            }
            parent.removeChild(section);
          }
        };

        setPageStatus({ state: 'loading', error: null });
        void (async () => {
          try {
            await ensureVendor();
            if (cancelled) return;
            const buffer = await loadBytes(target.sessionId, target.path);
            if (cancelled) return;
            container.innerHTML = '';
            await window.docx.renderAsync(buffer, container, undefined, {
              className: 'docx',
              inWrapper: true,
              breakPages: true,
              ignoreWidth: false,
              ignoreHeight: false,
              renderHeaders: true,
              renderFooters: true,
              renderFootnotes: true,
              renderEndnotes: true,
              useBase64URL: true,
            });
            if (cancelled) {
              container.innerHTML = '';
              return;
            }
            splitPages();
            decorate();
            let lastWidth = -1;
            const fit = () => {
              const wrapper = container.querySelector('.docx-wrapper');
              const section = container.querySelector('section.docx');
              if (wrapper === null || section === null) return;
              const available = container.clientWidth - 16;
              if (available <= 0) return;
              const declared = section.style.width || '';
              const value = parseFloat(declared);
              const width = Number.isFinite(value) && value > 0
                ? (declared.endsWith('pt') ? (value * 4) / 3 : value)
                : section.getBoundingClientRect().width;
              if (width <= 0) return;
              wrapper.style.zoom = String(Math.min(1, available / width));
            };
            fit();
            lastWidth = container.clientWidth;
            observer = new ResizeObserver(() => {
              if (container.clientWidth === lastWidth) return;
              lastWidth = container.clientWidth;
              fit();
            });
            observer.observe(container);
            setPageStatus({ state: 'ready', error: null });
          } catch (failure) {
            if (!cancelled) setPageStatus({ state: 'error', error: failure });
          }
        })();

        return () => {
          cancelled = true;
          if (observer !== null) observer.disconnect();
          if (pageEditRef.current !== null) endEdit(true);
          pageScrollRef.current = { key, top: scrollHost.scrollTop };
          container.innerHTML = '';
        };
      }, [mode, doc, target, pageSequence, loadBytes]);

      // Restore the reading position once the "rendering" notice is gone; the
      // notice is part of the scroll content, so restoring while it is shown
      // leaves the page shifted by its height.
      useEffect(() => {
        if (mode !== 'page' || pageStatus.state !== 'ready') return;
        const container = pageContainerRef.current;
        const scrollHost = container ? container.parentElement : null;
        if (scrollHost !== null && pageScrollRef.current.key === key) {
          scrollHost.scrollTop = pageScrollRef.current.top;
        }
      }, [mode, pageStatus.state, key]);

      const pagePane = mode === 'page'
        ? h('div', { style: styles.pageWrap },
          pageStatus.state === 'loading' ? h('div', { style: styles.pageNote }, translate('page.loading')) : null,
          pageStatus.state === 'error'
            ? h('div', { style: styles.pageError }, localizedError(pageStatus.error))
            : null,
          h('div', { ref: pageContainerRef, style: styles.pageCanvas }))
        : null;

      const diffNodes = (lastDiff || []).map(item => h('div', { key: item.id, style: styles.diffRow },
        h('div', { style: styles.diffLabel }, labelById.get(item.id) || item.id),
        h('div', { style: styles.diffBefore }, item.before === '' ? translate('empty.text') : item.before),
        h('div', { style: styles.diffAfter }, item.after === '' ? translate('empty.text') : item.after)));

      const conflictHint = error && error.code === 'conflict' ? translate('error.conflictHint') : '';

      return h('div', { style: styles.root },
        h('style', { key: 'page-css' }, PAGE_CSS),
        h('div', { style: styles.toolbar },
          h('div', { style: styles.meta },
            h('div', { style: styles.path },
              outside ? h('span', { style: styles.badge }, translate('status.outsideWorkspace')) : null,
              h('span', { style: styles.pathText }, target ? target.path : translate('error.unknown'))),
            h('div', { style: dirty.length > 0 ? styles.dirty : styles.clean },
              dirty.length > 0
                ? translate('status.unsaved', { count: dirty.length })
                : (doc ? translate('status.noChanges') : translate('status.reading')))),
          h('div', { style: styles.actions },
            h('div', { style: styles.segmented },
              h('button', {
                type: 'button',
                style: mode === 'text' ? styles.segmentActive : styles.segment,
                onClick: () => setMode('text'),
              }, translate('mode.text')),
              h('button', {
                type: 'button',
                style: mode === 'page' ? styles.segmentActive : styles.segment,
                onClick: () => setMode('page'),
              }, translate('mode.page'))),
            h('button', { type: 'button', style: styles.button, disabled: busy, onClick: () => { void load(); } },
              translate('action.refresh')),
            h('button', { type: 'button', style: styles.button, disabled: busy || !doc, onClick: () => { void pickSavePath(); } },
              translate('action.saveAs')),
            h('button', { type: 'button', style: styles.primary, disabled: busy || dirty.length === 0, onClick: () => { void save(); } },
              translate('action.save')))),
        error ? h('div', { style: styles.error }, `${localizedError(error)}${conflictHint}`) : null,
        notice ? h('div', { style: styles.notice }, notice) : null,
        saveAs ? h('div', { style: styles.saveAs },
          h('div', { style: styles.saveAsLabel }, translate('saveAs.hint')),
          h('div', { style: styles.saveAsRow },
            h('input', {
              type: 'text',
              style: styles.input,
              value: saveAs.path,
              spellCheck: false,
              onChange: event => setSaveAs(current => (current === null ? current : { ...current, path: event.target.value })),
              onKeyDown: event => {
                if (event.key === 'Enter') {
                  event.preventDefault();
                  void submitSaveAs();
                }
                if (event.key === 'Escape') setSaveAs(null);
              },
            }),
            h('div', { style: styles.actions },
              h('button', { type: 'button', style: styles.button, onClick: () => setSaveAs(null) },
                translate('action.cancel')),
              h('button', {
                type: 'button',
                style: styles.primary,
                disabled: busy || saveAs.path.trim() === '',
                onClick: () => { void submitSaveAs(); },
              }, translate('action.saveCopy')))),
          saveAs.error ? h('div', { style: styles.saveAsError }, localizedError(saveAs.error)) : null) : null,
        busy && !doc ? h('div', { style: styles.loading }, translate('status.loading')) : null,
        doc && mode === 'page' ? pagePane : (doc ? h('div', { style: styles.list }, blockNodes) : null),
        lastDiff && lastDiff.length > 0 ? h('div', { style: styles.diff },
          h('div', { style: styles.diffTitle }, translate('diff.title')),
          diffNodes) : null,
        doc ? h('div', { style: styles.footer },
          translate('footer.editable', { editable: doc.stats.editable, total: doc.stats.total })) : null);
    }

    return {
      inject: ['slots', 'documentPreviews', 'locale'],
      apply(ctx) {
        ctx.effect(() => ctx.locale.register(NS, { zh: ZH, en: EN }), 'docx-limited-editor: dictionaries');
        locale = {
          t: ctx.locale.bind(NS),
          subscribe: callback => ctx.locale.subscribe(callback),
          getSnapshot: () => ctx.locale.getSnapshot(),
        };
        ctx.effect(() => ctx.documentPreviews.register({
          id: RENDERER_ID,
          extensions: ['docx'],
          binaryExtensions: ['docx'],
          priority: 'extension',
          title: () => translate('renderer.title'),
          loading: 'renderer',
        }), 'docx-limited-editor: renderer');
        ctx.effect(() => ctx.slots.inject('sidebar.right.tab.document', () => ctx.slots.register({
          name: 'sidebar.right.tab.document',
          key: RENDERER_ID,
        }, EditorBody)), 'docx-limited-editor: body');
      },
    };
  },
});
