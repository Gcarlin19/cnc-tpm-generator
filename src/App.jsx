import { useMemo, useRef, useState } from 'react';
import * as pdfjsLib from 'pdfjs-dist';
import { Activity, AlertCircle, ArrowDownToLine, Check, ChevronDown, CircleHelp, ClipboardCheck, Clock3, FileText, Filter, Gauge, HardHat, LoaderCircle, Pencil, Plus, Search, ShieldCheck, Sparkles, Trash2, Upload, Wrench, X } from 'lucide-react';
import * as XLSX from 'xlsx';
import { extractMaintenanceTasks, FREQUENCIES } from './maintenanceExtraction.js';

pdfjsLib.GlobalWorkerOptions.workerSrc = new URL('pdfjs-dist/build/pdf.worker.min.mjs', import.meta.url).toString();

const initialTasks = [
  { id: 1, task: 'Check machine for coolant leaks and inspect hoses', frequency: 'Daily', area: 'Coolant system', source: 'Operator manual', status: 'Ready' },
  { id: 2, task: 'Clean work area, machine enclosure and chip tray', frequency: 'Daily', area: 'Machine exterior', source: 'Operator manual', status: 'Ready' },
  { id: 3, task: 'Verify lubrication levels and top up as required', frequency: 'Weekly', area: 'Lubrication', source: 'Operator manual', status: 'Ready' },
  { id: 4, task: 'Inspect tool holders for wear, damage and cleanliness', frequency: 'Weekly', area: 'Spindle & tooling', source: 'Operator manual', status: 'Ready' },
  { id: 5, task: 'Clean and inspect air filter element', frequency: 'Monthly', area: 'Pneumatic system', source: 'Operator manual', status: 'Ready' },
  { id: 6, task: 'Check belt tension and inspect drive belts for wear', frequency: 'Quarterly', area: 'Drive system', source: 'Operator manual', status: 'Review' },
  { id: 7, task: 'Inspect electrical cabinet filters and clean cooling fan', frequency: '6 Monthly', area: 'Electrical cabinet', source: 'Operator manual', status: 'Review' },
  { id: 8, task: 'Inspect machine geometry and verify axis alignment', frequency: 'Annual', area: 'Precision & alignment', source: 'Operator manual', status: 'Review' },
];

const frequencyColors = { Daily: 'blue', Weekly: 'teal', '2 Weekly': 'teal', Monthly: 'violet', Quarterly: 'amber', '4 Monthly': 'amber', '6 Monthly': 'orange', Annual: 'rose', '2 Yearly': 'rose', '3 Yearly': 'rose', '5 Yearly': 'rose', 'Runtime Based': 'blue' };

async function getExtractedTextPreview(pdf) {
  const pages = [];
  for (let pageNumber = 1; pageNumber <= pdf.numPages; pageNumber += 1) {
    const page = await pdf.getPage(pageNumber);
    const content = await page.getTextContent();
    const pageText = content.items
      .filter((item) => typeof item.str === 'string' && item.str.trim())
      .map((item) => item.str.trim())
      .join(' ');
    pages.push(pageText);
    if (pages.join('\n').length >= 10000) break;
  }
  return pages.join('\n').slice(0, 10000);
}

async function getPagePreviews(pdf) {
  const previews = [];
  for (let pageNumber = 1; pageNumber <= pdf.numPages; pageNumber += 1) {
    const page = await pdf.getPage(pageNumber);
    const content = await page.getTextContent();
    const text = content.items
      .filter((item) => typeof item.str === 'string' && item.str.trim())
      .map((item) => item.str.trim())
      .join(' ')
      .replace(/\s+/g, ' ')
      .trim();
    previews.push({ pageNumber, text: text.slice(0, 500) });
  }
  return previews;
}

function App() {
  const [tasks, setTasks] = useState(initialTasks);
  const [activeFrequency, setActiveFrequency] = useState('All tasks');
  const [query, setQuery] = useState('');
  const [fileName, setFileName] = useState('');
  const [isDragging, setIsDragging] = useState(false);
  const [processing, setProcessing] = useState(false);
  const [notice, setNotice] = useState('');
  const [editingId, setEditingId] = useState(null);
  const [draft, setDraft] = useState({});
  const [extractedText, setExtractedText] = useState('');
  const [showExtractedText, setShowExtractedText] = useState(false);
  const [pagePreviews, setPagePreviews] = useState([]);
  const inputRef = useRef(null);

  const counts = useMemo(() => Object.fromEntries(FREQUENCIES.map((frequency) => [frequency, tasks.filter((task) => task.frequency === frequency).length])), [tasks]);
  const filteredTasks = useMemo(() => tasks.filter((task) => (activeFrequency === 'All tasks' || task.frequency === activeFrequency) && `${task.task} ${task.area} ${task.frequency}`.toLowerCase().includes(query.toLowerCase())), [tasks, activeFrequency, query]);
  const readyCount = tasks.filter((task) => task.status === 'Ready').length;

  async function processPdf(file) {
    if (!file) return;
    if (file.type !== 'application/pdf' && !file.name.toLowerCase().endsWith('.pdf')) {
      setNotice('Please select a PDF machine manual.');
      return;
    }
    setProcessing(true);
    setNotice('');
    setFileName(file.name);
    setExtractedText('');
    setShowExtractedText(false);
    setPagePreviews([]);
    try {
      const pdf = await pdfjsLib.getDocument({ data: await file.arrayBuffer() }).promise;
      try {
        setExtractedText(await getExtractedTextPreview(pdf));
      } catch (previewError) {
        console.warn('Could not generate the extracted-text preview.', previewError);
        setExtractedText('Text preview is unavailable for this PDF.');
      }
      try {
        setPagePreviews(await getPagePreviews(pdf));
      } catch (pagePreviewError) {
        console.warn('Could not generate page previews.', pagePreviewError);
      }
      // Debug previews are collected separately; maintenance task extraction remains unchanged.
      const extracted = await extractMaintenanceTasks(pdf, file.name);
      const now = Date.now();
      const imported = extracted.map((task, index) => ({ ...task, id: now + index }));
      if (imported.length) {
        setTasks((current) => [...imported, ...current.filter((task) => task.source !== 'Operator manual')]);
        setActiveFrequency('All tasks');
        setNotice(`Found ${imported.length} maintenance ${imported.length === 1 ? 'task' : 'tasks'} across ${new Set(imported.map((task) => task.frequency)).size} frequency categories. Verify all extracted tasks against the manual.`);
      } else {
        setNotice('No frequency-labelled maintenance tasks were found. Scanned/image-only PDFs need OCR; you can also add tasks manually.');
      }
    } catch (error) {
      console.error(error);
      setNotice('Could not read this PDF. It may be encrypted, damaged, or image-only. Try a searchable PDF or add tasks manually.');
    } finally {
      setProcessing(false);
      if (inputRef.current) inputRef.current.value = '';
    }
  }

  function addTask() {
    const id = Date.now();
    const frequency = activeFrequency === 'All tasks' ? 'Daily' : activeFrequency;
    setTasks((current) => [{ id, task: 'New maintenance task', frequency, area: 'General inspection', source: fileName || 'Manual entry', status: 'Review' }, ...current]);
    setEditingId(id);
    setDraft({ task: 'New maintenance task', frequency, area: 'General inspection', status: 'Review' });
  }
  function startEdit(task) { setEditingId(task.id); setDraft({ ...task }); }
  function saveEdit(id) { setTasks((current) => current.map((task) => task.id === id ? { ...task, ...draft } : task)); setEditingId(null); }
  function exportRows() { return tasks.map(({ task, frequency, area, source, status }) => ({ 'Maintenance task': task, Frequency: frequency, 'Machine area': area, 'Source manual': source, 'Review status': status })); }
  function download(blob, name) { const url = URL.createObjectURL(blob); const anchor = document.createElement('a'); anchor.href = url; anchor.download = name; anchor.click(); URL.revokeObjectURL(url); }
  function exportCsv() {
    const rows = exportRows();
    const columns = Object.keys(rows[0] || { 'Maintenance task': '', Frequency: '', 'Machine area': '', 'Source manual': '', 'Review status': '' });
    const csv = [columns, ...rows.map((row) => columns.map((column) => row[column]))].map((row) => row.map((value) => `"${String(value ?? '').replaceAll('"', '""')}"`).join(',')).join('\r\n');
    download(new Blob(['\ufeff', csv], { type: 'text/csv;charset=utf-8' }), 'cnc-tpm-schedule.csv');
  }
  function exportExcel() {
    const workbook = XLSX.utils.book_new();
    const rows = exportRows();
    const allSheet = XLSX.utils.json_to_sheet(rows);
    allSheet['!cols'] = [{ wch: 58 }, { wch: 18 }, { wch: 26 }, { wch: 32 }, { wch: 16 }];
    XLSX.utils.book_append_sheet(workbook, allSheet, 'All TPM Tasks');
    for (const frequency of FREQUENCIES) {
      const sheet = XLSX.utils.json_to_sheet(rows.filter((row) => row.Frequency === frequency));
      sheet['!cols'] = allSheet['!cols'];
      XLSX.utils.book_append_sheet(workbook, sheet, frequency.slice(0, 31));
    }
    XLSX.writeFile(workbook, 'cnc-tpm-schedule.xlsx');
  }

  return <div className="app-shell">
    <aside className="sidebar">
      <div className="brand"><div className="brand-mark"><Activity size={21} strokeWidth={2.5} /></div><div><span className="brand-name">FORGE<span className="brand-tpm">TPM</span></span><span className="brand-sub">MAINTENANCE SYSTEMS</span></div></div>
      <div className="sidebar-rule" />
      <div className="nav-label">WORKSPACE</div>
      <button className="nav-item active"><ClipboardCheck size={17} /> Maintenance plan <span className="nav-count">{tasks.length}</span></button>
      <div className="sidebar-bottom"><div className="plant-card"><div className="plant-icon"><Gauge size={17} /></div><div><div className="plant-title">Plant workspace</div><div className="plant-caption">CNC production line</div></div><ChevronDown size={14} className="plant-chevron" /></div><div className="profile"><div className="avatar">OP</div><div className="profile-text"><b>Operations team</b><span>Maintenance planner</span></div><CircleHelp size={17} className="help-icon" /></div></div>
    </aside>
    <main className="main-content">
      <header className="topbar"><div className="breadcrumbs">Workspace <span>/</span> <b>TPM generator</b></div><div className="topbar-right"><span className="live-dot" /> <span className="saved-label">All changes saved</span><div className="topbar-divider" /><button className="icon-button" aria-label="Help"><CircleHelp size={18} /></button><div className="avatar top-avatar">OP</div></div></header>
      <div className="page-wrap">
        <section className="page-heading"><div><div className="eyebrow"><span className="eyebrow-line" /> PREVENTIVE MAINTENANCE</div><h1>CNC TPM Generator</h1><p className="page-description">Build a reliable maintenance rhythm from your machine manual.</p></div><div className="heading-actions"><button className="button button-secondary" onClick={exportCsv}><ArrowDownToLine size={16} /> Export CSV</button><button className="button button-primary" onClick={exportExcel}><ArrowDownToLine size={16} /> Export to Excel</button></div></section>
        <section className={`upload-card ${isDragging ? 'dragging' : ''}`} onDragOver={(event) => { event.preventDefault(); setIsDragging(true); }} onDragLeave={() => setIsDragging(false)} onDrop={(event) => { event.preventDefault(); setIsDragging(false); processPdf(event.dataTransfer.files[0]); }}>
          <div className="upload-icon"><FileText size={21} /></div><div className="upload-copy"><div className="upload-title">{processing ? 'Reading your machine manual…' : fileName ? 'Manual ready for review' : 'Start with your machine manual'}</div><div className="upload-hint">{fileName ? <><span className="filename"><Check size={13} /> {fileName}</span> <span className="hint-sep">·</span> PDF stays in your browser</> : 'Upload a PDF and we’ll identify maintenance tasks and their service intervals.'}</div></div>
          <div className="upload-action"><input ref={inputRef} type="file" accept="application/pdf,.pdf" hidden onChange={(event) => processPdf(event.target.files[0])} /><button className="button button-upload" disabled={processing} onClick={() => inputRef.current?.click()}>{processing ? <LoaderCircle size={16} className="spin" /> : <Upload size={16} />}{processing ? 'Analysing' : 'Upload PDF'}</button><span className="file-limit">PDF files only</span></div>
        </section>
        <div style={{ marginTop: 10 }}>
          <button className="button button-secondary" disabled={!extractedText || processing} onClick={() => setShowExtractedText((visible) => !visible)}>
            {showExtractedText ? 'Hide Extracted Text' : 'Show Extracted Text'}
          </button>
          {showExtractedText && <div style={{ marginTop: 10 }}>
            <label htmlFor="extracted-pdf-text" style={{ display: 'block', marginBottom: 6, color: '#68777d', fontSize: 13, fontWeight: 600 }}>Extracted PDF text (first 10,000 characters)</label>
            <textarea id="extracted-pdf-text" readOnly value={extractedText} style={{ display: 'block', width: '100%', minHeight: 220, maxHeight: 360, overflowY: 'auto', resize: 'vertical', padding: 12, border: '1px solid #dfe4e6', borderRadius: 6, background: '#fff', color: '#34424a', font: '12px/1.5 monospace', whiteSpace: 'pre-wrap' }} />
          </div>}
        </div>
        {pagePreviews.length > 0 && <details style={{ marginTop: 10, padding: '10px 12px', border: '1px solid #e5e9e9', borderRadius: 6, background: '#fff' }}>
          <summary style={{ cursor: 'pointer', color: '#34464e', fontSize: 14, fontWeight: 600 }}>Page Preview</summary>
          <div style={{ marginTop: 10, display: 'grid', gap: 10 }}>
            {pagePreviews.map(({ pageNumber, text }) => <section key={pageNumber} style={{ borderTop: '1px solid #eef0f0', paddingTop: 9 }}>
              <strong style={{ display: 'block', marginBottom: 5, color: '#34424a', fontSize: 13 }}>Page {pageNumber}</strong>
              <pre style={{ margin: 0, color: '#68777d', font: '12px/1.5 monospace', whiteSpace: 'pre-wrap', overflowWrap: 'anywhere' }}>{text || '[No extractable text on this page]'}</pre>
            </section>)}
          </div>
        </details>}
        {notice && <div className={`notice ${notice.startsWith('Found') ? 'notice-success' : 'notice-info'}`}><AlertCircle size={16} /><span>{notice}</span><button aria-label="Dismiss" onClick={() => setNotice('')}><X size={15} /></button></div>}
        <section className="stats-grid"><div className="stat-card total-stat"><div className="stat-top"><span className="stat-label">TOTAL TASKS</span><div className="stat-icon blue-icon"><ClipboardCheck size={17} /></div></div><div className="stat-value">{tasks.length}<span className="stat-unit">tasks</span></div><div className="stat-foot">Across {FREQUENCIES.length} maintenance intervals</div></div><div className="stat-card"><div className="stat-top"><span className="stat-label">READY TO SCHEDULE</span><div className="stat-icon green-icon"><ShieldCheck size={17} /></div></div><div className="stat-value">{readyCount}<span className="stat-unit">tasks</span></div><div className="stat-foot">{tasks.length - readyCount} awaiting review</div></div><div className="stat-card"><div className="stat-top"><span className="stat-label">MOST FREQUENT</span><div className="stat-icon amber-icon"><Clock3 size={17} /></div></div><div className="stat-value">{tasks.length ? FREQUENCIES.reduce((a, b) => counts[a] >= counts[b] ? a : b) : '—'}</div><div className="stat-foot">{tasks.length ? `${Math.max(...Object.values(counts))} tasks in this interval` : 'No tasks yet'}</div></div><div className="stat-card"><div className="stat-top"><span className="stat-label">MANUAL SOURCE</span><div className="stat-icon violet-icon"><FileText size={17} /></div></div><div className="stat-value source-value">{fileName || 'Sample plan'}</div><div className="stat-foot">{fileName ? 'PDF processed locally' : 'Upload a manual to get started'}</div></div></section>
        <section className="schedule-card"><div className="schedule-header"><div><div className="section-title-row"><h2>Maintenance schedule</h2><span className="task-count">{tasks.length} tasks</span></div><p className="section-description">Review, refine and organize your preventive maintenance activities.</p></div><button className="button button-add" onClick={addTask}><Plus size={16} /> Add task</button></div>
          <div className="frequency-tabs"><button className={`frequency-tab ${activeFrequency === 'All tasks' ? 'selected' : ''}`} onClick={() => setActiveFrequency('All tasks')}>All tasks <span>{tasks.length}</span></button>{FREQUENCIES.map((frequency) => <button key={frequency} className={`frequency-tab ${activeFrequency === frequency ? 'selected' : ''}`} onClick={() => setActiveFrequency(frequency)}>{frequency}<span>{counts[frequency]}</span></button>)}</div>
          <div className="table-toolbar"><div className="search-box"><Search size={16} /><input placeholder="Search tasks or machine area…" value={query} onChange={(event) => setQuery(event.target.value)} /><kbd>⌘ K</kbd></div><div className="table-tools"><span className="shown-count">Showing <b>{filteredTasks.length}</b> of {tasks.length}</span><button className="filter-button" onClick={() => setActiveFrequency('All tasks')}><Filter size={15} /> Filter <ChevronDown size={13} /></button></div></div>
          <div className="table-scroll"><table><thead><tr><th className="task-col">MAINTENANCE TASK</th><th>FREQUENCY</th><th>MACHINE AREA</th><th>MANUAL SOURCE</th><th>STATUS</th><th className="actions-col" /></tr></thead><tbody>{filteredTasks.map((task) => <tr key={task.id}>
            {editingId === task.id ? <><td><input className="edit-input task-edit" value={draft.task || ''} onChange={(event) => setDraft({ ...draft, task: event.target.value })} autoFocus /></td><td><select className="edit-input" value={draft.frequency} onChange={(event) => setDraft({ ...draft, frequency: event.target.value })}>{FREQUENCIES.map((frequency) => <option key={frequency}>{frequency}</option>)}</select></td><td><input className="edit-input" value={draft.area || ''} onChange={(event) => setDraft({ ...draft, area: event.target.value })} /></td><td className="source-cell">{task.source}</td><td><select className="edit-input status-edit" value={draft.status} onChange={(event) => setDraft({ ...draft, status: event.target.value })}><option>Ready</option><option>Review</option></select></td><td><div className="row-actions"><button className="row-action save-action" aria-label="Save task" onClick={() => saveEdit(task.id)}><Check size={15} /></button><button className="row-action" aria-label="Cancel editing" onClick={() => setEditingId(null)}><X size={15} /></button></div></td></> : <><td><div className="task-cell"><span className="task-bullet" /><span>{task.task}</span></div></td><td><span className={`frequency-pill ${frequencyColors[task.frequency] || 'blue'}`}>{task.frequency}</span></td><td><span className="area-label"><Wrench size={13} />{task.area}</span></td><td><span className="source-cell">{task.source}</span></td><td><span className={`status-pill ${task.status === 'Ready' ? 'status-ready' : 'status-review'}`}><span />{task.status}</span></td><td><div className="row-actions"><button className="row-action" aria-label="Edit task" onClick={() => startEdit(task)}><Pencil size={14} /></button><button className="row-action delete-action" aria-label="Delete task" onClick={() => setTasks((current) => current.filter((entry) => entry.id !== task.id))}><Trash2 size={14} /></button></div></td></>}
          </tr>)}</tbody></table>{filteredTasks.length === 0 && <div className="empty-state"><Search size={22} /><b>No tasks found</b><span>Try a different search or add a new maintenance task.</span><button className="button button-add" onClick={addTask}><Plus size={15} /> Add task</button></div>}</div>
          <div className="table-footer"><span><span className="footer-check"><Check size={11} /></span> Changes are saved automatically in this session</span><span>Showing {filteredTasks.length ? 1 : 0}–{filteredTasks.length} of {filteredTasks.length} tasks</span></div>
        </section>
        <footer className="page-footer"><span><HardHat size={14} /> Built for the people who keep production moving.</span><span><Sparkles size={13} /> FORGE TPM <span className="footer-divider">·</span> v1.0</span></footer>
      </div>
    </main>
  </div>;
}

export default App;
