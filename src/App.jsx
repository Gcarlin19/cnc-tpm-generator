import { useMemo, useRef, useState } from 'react';
import * as pdfjsLib from 'pdfjs-dist';
import { Activity, AlertCircle, ArrowDownToLine, Check, ChevronDown, CircleHelp, ClipboardCheck, Clock3, FileText, Filter, Gauge, HardHat, LoaderCircle, Pencil, Plus, Search, ShieldCheck, Sparkles, Trash2, Upload, Wrench, X } from 'lucide-react';
import * as XLSX from 'xlsx';

pdfjsLib.GlobalWorkerOptions.workerSrc = new URL('pdfjs-dist/build/pdf.worker.min.mjs', import.meta.url).toString();

const FREQUENCIES = ['Daily', 'Weekly', 'Monthly', 'Quarterly', '6 Monthly', 'Annual'];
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

const frequencyColors = { Daily: 'blue', Weekly: 'teal', Monthly: 'violet', Quarterly: 'amber', '6 Monthly': 'orange', Annual: 'rose' };
const classifyFrequency = (text) => {
  const s = text.toLowerCase();
  if (/every\s*day|daily|each\s*shift|per\s*shift|at\s*the\s*start\s*of\s*(each\s*)?shift|end\s*of\s*(each\s*)?shift/.test(s)) return 'Daily';
  if (/weekly|every\s*week|once\s*a\s*week/.test(s)) return 'Weekly';
  if (/monthly|every\s*month|once\s*a\s*month/.test(s)) return 'Monthly';
  if (/quarterly|every\s*3\s*months|every\s*three\s*months|3\s*month/.test(s)) return 'Quarterly';
  if (/6\s*[- ]?monthly|six\s*monthly|every\s*6\s*months|every\s*six\s*months|half[- ]?yearly|semi[- ]?annual/.test(s)) return '6 Monthly';
  if (/annually|annual|yearly|every\s*12\s*months|once\s*a\s*year/.test(s)) return 'Annual';
  return null;
};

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
  const inputRef = useRef(null);

  const counts = useMemo(() => Object.fromEntries(FREQUENCIES.map((f) => [f, tasks.filter((t) => t.frequency === f).length])), [tasks]);
  const filteredTasks = useMemo(() => tasks.filter((t) => (activeFrequency === 'All tasks' || t.frequency === activeFrequency) && `${t.task} ${t.area} ${t.frequency}`.toLowerCase().includes(query.toLowerCase())), [tasks, activeFrequency, query]);
  const readyCount = tasks.filter((t) => t.status === 'Ready').length;

  async function processPdf(file) {
    if (!file) return;
    if (file.type !== 'application/pdf' && !file.name.toLowerCase().endsWith('.pdf')) { setNotice('Please select a PDF machine manual.'); return; }
    setProcessing(true); setNotice(''); setFileName(file.name);
    try {
      const pdf = await pdfjsLib.getDocument({ data: await file.arrayBuffer() }).promise;
      const lines = [];
      for (let pageNum = 1; pageNum <= pdf.numPages; pageNum++) {
        const page = await pdf.getPage(pageNum);
        const content = await page.getTextContent();
        let currentY = null; let line = '';
        for (const item of content.items) {
          if (!item.str?.trim()) continue;
          const y = Math.round(item.transform[5]);
          if (currentY !== null && Math.abs(y - currentY) > 3) { if (line.trim()) lines.push(line.trim()); line = ''; }
          line += `${item.str} `; currentY = y;
        }
        if (line.trim()) lines.push(line.trim());
      }
      const extracted = [];
      const seen = new Set();
      for (const raw of lines) {
        const freq = classifyFrequency(raw);
        if (!freq) continue;
        const cleaned = raw.replace(/\s+/g, ' ').replace(/(?:daily|weekly|monthly|quarterly|annually|annual|yearly|every\s+(?:day|week|month|year|\d+\s*months?)|once\s+a\s+(?:week|month|year)|each\s+shift|per\s+shift|six\s+monthly|half-yearly|semi-annual)/ig, '').replace(/^[\s\d.•*-]+|[\s:;,.–-]+$/g, '').trim();
        if (cleaned.length < 8 || seen.has(`${freq}:${cleaned.toLowerCase()}`)) continue;
        seen.add(`${freq}:${cleaned.toLowerCase()}`);
        extracted.push({ id: Date.now() + extracted.length, task: cleaned.charAt(0).toUpperCase() + cleaned.slice(1), frequency: freq, area: inferArea(cleaned), source: file.name, status: 'Review' });
      }
      if (extracted.length) {
        setTasks((old) => [...extracted, ...old.filter((t) => t.source !== 'Operator manual')]);
        setActiveFrequency('All tasks');
        setNotice(`Found ${extracted.length} maintenance ${extracted.length === 1 ? 'task' : 'tasks'} across ${new Set(extracted.map((t) => t.frequency)).size} frequency categories. Please verify extracted tasks against the manual.`);
      } else {
        setNotice('No frequency-labelled maintenance tasks were found. This may be a scanned PDF or the schedule may use different wording. Try a searchable PDF, or add tasks manually.');
      }
    } catch (error) {
      console.error(error);
      setNotice('Could not read this PDF. It may be encrypted, damaged, or image-only. Try a searchable PDF or add tasks manually.');
    } finally { setProcessing(false); if (inputRef.current) inputRef.current.value = ''; }
  }

  function inferArea(task) {
    const s = task.toLowerCase();
    if (/coolant|tank|filter/.test(s)) return 'Coolant system';
    if (/lubric|grease|oil/.test(s)) return 'Lubrication';
    if (/spindle|tool/.test(s)) return 'Spindle & tooling';
    if (/electri|cabinet|fan/.test(s)) return 'Electrical cabinet';
    if (/belt|drive/.test(s)) return 'Drive system';
    if (/align|geometry|level/.test(s)) return 'Precision & alignment';
    if (/air|pneumatic|pressure/.test(s)) return 'Pneumatic system';
    return 'General inspection';
  }

  function addTask() {
    const id = Date.now();
    setTasks((old) => [{ id, task: 'New maintenance task', frequency: activeFrequency === 'All tasks' ? 'Daily' : activeFrequency, area: 'General inspection', source: fileName || 'Manual entry', status: 'Review' }, ...old]);
    setEditingId(id); setDraft({ task: 'New maintenance task', frequency: activeFrequency === 'All tasks' ? 'Daily' : activeFrequency, area: 'General inspection', status: 'Review' });
  }
  function startEdit(task) { setEditingId(task.id); setDraft({ ...task }); }
  function saveEdit(id) { setTasks((old) => old.map((t) => t.id === id ? { ...t, ...draft } : t)); setEditingId(null); }
  function exportRows() { return tasks.map(({ task, frequency, area, source, status }) => ({ 'Maintenance task': task, Frequency: frequency, 'Machine area': area, 'Source manual': source, 'Review status': status })); }
  function exportCsv() {
    const rows = exportRows();
    const csv = [Object.keys(rows[0] || { 'Maintenance task': '', Frequency: '', 'Machine area': '', 'Source manual': '', 'Review status': '' }), ...rows.map(Object.values)].map((r) => r.map((v) => `"${String(v ?? '').replaceAll('"', '""')}"`).join(',')).join('\r\n');
    download(new Blob(['\ufeff' + csv], { type: 'text/csv;charset=utf-8' }), 'cnc-tpm-schedule.csv');
  }
  function exportExcel() {
    const wb = XLSX.utils.book_new();
    const rows = exportRows();
    const allSheet = XLSX.utils.json_to_sheet(rows);
    allSheet['!cols'] = [{ wch: 58 }, { wch: 16 }, { wch: 26 }, { wch: 32 }, { wch: 16 }];
    XLSX.utils.book_append_sheet(wb, allSheet, 'All TPM Tasks');
    for (const freq of FREQUENCIES) {
      const sheet = XLSX.utils.json_to_sheet(rows.filter((_, i) => tasks[i].frequency === freq));
      sheet['!cols'] = allSheet['!cols'];
      XLSX.utils.book_append_sheet(wb, sheet, freq.slice(0, 31));
    }
    XLSX.writeFile(wb, 'cnc-tpm-schedule.xlsx');
  }
  function download(blob, name) { const url = URL.createObjectURL(blob); const a = document.createElement('a'); a.href = url; a.download = name; a.click(); URL.revokeObjectURL(url); }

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

        <section className={`upload-card ${isDragging ? 'dragging' : ''}`} onDragOver={(e) => { e.preventDefault(); setIsDragging(true); }} onDragLeave={() => setIsDragging(false)} onDrop={(e) => { e.preventDefault(); setIsDragging(false); processPdf(e.dataTransfer.files[0]); }}>
          <div className="upload-icon"><FileText size={21} /></div><div className="upload-copy"><div className="upload-title">{processing ? 'Reading your machine manual…' : fileName ? 'Manual ready for review' : 'Start with your machine manual'}</div><div className="upload-hint">{fileName ? <><span className="filename"><Check size={13} /> {fileName}</span> <span className="hint-sep">·</span> PDF stays in your browser</> : 'Upload a PDF and we’ll identify maintenance tasks and their service intervals.'}</div></div><div className="upload-action"><input ref={inputRef} type="file" accept="application/pdf,.pdf" hidden onChange={(e) => processPdf(e.target.files[0])} /><button className="button button-upload" disabled={processing} onClick={() => inputRef.current?.click()}>{processing ? <LoaderCircle size={16} className="spin" /> : <Upload size={16} />}{processing ? 'Analysing' : 'Upload PDF'}</button><span className="file-limit">PDF files only</span></div>
        </section>
        {notice && <div className={`notice ${notice.startsWith('Found') ? 'notice-success' : 'notice-info'}`}><AlertCircle size={16} /><span>{notice}</span><button aria-label="Dismiss" onClick={() => setNotice('')}><X size={15} /></button></div>}

        <section className="stats-grid"><div className="stat-card total-stat"><div className="stat-top"><span className="stat-label">TOTAL TASKS</span><div className="stat-icon blue-icon"><ClipboardCheck size={17} /></div></div><div className="stat-value">{tasks.length}<span className="stat-unit">tasks</span></div><div className="stat-foot">Across {FREQUENCIES.length} maintenance intervals</div></div><div className="stat-card"><div className="stat-top"><span className="stat-label">READY TO SCHEDULE</span><div className="stat-icon green-icon"><ShieldCheck size={17} /></div></div><div className="stat-value">{readyCount}<span className="stat-unit">tasks</span></div><div className="stat-foot">{tasks.length - readyCount} awaiting review</div></div><div className="stat-card"><div className="stat-top"><span className="stat-label">MOST FREQUENT</span><div className="stat-icon amber-icon"><Clock3 size={17} /></div></div><div className="stat-value">{tasks.length ? FREQUENCIES.reduce((a, b) => counts[a] >= counts[b] ? a : b) : '—'}</div><div className="stat-foot">{tasks.length ? `${Math.max(...Object.values(counts))} tasks in this interval` : 'No tasks yet'}</div></div><div className="stat-card"><div className="stat-top"><span className="stat-label">MANUAL SOURCE</span><div className="stat-icon violet-icon"><FileText size={17} /></div></div><div className="stat-value source-value">{fileName || 'Sample plan'}</div><div className="stat-foot">{fileName ? 'PDF processed locally' : 'Upload a manual to get started'}</div></div></section>

        <section className="schedule-card"><div className="schedule-header"><div><div className="section-title-row"><h2>Maintenance schedule</h2><span className="task-count">{tasks.length} tasks</span></div><p className="section-description">Review, refine and organize your preventive maintenance activities.</p></div><button className="button button-add" onClick={addTask}><Plus size={16} /> Add task</button></div>
          <div className="frequency-tabs"><button className={`frequency-tab ${activeFrequency === 'All tasks' ? 'selected' : ''}`} onClick={() => setActiveFrequency('All tasks')}>All tasks <span>{tasks.length}</span></button>{FREQUENCIES.map((f) => <button key={f} className={`frequency-tab ${activeFrequency === f ? 'selected' : ''}`} onClick={() => setActiveFrequency(f)}>{f}<span>{counts[f]}</span></button>)}</div>
          <div className="table-toolbar"><div className="search-box"><Search size={16} /><input placeholder="Search tasks or machine area…" value={query} onChange={(e) => setQuery(e.target.value)} /><kbd>⌘ K</kbd></div><div className="table-tools"><span className="shown-count">Showing <b>{filteredTasks.length}</b> of {tasks.length}</span><button className="filter-button" onClick={() => setActiveFrequency('All tasks')}><Filter size={15} /> Filter <ChevronDown size={13} /></button></div></div>
          <div className="table-scroll"><table><thead><tr><th className="task-col">MAINTENANCE TASK</th><th>FREQUENCY</th><th>MACHINE AREA</th><th>MANUAL SOURCE</th><th>STATUS</th><th className="actions-col"></th></tr></thead><tbody>{filteredTasks.map((task) => <tr key={task.id}>
            {editingId === task.id ? <><td><input className="edit-input task-edit" value={draft.task || ''} onChange={(e) => setDraft({ ...draft, task: e.target.value })} autoFocus /></td><td><select className="edit-input" value={draft.frequency} onChange={(e) => setDraft({ ...draft, frequency: e.target.value })}>{FREQUENCIES.map((f) => <option key={f}>{f}</option>)}</select></td><td><input className="edit-input" value={draft.area || ''} onChange={(e) => setDraft({ ...draft, area: e.target.value })} /></td><td className="source-cell">{task.source}</td><td><select className="edit-input status-edit" value={draft.status} onChange={(e) => setDraft({ ...draft, status: e.target.value })}><option>Ready</option><option>Review</option></select></td><td><div className="row-actions"><button className="row-action save-action" aria-label="Save task" onClick={() => saveEdit(task.id)}><Check size={15} /></button><button className="row-action" aria-label="Cancel editing" onClick={() => setEditingId(null)}><X size={15} /></button></div></td></> : <><td><div className="task-cell"><span className="task-bullet" /><span>{task.task}</span></div></td><td><span className={`frequency-pill ${frequencyColors[task.frequency]}`}>{task.frequency}</span></td><td><span className="area-label"><Wrench size={13} />{task.area}</span></td><td><span className="source-cell">{task.source}</span></td><td><span className={`status-pill ${task.status === 'Ready' ? 'status-ready' : 'status-review'}`}><span />{task.status}</span></td><td><div className="row-actions"><button className="row-action" aria-label="Edit task" onClick={() => startEdit(task)}><Pencil size={14} /></button><button className="row-action delete-action" aria-label="Delete task" onClick={() => setTasks((old) => old.filter((t) => t.id !== task.id))}><Trash2 size={14} /></button></div></td></>}
          </tr>)}</tbody></table>{filteredTasks.length === 0 && <div className="empty-state"><Search size={22} /><b>No tasks found</b><span>Try a different search or add a new maintenance task.</span><button className="button button-add" onClick={addTask}><Plus size={15} /> Add task</button></div>}</div>
          <div className="table-footer"><span><span className="footer-check"><Check size={11} /></span> Changes are saved automatically in this session</span><span>Showing {filteredTasks.length ? 1 : 0}–{filteredTasks.length} of {filteredTasks.length} tasks</span></div>
        </section>
        <footer className="page-footer"><span><HardHat size={14} /> Built for the people who keep production moving.</span><span><Sparkles size={13} /> FORGE TPM <span className="footer-divider">·</span> v1.0</span></footer>
      </div>
    </main>
  </div>;
}
export default App;
