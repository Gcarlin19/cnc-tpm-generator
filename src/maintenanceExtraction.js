const FREQUENCIES = ['Daily', 'Weekly', '2 Weekly', 'Monthly', 'Quarterly', '4 Monthly', '6 Monthly', 'Annual', '2 Yearly', '3 Yearly', '5 Yearly', 'Runtime Based'];

const INTERVAL_PATTERNS = [
  { re: /\bdaily\b|\bevery\s*day\b/i, frequency: 'Daily' },
  { re: /\b(\d+)\s*(?:-\s*)?weeks?\b|\bweekly\b/i, map: (m) => Number(m[1] || 1) === 1 ? 'Weekly' : `${Number(m[1])} Weekly` },
  { re: /\b(\d+)\s*(?:-\s*)?months?\b|\bmonthly\b|\bquarterly\b/i, map: (m, text) => {
    if (/quarterly/i.test(text)) return 'Quarterly';
    const n = Number(m[1] || 1);
    if (n === 1) return 'Monthly';
    if (n === 3) return 'Quarterly';
    return `${n} Monthly`;
  } },
  { re: /\b(\d+)\s*(?:-\s*)?years?\b|\bannually\b|\bannual\b|\byearly\b/i, map: (m) => {
    const n = Number(m[1] || 1);
    return n === 1 ? 'Annual' : `${n} Yearly`;
  } },
  { re: /\b\d[\d,]*(?:\.\d+)?\s*(?:engine\s*)?hours?\b/i, frequency: 'Runtime Based' },
];

function classifyFrequency(value) {
  const text = value.replace(/\s+/g, ' ').trim();
  for (const entry of INTERVAL_PATTERNS) {
    const match = text.match(entry.re);
    if (!match) continue;
    const frequency = entry.frequency || entry.map(match, text);
    if (FREQUENCIES.includes(frequency)) return frequency;
  }
  return null;
}

function extractIntervals(text) {
  const matches = [];
  for (const entry of INTERVAL_PATTERNS) {
    for (const match of text.matchAll(new RegExp(entry.re.source, entry.re.flags.includes('g') ? entry.re.flags : `${entry.re.flags}g`))) {
      const frequency = entry.frequency || entry.map(match, text);
      if (FREQUENCIES.includes(frequency)) matches.push({ frequency, label: match[0], index: match.index });
    }
  }
  return matches.sort((a, b) => a.index - b.index);
}

function inferArea(task) {
  const text = task.toLowerCase();
  if (/coolant|tank|filter/.test(text)) return 'Coolant system';
  if (/lubric|grease|oil/.test(text)) return 'Lubrication';
  if (/spindle|tool/.test(text)) return 'Spindle & tooling';
  if (/electri|cabinet|fan/.test(text)) return 'Electrical cabinet';
  if (/belt|drive/.test(text)) return 'Drive system';
  if (/align|geometry|level/.test(text)) return 'Precision & alignment';
  if (/air|pneumatic|pressure/.test(text)) return 'Pneumatic system';
  return 'General inspection';
}

function cleanTask(text) {
  return text
    .replace(/\s+/g, ' ')
    .replace(/\b(?:daily|weekly|monthly|quarterly|annually|annual|yearly)\b/ig, ' ')
    .replace(/\b\d[\d,]*(?:\.\d+)?\s*(?:(?:engine\s*)?hours?|weeks?|months?|years?)\b/ig, ' ')
    .replace(/\bevery\s+(?:day|week|month|year|\d+\s*(?:weeks?|months?|years?))\b/ig, ' ')
    .replace(/[✓✔☑☒■□●○◆◇\s\d.•*-]+$/g, '')
    .replace(/^[\s\d.•*-]+|[\s:;,.–-]+$/g, '')
    .trim();
}

function makeTask(text, frequency, source, intervalLabel = '') {
  const description = cleanTask(text);
  if (description.length < 5) return null;
  const task = frequency === 'Runtime Based' && intervalLabel
    ? `${intervalLabel} — ${description}`
    : description;
  return {
    task: task.charAt(0).toUpperCase() + task.slice(1),
    frequency,
    area: inferArea(description),
    source,
    status: 'Review',
  };
}

function groupPageItems(items) {
  const positioned = items
    .filter((item) => item.str && item.str.trim() && item.transform)
    .map((item) => ({
      text: item.str.trim(),
      x: item.transform[4],
      y: item.transform[5],
      width: item.width || 0,
    }))
    .sort((a, b) => b.y - a.y || a.x - b.x);
  const lines = [];
  for (const item of positioned) {
    let line = lines.find((candidate) => Math.abs(candidate.y - item.y) <= 3);
    if (!line) {
      line = { y: item.y, items: [] };
      lines.push(line);
    }
    line.items.push(item);
  }
  for (const line of lines) {
    line.items.sort((a, b) => a.x - b.x);
    line.text = line.items.map((item) => item.text).join(' ').replace(/\s+/g, ' ').trim();
  }
  return lines.sort((a, b) => b.y - a.y);
}

export async function extractMaintenanceTasks(pdf, source) {
  const tasks = [];
  const seen = new Set();
  const add = (task) => {
    if (!task) return;
    const key = `${task.frequency}:${task.task.toLowerCase()}`;
    if (seen.has(key)) return;
    seen.add(key);
    tasks.push(task);
  };

  for (let pageNumber = 1; pageNumber <= pdf.numPages; pageNumber += 1) {
    const page = await pdf.getPage(pageNumber);
    const { items } = await page.getTextContent();
    const lines = groupPageItems(items);

    // First handle inspection tables whose task and interval are printed on the same row.
    for (const line of lines) {
      const intervals = extractIntervals(line.text);
      if (!intervals.length) continue;
      const cleaned = cleanTask(line.text);
      if (cleaned.length < 5) continue;
      for (const interval of intervals) {
        const task = makeTask(line.text, interval.frequency, source, interval.label);
        add(task);
      }
    }

    // DMG Mori inspection sheets often put intervals in column headings and ticks in task rows.
    // Use the heading positions to associate each checked row with its interval column.
    const headings = [];
    for (const line of lines) {
      const found = line.items
        .map((item) => ({ item, frequency: classifyFrequency(item.text) }))
        .filter((entry) => entry.frequency);
      if (found.length >= 2) {
        for (const { item, frequency } of found) {
          headings.push({ x: item.x + item.width / 2, frequency, label: item.text });
        }
      }
    }
    if (headings.length) {
      const firstColumnX = Math.min(...headings.map((heading) => heading.x));
      for (const line of lines) {
        const markers = line.items.filter((item) => /[✓✔☑☒■□●○◆◇]|^[xX]$/.test(item.text));
        if (!markers.length) continue;
        const description = line.items
          .filter((item) => item.x < firstColumnX && !/[✓✔☑☒■□●○◆◇]|^[xX]$/.test(item.text))
          .map((item) => item.text)
          .join(' ')
          .trim();
        if (description.length < 5) continue;
        for (const marker of markers) {
          const heading = headings.reduce((nearest, current) =>
            Math.abs(current.x - marker.x) < Math.abs(nearest.x - marker.x) ? current : nearest,
          );
          add(makeTask(description, heading.frequency, source, heading.label));
        }
      }
    }
  }
  return tasks;
}

export { FREQUENCIES, classifyFrequency };
