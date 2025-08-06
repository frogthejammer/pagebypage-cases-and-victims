import { cleanCaseRow, cleanDefRow } from '../cleanData.js'; // adjust path as needed

const FOLDER = './data/';
const COLORS = [
  '#000', '#e91e63', '#ff9800', '#ffe600ff', '#4caf50',
  '#00bcd4', '#9c27b0', '#f44336', '#3f51b5', '#2196f3', '#795548'
];

let rows = [];

// Optional status message helper
function showStatus(msg) {
  const el = document.getElementById('statusMessage');
  if (el) el.textContent = msg;
}

// Discover which years have data files
async function discoverYears() {
  const found = [];
  const thisYear = new Date().getFullYear();
  for (let y = thisYear; y >= 2015; y--) {
    try {
      const res = await fetch(`${FOLDER}cases_${y}.xlsx`, { method: 'HEAD' });
      if (res.ok) found.push(y);
      else if (found.length) break; // stop at first missing year after found some
    } catch {
      // Network or other error, skip year
    }
  }
  return found;
}

// Load cases and defendants for all discovered years
async function loadData(years) {
  for (const y of years) {
    const [bufCases, bufDefs] = await Promise.all([
      fetch(`${FOLDER}cases_${y}.xlsx`).then(r => r.arrayBuffer()),
      fetch(`${FOLDER}defendants_${y}.xlsx`).then(r => r.arrayBuffer())
    ]);
    const wbCases = XLSX.read(bufCases, { type: 'array' });
    const wbDefs = XLSX.read(bufDefs, { type: 'array' });

    const cases = XLSX.utils.sheet_to_json(wbCases.Sheets[wbCases.SheetNames[0]], { defval: '' });
    const defs = XLSX.utils.sheet_to_json(wbDefs.Sheets[wbDefs.SheetNames[0]], { defval: '' });

    const byCase = {};
    defs.forEach(d => {
      const clean = cleanDefRow(d);
      if (clean) byCase[clean.case_id] = clean;
    });

    cases.forEach(c => {
      const cleaned = cleanCaseRow(c);
      if (!cleaned) return;
      const d = byCase[cleaned.case_id] || {};

      const row = {
        ...cleaned,
        ethnicity: d.ethnicity || 'Unknown',
        gender: d.gender || 'Unknown',
        county_res: d.county_res || 'Unknown',
        age: d.age ?? null,
      };
      const dt = new Date(row.date_da);
      row.ts = dt.getTime();
      row.year = dt.getFullYear();
      row.month = dt.getMonth() + 1;
      row.quarter = Math.floor(dt.getMonth() / 3) + 1;
      rows.push(row);
    });
  }
}

// Chart hover bar plugin
const hoverBar = {
  id: 'hoverBar',
  afterDraw(chart) {
    if (chart.config.type !== 'line') return;
    const { ctx, tooltip, chartArea } = chart;
    if (!tooltip._active?.length) return;
    const x = tooltip._active[0].element.x;
    ctx.save();
    ctx.fillStyle = 'rgba(0,0,0,0.07)';
    ctx.fillRect(x - 18, chartArea.top, 36, chartArea.bottom - chartArea.top);
    ctx.restore();
  }
};


if (window.Chart && !Chart.registry.plugins.get('hoverBar')) {
  Chart.register(hoverBar);
}

// Build charts using your existing logic
function buildExtraCharts() {
  if (!document.getElementById('fileChart')) {
    console.warn('Missing fileChart canvas element');
    return;
  }

  const MONTHS = 12;
  const MONTH_NAMES = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

  function calculateBucketsAvg(buckets) {
    return buckets.map(arr => (arr.length ? arr.reduce((a, b) => a + b, 0) / arr.length : null));
  }
  function median(arr) {
    if (!arr.length) return null;
    const sorted = [...arr].sort((a, b) => a - b);
    const mid = Math.floor(sorted.length / 2);
    return sorted.length % 2 === 1 ? sorted[mid] : (sorted[mid - 1] + sorted[mid]) / 2;
  }
  function fadeColor(hex, alpha) {
    const r = parseInt(hex.slice(1, 3), 16);
    const g = parseInt(hex.slice(3, 5), 16);
    const b = parseInt(hex.slice(5, 7), 16);
    return `rgba(${r},${g},${b},${alpha})`;
  }

  const fileBuckets = Array.from({ length: MONTHS }, () => []);
  const sentBuckets = Array.from({ length: MONTHS }, () => []);

  rows.forEach(({ month, days_to_file, days_file_to_sent }) => {
    const i = month - 1;
    if (typeof days_to_file === 'number' && days_to_file > 0) fileBuckets[i].push(days_to_file);
    if (typeof days_file_to_sent === 'number' && days_file_to_sent > 0) sentBuckets[i].push(days_file_to_sent);
  });

  const fileAvg = calculateBucketsAvg(fileBuckets);
  const sentAvg = calculateBucketsAvg(sentBuckets);
  const fileMedian = fileBuckets.map(median);
  const sentMedian = sentBuckets.map(median);

  const labels = MONTH_NAMES.map((m, i) => {
    const years = rows.filter(r => r.month === i + 1).map(r => r.year);
    const year = years.length ? Math.max(...years) : null;
    return year ? `${m} '${String(year).slice(-2)}` : m;
  });

  // Clear existing charts if any
  if (!window.charts) window.charts = [];
  window.charts.forEach(c => c.destroy());
  window.charts.length = 0;

  function makeBigLine(idCanvas, idVal, idMonth, data, color) {
    const ctx = document.getElementById(idCanvas)?.getContext('2d');
    const elVal = document.getElementById(idVal);
    const elMon = document.getElementById(idMonth);

    if (!ctx) {
      console.warn(`Canvas with id "${idCanvas}" not found.`);
      return null;
    }

    if (elVal) elVal.textContent = data.at(-1) != null ? data.at(-1).toFixed(1) + ' days' : 'N/A';
    if (elMon) elMon.textContent = '';

    const chart = new Chart(ctx, {
      type: 'line',
      data: {
        labels,
        datasets: [{
          data,
          borderColor: color,
          backgroundColor: fadeColor(color, 0.35),
          tension: 0.18,
          pointRadius: 0,
          pointHoverRadius: 5,
          fill: false,
        }]
      },
      options: {
        responsive: false,
        animation: false,
        plugins: {
          legend: { display: false },
          tooltip: { enabled: false },
        },
        interaction: {
          mode: 'nearest',
          axis: 'x',
          intersect: false,
        },
        scales: {
          x: { display: false },
          y: {
            beginAtZero: true,
            ticks: { callback: v => Number.isInteger(v) ? v : '' },
          }
        },
        onHover: (event, elements) => {
          const idx = elements.length ? elements[0].index : null;
          if (idx != null) {
            chart.setActiveElements([{ datasetIndex: 0, index: idx }]);
            if (elVal) elVal.textContent = data[idx] != null ? data[idx].toFixed(1) + ' days' : 'N/A';
            if (elMon) elMon.textContent = chart.data.labels[idx];
          } else {
            chart.setActiveElements([]);
            if (elVal) elVal.textContent = data.at(-1) != null ? data.at(-1).toFixed(1) + ' days' : 'N/A';
            if (elMon) elMon.textContent = '';
          }
          chart.update();
        }
      },
      plugins: [hoverBar]
    });

    return chart;
  }

  window.charts.push(
    makeBigLine('fileChart', 'fileValue', 'fileMonth', fileAvg, '#2196f3'),
    makeBigLine('sentChart', 'sentValue', 'sentMonth', sentAvg, '#e91e63'),
    makeBigLine('fileMedianChart', 'fileMedianValue', 'fileMedianMonth', fileMedian, '#1976d2'),
    makeBigLine('sentMedianChart', 'sentMedianValue', 'sentMedianMonth', sentMedian, '#c2185b')
  );

  console.log('Charts built:', window.charts.length);
  showStatus('Charts loaded successfully.');
}

// Main async workflow: discover years → load data → build charts
async function main() {
  showStatus('Discovering data files...');
  try {
    const years = await discoverYears();
    if (years.length === 0) {
      console.warn('No data files found.');
      showStatus('No data files found for any year.');
      return;
    }
    console.log('Found data for years:', years.join(', '));
    showStatus(`Loading data for years: ${years.join(', ')}`);
    await loadData(years);
    showStatus('Building charts...');
    buildExtraCharts();
  } catch (err) {
    console.error('Error loading or processing data:', err);
    showStatus('Error loading data.');
  }
}

// Wait for DOM content and Chart.js library
window.addEventListener('DOMContentLoaded', () => {
  if (!window.Chart) {
    console.error('Chart.js not loaded');
    showStatus('Chart.js library not loaded.');
    return;
  }
  main();
});
