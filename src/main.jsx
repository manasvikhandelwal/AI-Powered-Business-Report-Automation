import React, { useEffect, useMemo, useState } from 'react';
import { createRoot } from 'react-dom/client';
import * as XLSX from 'xlsx';
import { Area, AreaChart, Bar, BarChart, CartesianGrid, ResponsiveContainer, Tooltip, XAxis, YAxis } from 'recharts';
import { Activity, ArrowDownToLine, ArrowUpRight, BarChart3, Check, ChevronDown, Clipboard, FileSpreadsheet, FileText, Lightbulb, Menu, RotateCcw, Sparkles, Upload, WandSparkles, BriefcaseBusiness, ChartNoAxesCombined, FileBarChart, TrendingUp } from 'lucide-react';
import './style.css';

const sample = [
  { month: 'Jan', product: 'Core Plan', region: 'North', revenue: 42000, orders: 84, leads: 160, conversion: 12.4 },
  { month: 'Jan', product: 'Pro Plan', region: 'West', revenue: 31500, orders: 42, leads: 95, conversion: 9.8 },
  { month: 'Feb', product: 'Core Plan', region: 'North', revenue: 46800, orders: 91, leads: 172, conversion: 13.1 },
  { month: 'Feb', product: 'Pro Plan', region: 'West', revenue: 34200, orders: 46, leads: 103, conversion: 10.2 },
  { month: 'Mar', product: 'Core Plan', region: 'North', revenue: 51200, orders: 98, leads: 188, conversion: 14.0 },
  { month: 'Mar', product: 'Pro Plan', region: 'West', revenue: 38600, orders: 51, leads: 116, conversion: 11.3 },
  { month: 'Apr', product: 'Core Plan', region: 'North', revenue: 49500, orders: 94, leads: 194, conversion: 12.8 },
  { month: 'Apr', product: 'Pro Plan', region: 'West', revenue: 42100, orders: 55, leads: 121, conversion: 12.0 },
];

const DATASET_STORAGE_KEY = 'insightiq.uploaded-dataset.v1';
const SAMPLE_FILE_NAME = 'sample_monthly_kpis.xlsx';

function isValidStoredDataset(value) {
  return value?.version === 1
    && typeof value.fileName === 'string'
    && value.fileName.length > 0
    && Array.isArray(value.rows)
    && value.rows.length > 0
    && value.rows.every(row => row
      && typeof row.month === 'string'
      && typeof row.product === 'string'
      && typeof row.region === 'string'
      && Number.isFinite(row.revenue)
      && Number.isFinite(row.orders)
      && Number.isFinite(row.leads)
      && Number.isFinite(row.conversion));
}

function clearStoredDataset() {
  try {
    window.localStorage.removeItem(DATASET_STORAGE_KEY);
    return true;
  } catch {
    return false;
  }
}

function readStoredDataset() {
  const fallback = { rows: sample, fileName: SAMPLE_FILE_NAME };
  let serialized;
  try {
    serialized = window.localStorage.getItem(DATASET_STORAGE_KEY);
  } catch {
    return { dataset: fallback, warning: 'Browser storage is unavailable. Uploaded data may not persist after refresh.' };
  }
  if (serialized === null) return { dataset: fallback, warning: '' };

  let stored;
  try {
    stored = JSON.parse(serialized);
  } catch {
    const cleared = clearStoredDataset();
    return {
      dataset: fallback,
      warning: `Saved dataset is corrupted${cleared ? ' and has been cleared' : ' and could not be cleared'}; sample data was loaded instead.`,
    };
  }
  if (!isValidStoredDataset(stored)) {
    const cleared = clearStoredDataset();
    return {
      dataset: fallback,
      warning: `Saved dataset is invalid${cleared ? ' and has been cleared' : ' and could not be cleared'}; sample data was loaded instead.`,
    };
  }
  return { dataset: { rows: stored.rows, fileName: stored.fileName }, warning: '' };
}

function saveStoredDataset(dataset) {
  try {
    window.localStorage.setItem(DATASET_STORAGE_KEY, JSON.stringify({ version: 1, ...dataset }));
    return true;
  } catch {
    return false;
  }
}

const templates = [
  {
    name: 'Monthly Performance',
    description: 'Revenue, orders, growth and key highlights',
    includes: ['Total revenue and orders', 'Average order value', 'Month-on-month revenue growth', 'Monthly comparison, highlights and recommendations'],
    button: 'Generate monthly report',
    prompt: 'Act as a business analyst. Review the monthly sales and KPI data below. Include total revenue, total orders, average order value, month-on-month revenue growth, monthly comparison, key highlights and business recommendations. Use clear business language and do not invent facts.',
  },
  {
    name: 'Executive Summary',
    description: 'A concise, leadership-ready business report',
    includes: ['Overall business performance', 'Revenue and sales summary', 'Key achievements and challenges', 'Important observations and 3–4 management recommendations'],
    button: 'Generate executive summary',
    prompt: 'Create a concise executive summary from the KPI data below. Include overall business performance, revenue and sales summary, key achievements, business challenges, important observations, and 3–4 practical management recommendations. Keep it factual and suitable for senior management.',
  },
  {
    name: 'Sales Insights',
    description: 'Product and regional sales performance',
    includes: ['Best- and lowest-performing products', 'Best-performing region', 'Product-wise revenue comparison', 'Region-wise sales comparison and improvement opportunities'],
    button: 'Generate sales insights',
    prompt: 'Analyze sales performance by product and region using the supplied KPI data. Identify the best- and lowest-performing products, best-performing region, compare product and regional revenue, and suggest practical sales improvement opportunities. Base every observation only on the supplied data.',
  },
];

const columnDefinitions = [
  ['Month', 'Reporting month or period (a date is also accepted).'],
  ['Product', 'Product or service name used for product comparisons.'],
  ['Region', 'Sales territory or region used for regional comparisons.'],
  ['Revenue', 'Revenue amount for the row; numeric values are recommended.'],
  ['Orders', 'Number of orders represented by the row.'],
  ['Leads', 'Number of leads associated with the row (optional).'],
  ['Conversion', 'Conversion rate for the row (optional).'],
];

const aliases = {
  month: ['month', 'period', 'date', 'reportingmonth'],
  product: ['product', 'productname', 'item', 'service'],
  region: ['region', 'area', 'territory', 'market'],
  revenue: ['revenue', 'sales', 'amount', 'totalrevenue'],
  orders: ['orders', 'ordercount', 'totalorders', 'numberoforders'],
  leads: ['leads', 'leadcount'],
  conversion: ['conversion', 'conversionrate'],
};

const money = value => new Intl.NumberFormat('en-IN', { style: 'currency', currency: 'INR', maximumFractionDigits: 0 }).format(value || 0);
const normalizedHeader = value => String(value).toLowerCase().replace(/[^a-z0-9]/g, '');
const monthNames = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];

function parseNumber(value, rowNumber, field) {
  if (value === '' || value === null || value === undefined) return 0;
  const parsed = typeof value === 'number' ? value : Number(String(value).replace(/[,\s₹$€£]/g, ''));
  if (!Number.isFinite(parsed)) throw new Error(`Row ${rowNumber}: "${field}" must contain a valid number.`);
  return parsed;
}

function periodOrder(period, firstSeen) {
  const text = String(period).trim();
  const yearMonth = text.match(/^(\d{4})[-/](\d{1,2})$/);
  if (yearMonth) return Number(yearMonth[1]) * 12 + Number(yearMonth[2]);
  const yearFirstDate = text.match(/^(\d{4})[-/](\d{1,2})[-/]\d{1,2}$/);
  if (yearFirstDate) return Number(yearFirstDate[1]) * 12 + Number(yearFirstDate[2]);
  const month = monthNames.findIndex(name => text.toLowerCase().startsWith(name));
  if (month >= 0) {
    const year = text.match(/\b(19|20)\d{2}\b/);
    return (year ? Number(year[0]) : 2000) * 12 + month + 1;
  }
  const date = new Date(text);
  if (!Number.isNaN(date.getTime()) && /\d/.test(text)) return date.getFullYear() * 12 + date.getMonth() + 1;
  return 100000 + firstSeen;
}

function makeReport(templateIndex, rows, metrics) {
  const template = templates[templateIndex];
  const latest = metrics.monthly[metrics.monthly.length - 1];
  const previous = metrics.monthly[metrics.monthly.length - 2];
  const growthText = previous
    ? `${metrics.growth >= 0 ? 'increased' : 'decreased'} by ${Math.abs(metrics.growth).toFixed(1)}% from ${previous.month} to ${latest.month}`
    : 'cannot be calculated because the dataset has fewer than two reporting periods';
  const productLines = metrics.products.length
    ? metrics.products.map(item => `• ${item.name}: ${money(item.revenue)}`).join('\n')
    : 'No product data is available.';
  const regionLines = metrics.regions.length
    ? metrics.regions.map(item => `• ${item.name}: ${money(item.revenue)}`).join('\n')
    : 'No region data is available.';
  const bestProduct = metrics.products[0];
  const lowestProduct = metrics.products[metrics.products.length - 1];
  const bestRegion = metrics.regions[0];
  const monthlyLines = metrics.monthly.map(item => `• ${item.month}: ${money(item.revenue)}`).join('\n') || 'No monthly revenue data is available.';

  if (templateIndex === 0) {
    return `MONTHLY PERFORMANCE — ${latest?.month || 'Current dataset'}\n\nPERFORMANCE OVERVIEW\nTotal revenue: ${money(metrics.total)}\nTotal orders: ${metrics.orders.toLocaleString('en-IN')}\nAverage order value: ${money(metrics.aov)}\nMonth-on-month revenue: ${growthText}.\n\nMONTHLY REVENUE COMPARISON\n${monthlyLines}\n\nKEY PERFORMANCE HIGHLIGHTS\n• ${bestProduct ? `${bestProduct.name} contributed the most revenue (${money(bestProduct.revenue)}).` : 'Product-level performance is unavailable.'}\n• ${metrics.leads.toLocaleString('en-IN')} leads are recorded across ${rows.length} data records.\n• ${metrics.monthly.length} reporting period${metrics.monthly.length === 1 ? '' : 's'} are included in this dataset.\n\nBUSINESS RECOMMENDATIONS\n1. Investigate the factors behind the latest period's revenue movement and respond to any decline.\n2. Review the leading product's sales drivers and test ways to replicate them across other offerings.\n3. Monitor order volume and average order value together to identify sustainable growth opportunities.`;
  }

  if (templateIndex === 1) {
    const challenge = previous && metrics.growth < 0
      ? `Revenue declined ${Math.abs(metrics.growth).toFixed(1)}% in ${latest.month} compared with ${previous.month}.`
      : previous
        ? `Revenue growth is positive, while maintaining momentum across reporting periods remains a key challenge.`
        : 'A single reporting period is available, so trend-related challenges cannot yet be assessed.';
    return `EXECUTIVE SUMMARY\n\nOVERALL BUSINESS PERFORMANCE\nThe dataset includes ${rows.length} records across ${metrics.monthly.length} reporting period${metrics.monthly.length === 1 ? '' : 's'}. Recorded revenue is ${money(metrics.total)} from ${metrics.orders.toLocaleString('en-IN')} orders, with an average order value of ${money(metrics.aov)}.\n\nREVENUE AND SALES SUMMARY\nRevenue ${growthText}. Total leads recorded: ${metrics.leads.toLocaleString('en-IN')}.\n\nKEY ACHIEVEMENTS\n• ${bestProduct ? `${bestProduct.name} is the top revenue contributor at ${money(bestProduct.revenue)}.` : 'No product-level achievement can be identified from the available data.'}\n• ${bestRegion ? `${bestRegion.name} leads regional revenue at ${money(bestRegion.revenue)}.` : 'Regional performance data is not available.'}\n\nBUSINESS CHALLENGES\n• ${challenge}\n• ${metrics.monthly.length < 2 ? 'More reporting periods are needed for meaningful trend comparisons.' : 'Continue monitoring period-to-period performance to identify emerging risks early.'}\n\nIMPORTANT OBSERVATIONS\n• Revenue and order totals are calculated from the uploaded records; missing numeric values are treated as zero.\n• ${metrics.products.length} products and ${metrics.regions.length} regions are represented.\n\nMANAGEMENT RECOMMENDATIONS\n1. Review the latest revenue movement and confirm its underlying sales drivers.\n2. Prioritize repeatable practices from the strongest product and region.\n3. Set a focused improvement plan for lower-performing products or regions.\n4. Review order value and lead trends monthly to track the impact of actions.`;
  }

  return `SALES INSIGHTS\n\nPERFORMANCE LEADERS\nBest-performing product: ${bestProduct ? `${bestProduct.name} — ${money(bestProduct.revenue)}` : 'Not available'}\nLowest-performing product: ${lowestProduct ? `${lowestProduct.name} — ${money(lowestProduct.revenue)}` : 'Not available'}\nBest-performing region: ${bestRegion ? `${bestRegion.name} — ${money(bestRegion.revenue)}` : 'Not available'}\n\nPRODUCT-WISE REVENUE COMPARISON\n${productLines}\n\nREGION-WISE SALES COMPARISON\n${regionLines}\n\nSALES IMPROVEMENT OPPORTUNITIES\n1. Examine the lowest-performing product's order volume and customer feedback before deciding whether to adjust its positioning or offer.\n2. Identify the sales and channel practices behind ${bestRegion?.name || 'the leading region'}'s results and test them in lower-performing regions.\n3. Track product and region revenue together with order volume each period to identify where targeted sales support could have the greatest impact.`;
}

function App() {
  const [initialStorage] = useState(readStoredDataset);
  const [dataset, setDataset] = useState(initialStorage.dataset);
  const rows = dataset.rows;
  const fileName = dataset.fileName;
  const [template, setTemplate] = useState(0);
  const [report, setReport] = useState('');
  const [reportEnabled, setReportEnabled] = useState(false);
  const [generating, setGenerating] = useState(false);
  const [notice, setNotice] = useState('');
  const [noticeType, setNoticeType] = useState('success');
  const [menu, setMenu] = useState(false);
  const [page, setPage] = useState('overview');
  const [periodFilter, setPeriodFilter] = useState('all');
  const [lastUpdated, setLastUpdated] = useState('Just now');
  const visibleRows = useMemo(() => periodFilter === 'all' ? rows : rows.filter(row => row.month === periodFilter), [rows, periodFilter]);

  const metrics = useMemo(() => {
    const total = visibleRows.reduce((sum, row) => sum + row.revenue, 0);
    const orders = visibleRows.reduce((sum, row) => sum + row.orders, 0);
    const leads = visibleRows.reduce((sum, row) => sum + row.leads, 0);
    const periods = new Map();
    const products = new Map();
    const regions = new Map();
    visibleRows.forEach(row => {
      if (row.month) {
        const period = periods.get(row.month) || { month: row.month, revenue: 0, firstSeen: periods.size };
        period.revenue += row.revenue;
        periods.set(row.month, period);
      }
      products.set(row.product, (products.get(row.product) || 0) + row.revenue);
      regions.set(row.region, (regions.get(row.region) || 0) + row.revenue);
    });
    const monthly = [...periods.values()].sort((a, b) => periodOrder(a.month, a.firstSeen) - periodOrder(b.month, b.firstSeen));
    const latest = monthly[monthly.length - 1]?.revenue || 0;
    const previous = monthly[monthly.length - 2]?.revenue || 0;
    const growth = previous ? ((latest - previous) / previous) * 100 : 0;
    const rank = values => [...values.entries()].map(([name, revenue]) => ({ name, revenue })).sort((a, b) => b.revenue - a.revenue);
    return {
      total, orders, leads, aov: orders ? total / orders : 0, monthly, growth,
      products: rank(products), regions: rank(regions),
    };
  }, [visibleRows]);

  useEffect(() => {
    if (!reportEnabled) return undefined;
    setGenerating(true);
    const timer = window.setTimeout(() => {
      setReport(makeReport(template, visibleRows, metrics));
      setGenerating(false);
    }, 180);
    return () => window.clearTimeout(timer);
  }, [reportEnabled, template, visibleRows, metrics]);

  function notify(message, type = 'success') {
    setNotice(message);
    setNoticeType(type);
    window.setTimeout(() => setNotice(''), 3200);
  }

  useEffect(() => {
    if (initialStorage.warning) notify(initialStorage.warning, 'error');
  }, []);

  async function uploadFile(file) {
    if (!file) return;
    if (!/\.(xlsx|xls|csv)$/i.test(file.name)) {
      notify('Unsupported file format. Choose an Excel (.xlsx, .xls) or CSV file.', 'error');
      return;
    }
    try {
      const workbook = XLSX.read(await file.arrayBuffer(), { type: 'array', cellDates: true });
      const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
      if (!firstSheet) throw new Error('The selected file does not contain a readable worksheet.');
      const rawRows = XLSX.utils.sheet_to_json(firstSheet, { defval: '' });
      if (!rawRows.length) throw new Error('The selected file has no data rows.');
      const headerMap = new Map(Object.keys(rawRows[0]).map(header => [normalizedHeader(header), header]));
      const findColumn = field => aliases[field].map(alias => headerMap.get(alias)).find(Boolean);
      const columns = Object.fromEntries(Object.keys(aliases).map(field => [field, findColumn(field)]));
      if (!columns.revenue) throw new Error('A Revenue column is required. Accepted names include Revenue, Sales, Amount, or Total Revenue.');
      const parsedRows = rawRows.map((raw, index) => {
        const cell = field => columns[field] ? raw[columns[field]] : '';
        const monthValue = cell('month');
        const month = monthValue instanceof Date
          ? monthValue.toLocaleDateString('en-US', { month: 'short', year: 'numeric' })
          : String(monthValue || '').trim() || 'Unspecified period';
        const row = {
          month,
          product: String(cell('product') || '').trim() || 'Unspecified product',
          region: String(cell('region') || '').trim() || 'Unspecified region',
          revenue: parseNumber(cell('revenue'), index + 2, 'Revenue'),
          orders: parseNumber(cell('orders'), index + 2, 'Orders'),
          leads: parseNumber(cell('leads'), index + 2, 'Leads'),
          conversion: parseNumber(cell('conversion'), index + 2, 'Conversion'),
        };
        return row;
      }).filter(row => row.revenue !== 0 || row.orders !== 0 || row.leads !== 0);
      if (!parsedRows.length) throw new Error('No usable records found. Add at least one non-empty Revenue, Orders, or Leads value.');
      const nextDataset = { rows: parsedRows, fileName: file.name };
      setDataset(nextDataset);
      setPeriodFilter('all');
      setLastUpdated('Just now');
      if (saveStoredDataset(nextDataset)) {
        notify(`Uploaded ${parsedRows.length} record${parsedRows.length === 1 ? '' : 's'}. Your uploaded data has been saved.`);
      } else {
        notify('Data was uploaded, but browser storage could not save it. It may not persist after refresh.', 'error');
      }
    } catch (error) {
      notify(error instanceof Error ? error.message : 'Could not read this file. Check its format and column values.', 'error');
    }
  }

  function upload(event) {
    const file = event.target.files?.[0];
    event.target.value = '';
    uploadFile(file);
  }

  function dropUpload(event) {
    event.preventDefault();
    uploadFile(event.dataTransfer.files?.[0]);
  }

  function downloadExcelTemplate() {
    const data = [['Month', 'Product', 'Region', 'Revenue', 'Orders', 'Leads', 'Conversion'], ...sample.map(row => [row.month, row.product, row.region, row.revenue, row.orders, row.leads, row.conversion])];
    const sheet = XLSX.utils.aoa_to_sheet(data);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, sheet, 'Monthly KPIs');
    XLSX.writeFile(workbook, 'monthly_kpi_template.xlsx');
    notify('Excel template downloaded.');
  }

  function downloadSampleCsv() {
    const csv = XLSX.utils.sheet_to_csv(XLSX.utils.json_to_sheet(sample));
    const url = URL.createObjectURL(new Blob([csv], { type: 'text/csv;charset=utf-8' }));
    const link = document.createElement('a');
    link.href = url;
    link.download = 'insightiq_sample_data.csv';
    link.click();
    URL.revokeObjectURL(url);
    notify('Sample dataset downloaded.');
  }

  function restoreSample() {
    const sampleDataset = { rows: sample, fileName: SAMPLE_FILE_NAME };
    setDataset(sampleDataset);
    setPeriodFilter('all');
    setLastUpdated('Just now');
    if (saveStoredDataset(sampleDataset)) {
      notify('Sample dataset restored and saved.');
    } else {
      notify('Sample data was restored, but browser storage could not be updated.', 'error');
    }
  }

  function downloadReport() {
    if (!report) return;
    const url = URL.createObjectURL(new Blob([report], { type: 'text/plain;charset=utf-8' }));
    const link = document.createElement('a');
    link.href = url;
    link.download = `${templates[template].name.toLowerCase().replaceAll(' ', '-')}-report.txt`;
    link.click();
    URL.revokeObjectURL(url);
    notify('Report downloaded.');
  }

  async function copy(text, label) {
    try {
      await navigator.clipboard.writeText(text);
      notify(`${label} copied to clipboard.`);
    } catch {
      notify('Clipboard access is unavailable in this browser.', 'error');
    }
  }

  const prompt = `${templates[template].prompt}\n\nData summary:\nRecords: ${visibleRows.length}\nReporting periods: ${metrics.monthly.length}\nTotal revenue: ${money(metrics.total)}\nTotal orders: ${metrics.orders}\nTotal leads: ${metrics.leads}\nAverage order value: ${money(metrics.aov)}\nLatest period revenue change: ${metrics.monthly.length > 1 ? `${metrics.growth.toFixed(1)}%` : 'Not available'}\nTop product: ${metrics.products[0]?.name || 'Not available'}\nTop region: ${metrics.regions[0]?.name || 'Not available'}\n\nPlease state assumptions and flag missing data.`;
  const templateInfo = templates[template];

  function navigate(nextPage) {
    setPage(nextPage);
    setMenu(false);
  }

  function renderDataPage() {
    const previewRows = rows;
    return <>
      <div className="hero"><div><div className="eyebrow">DATA WORKSPACE</div><h1>Data & templates<span> ✳</span></h1><p>Upload, inspect and manage the business data used in your dashboard and reports.</p></div><button className="download-btn" onClick={downloadExcelTemplate}><ArrowDownToLine size={16}/> Download Excel template</button></div>
      <label className="dropzone" onDrop={dropUpload} onDragOver={event=>event.preventDefault()}><span className="drop-icon"><Upload size={20}/></span><b>Drop your Excel or CSV file here</b><span>or <u>browse files</u> · .xlsx, .xls, .csv</span><small>Current dataset: {fileName} · {rows.length} records</small><input type="file" accept=".xlsx,.xls,.csv" onChange={upload}/></label>
      <div className="data-actions"><div><h2>Get started with sample data</h2><p>Download a sample dataset or restore the original example in the dashboard.</p></div><div className="action-buttons"><button className="outline-btn" onClick={downloadSampleCsv}><ArrowDownToLine size={15}/> Download sample CSV</button><button className="outline-btn" onClick={restoreSample}><RotateCcw size={15}/> Restore sample data</button></div></div>
      <div className="data-grid">
        <section className="panel"><div className="panel-head"><div><h3>Supported columns</h3><p>Column names are matched without regard to spaces or capitalization.</p></div><FileSpreadsheet size={19} color="#83a943"/></div><div className="column-list">{columnDefinitions.map(([name, description])=><div className="column-row" key={name}><b>{name}{['Leads', 'Conversion', 'Month', 'Product', 'Region', 'Orders'].includes(name) && <span className="optional">optional</span>}</b><span>{description}</span></div>)}</div><p className="data-help">Revenue is required. Orders, Leads, and Conversion can be left blank; blank numeric values are treated as zero. Each row represents one product/region/period record.</p></section>
        <section className="panel preview-panel"><div className="panel-head"><div><h3>Uploaded data preview</h3><p>{rows.length} records loaded · all records shown</p></div><span className="draft-badge">{fileName.length > 20 ? `${fileName.slice(0, 17)}…` : fileName}</span></div><div className={`table-wrap ${rows.length >= 100 ? 'table-wrap-large' : ''}`}><table><thead><tr><th>Month</th><th>Product</th><th>Region</th><th>Revenue</th><th>Orders</th></tr></thead><tbody>{previewRows.map((row, index)=><tr key={`${row.month}-${row.product}-${index}`}><td>{row.month}</td><td>{row.product}</td><td>{row.region}</td><td>{money(row.revenue)}</td><td>{row.orders.toLocaleString('en-IN')}</td></tr>)}</tbody></table></div></section>
      </div>
    </>;
  }

  function renderStudio() {
    return <>
      <div className="hero"><div><div className="eyebrow">REPORTING WORKSPACE</div><h1>Automation studio</h1><p>Choose a report format and create a data-backed draft for your team.</p></div><span className="updated-note"><span className="live-dot"/> Data updated {lastUpdated}</span></div>
      <div className="studio-grid"><section className="panel template-panel"><div className="panel-head"><div><h3>Report types</h3><p>Select the analysis that fits your audience.</p></div><WandSparkles size={19}/></div>{templates.map((item,index)=><button key={item.name} className={`template ${template===index?'selected':''}`} onClick={()=>setTemplate(index)} aria-pressed={template===index}><span className="radio">{template===index&&<Check size={12}/>}</span><span className="template-icon">{index===0?<TrendingUp size={17}/>:index===1?<BriefcaseBusiness size={17}/>:<ChartNoAxesCombined size={17}/>}</span><span><b>{item.name}</b><small>{item.description}</small></span><ChevronDown size={15}/></button>)}<div className="template-details"><b>{templateInfo.name} includes</b><ul>{templateInfo.includes.map(item=><li key={item}>{item}</li>)}</ul></div><button className="outline-btn full" onClick={()=>copy(prompt,'Reusable prompt')}><Clipboard size={15}/> Copy reusable AI prompt</button></section>
      <section className="panel generate-panel"><div className="panel-head"><div><h3>{templateInfo.name} draft</h3><p>Rule-generated from your current dataset.</p></div><span className="draft-badge">PREVIEW</span></div><div className="draft-preview">{generating?<div className="empty"><div className="empty-icon"><Sparkles size={22}/></div><b>Generating your report…</b><p>Analyzing the current dataset.</p></div>:report?<article className="report-document">{report.split('\n').map((line,index)=>!line?<div className="report-space" key={index}/>:index===0?<h2 className="report-title" key={index}>{line}</h2>:/^[A-Z][A-Z\s&—-]+$/.test(line)?<h3 className="report-heading" key={index}>{line}</h3>:/^(•|\d+\.)/.test(line)?<p className="report-point" key={index}>{line}</p>:<p className="report-copy" key={index}>{line}</p>)}</article>:<div className="empty"><div className="empty-icon"><Sparkles size={22}/></div><b>Your {templateInfo.name.toLowerCase()} will appear here</b><p>Generate this report to see insights based on your uploaded data.</p></div>}</div><div className="draft-actions"><button className="generate-btn" onClick={()=>setReportEnabled(true)} disabled={generating}><Sparkles size={16}/>{generating?'Generating…':templateInfo.button}</button>{report&&!generating&&<><button className="icon-btn" title="Download report" aria-label="Download report" onClick={downloadReport}><ArrowDownToLine size={17}/></button><button className="icon-btn" title="Copy report" aria-label="Copy report" onClick={()=>copy(report,'Report')}><Clipboard size={17}/></button></>}</div></section></div>
      <div className="footnote"><span><Sparkles size={14}/> Review before sharing</span><p>This is a rule-based report draft, not AI-generated content. Copy the reusable prompt into an AI assistant for AI-written narrative; verify all insights before sharing.</p></div>
    </>;
  }

  function renderOverview() {
    const hasGrowth = metrics.monthly.length > 1;
    return <>
      <div className="hero"><div><div className="eyebrow">BUSINESS INTELLIGENCE · {fileName}</div><h1>InsightIQ</h1><p>AI-Powered Business Reporting &amp; Analytics Platform</p></div><div className="hero-actions"><label className="period-control">Reporting period<select value={periodFilter} onChange={event=>setPeriodFilter(event.target.value)}><option value="all">All periods</option>{[...new Set(rows.map(row=>row.month))].map(period=><option key={period} value={period}>{period}</option>)}</select></label><label className="upload-button"><Upload size={15}/> Upload data<input type="file" accept=".xlsx,.xls,.csv" onChange={upload}/></label></div></div>
      <div className="overview-meta"><span><FileSpreadsheet size={14}/>{rows.length} records · {fileName}</span><span>Last updated {lastUpdated}</span></div>
      <div className="section-head"><div><div className="eyebrow">AT A GLANCE</div><h2>Performance snapshot</h2></div></div>
      <div className="metric-grid"><div className="metric"><div className="metric-top"><span>Total revenue</span><span className="metric-icon"><ArrowUpRight size={17}/></span></div><strong>{money(metrics.total)}</strong><small>{periodFilter==='all'?'Across all reporting periods':`For ${periodFilter}`}</small></div><div className="metric"><div className="metric-top"><span>Total orders</span><span className="metric-icon"><FileText size={17}/></span></div><strong>{metrics.orders.toLocaleString('en-IN')}</strong><small>Total recorded orders</small></div><div className="metric"><div className="metric-top"><span>Average order value</span><span className="metric-icon"><Activity size={17}/></span></div><strong>{money(metrics.aov)}</strong><small>Revenue divided by orders</small></div><div className="metric"><div className="metric-top"><span>Total leads</span><span className="metric-icon"><BarChart3 size={17}/></span></div><strong>{metrics.leads.toLocaleString('en-IN')}</strong><small>Recorded opportunities</small></div></div>
      <div className="dashboard-grid"><section className="panel chart-panel"><div className="panel-head"><div><h3>Monthly revenue trend</h3><p>Revenue performance across reporting periods</p></div><span className="tag">INR</span></div><div className="chart"><ResponsiveContainer width="100%" height="100%"><AreaChart data={metrics.monthly} margin={{top:12,right:8,left:0,bottom:0}}><defs><linearGradient id="revenueFill" x1="0" y1="0" x2="0" y2="1"><stop offset="0%" stopColor="#E58A48" stopOpacity={0.24}/><stop offset="95%" stopColor="#E58A48" stopOpacity={0}/></linearGradient></defs><CartesianGrid vertical={false} stroke="#E9E7E1"/><XAxis dataKey="month" axisLine={false} tickLine={false} tick={{fill:'#748093',fontSize:12}}/><YAxis axisLine={false} tickLine={false} tick={{fill:'#748093',fontSize:11}} tickFormatter={value=>`${Math.round(value/1000)}k`}/><Tooltip formatter={value=>money(value)} contentStyle={{border:'1px solid #e8e5de',borderRadius:3,fontSize:12}}/><Area type="monotone" dataKey="revenue" stroke="#17243A" strokeWidth={2.5} fill="url(#revenueFill)" activeDot={{r:5,fill:'#E58A48',stroke:'#fff',strokeWidth:2}}/></AreaChart></ResponsiveContainer></div></section>
      <section className="panel insight-panel"><div className="panel-head"><div><h3>Quick read</h3><p>Highlights from the numbers</p></div><span className="spark"><Sparkles size={17}/></span></div><div className="insight"><span className="insight-bullet green"/><div><b>Top contributor</b><p>{metrics.products[0]?.name || 'No product data'} leads with {money(metrics.products[0]?.revenue || 0)} revenue.</p></div></div><div className="insight"><span className="insight-bullet amber"/><div><b>Latest movement</b><p>{hasGrowth?`Revenue is ${metrics.growth>=0?'up':'down'} ${Math.abs(metrics.growth).toFixed(1)}% versus the previous period.`:'Upload at least two periods to compare revenue.'}</p></div></div><div className="insight"><span className="insight-bullet blue"/><div><b>Lead pipeline</b><p>{metrics.leads.toLocaleString('en-IN')} leads recorded in the current dataset.</p></div></div></section></div>
      <div className="comparison-grid"><section className="panel comparison-panel"><div className="panel-head"><div><h3>Product performance</h3><p>Revenue by product</p></div></div><div className="comparison-chart"><ResponsiveContainer width="100%" height="100%"><BarChart data={metrics.products.slice(0, 5)} layout="vertical" margin={{left: 5, right: 12}}><CartesianGrid horizontal={false} stroke="#E9E7E1"/><XAxis type="number" hide/><YAxis type="category" dataKey="name" width={90} axisLine={false} tickLine={false} tick={{fill:'#748093',fontSize:10}}/><Tooltip formatter={value=>money(value)}/><Bar dataKey="revenue" fill="#E58A48" radius={[0,2,2,0]}/></BarChart></ResponsiveContainer></div></section><section className="panel comparison-panel"><div className="panel-head"><div><h3>Region-wise sales</h3><p>Revenue by region</p></div></div><div className="comparison-chart"><ResponsiveContainer width="100%" height="100%"><BarChart data={metrics.regions.slice(0, 5)} layout="vertical" margin={{left: 5, right: 12}}><CartesianGrid horizontal={false} stroke="#E9E7E1"/><XAxis type="number" hide/><YAxis type="category" dataKey="name" width={90} axisLine={false} tickLine={false} tick={{fill:'#748093',fontSize:10}}/><Tooltip formatter={value=>money(value)}/><Bar dataKey="revenue" fill="#17243A" radius={[0,2,2,0]}/></BarChart></ResponsiveContainer></div></section></div>
    </>;
  }

  return <div className="app"><header className={`topbar ${menu?'menu-open':''}`}><button className="mobile-menu" onClick={()=>setMenu(!menu)} aria-label="Toggle navigation"><Menu/></button><button className="brand" onClick={()=>navigate('overview')}><span className="brandmark"><Sparkles size={17}/></span> InsightIQ<span className="branddot">.</span></button><nav className="top-nav"><button className={`nav ${page==='overview'?'active':''}`} onClick={()=>navigate('overview')}><BarChart3 size={16}/> Overview</button><button className={`nav ${page==='data'?'active':''}`} onClick={()=>navigate('data')}><FileSpreadsheet size={16}/> Data & templates</button><button className={`nav ${page==='reports'?'active':''}`} onClick={()=>navigate('reports')}><FileBarChart size={16}/> Reports</button></nav><div className="profile"><div className="avatar">MK</div><div><b>My workspace</b><small>Personal account</small></div><ChevronDown size={14}/></div></header><main className="main"><section className="content">{page==='overview'?renderOverview():page==='data'?renderDataPage():renderStudio()}</section></main>{notice&&<div className={`toast ${noticeType==='error'?'toast-error':''}`} role="status"><Check size={16}/>{notice}</div>}</div>;
}

createRoot(document.getElementById('root')).render(<App/>);
