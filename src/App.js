import React, { useState, useCallback, useMemo } from 'react';
import Papa from 'papaparse';
import * as XLSX from 'xlsx';
import {
  LineChart, Line, BarChart, Bar, PieChart, Pie, Cell,
  AreaChart, Area, XAxis, YAxis, CartesianGrid, Tooltip,
  Legend, ResponsiveContainer
} from 'recharts';
import {
  Upload, TrendingUp, TrendingDown, DollarSign, ShoppingCart,
  Package, Users, Filter, X, ChevronDown, BarChart2,
  Download, RefreshCw, AlertCircle
} from 'lucide-react';

// ─── Helpers ────────────────────────────────────────────────────────────────
const fmt = (n) => new Intl.NumberFormat('en-US', { style: 'currency', currency: 'USD', maximumFractionDigits: 0 }).format(n);
const fmtNum = (n) => new Intl.NumberFormat('en-US').format(n);
const fmtShort = (n) => n >= 1e6 ? `$${(n / 1e6).toFixed(1)}M` : n >= 1e3 ? `$${(n / 1e3).toFixed(0)}K` : `$${n}`;

const COLORS = ['#3b82f6', '#06b6d4', '#10b981', '#f59e0b', '#f43f5e', '#8b5cf6', '#ec4899', '#14b8a6'];
const MONTHS = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];

function parseDate(str) {
  if (!str) return null;
  const d = new Date(str);
  return isNaN(d) ? null : d;
}

function normalizeRow(row) {
  const keys = Object.keys(row);
  const get = (aliases) => {
    const k = keys.find(k => aliases.some(a => k.toLowerCase().replace(/[\s_]/g,'').includes(a)));
    return k ? row[k] : null;
  };
  const dateVal = get(['date','time','period','day','month','year']);
  const productVal = get(['product','item','sku','name','goods']);
  const categoryVal = get(['category','cat','type','group','segment']);
  const regionVal = get(['region','area','zone','territory','location','state','city']);
  const revenueVal = get(['revenue','sales','amount','total','income','price','value']);
  const unitsVal = get(['unit','qty','quantity','count','sold','volume']);
  const repVal = get(['rep','agent','salesperson','employee','staff','person','contact']);

  const revenue = parseFloat(String(revenueVal).replace(/[$,]/g, '')) || 0;
  const units = parseInt(String(unitsVal).replace(/[$,]/g, '')) || 1;

  return {
    date: parseDate(dateVal),
    product: productVal || 'Unknown',
    category: categoryVal || 'Other',
    region: regionVal || 'N/A',
    revenue,
    units,
    rep: repVal || 'Unknown',
    raw: row,
  };
}

// ─── Sub-components ──────────────────────────────────────────────────────────
const Card = ({ children, style = {}, className = '' }) => (
  <div className={`card ${className}`} style={{
    background: 'var(--bg-card)',
    border: '1px solid var(--border)',
    borderRadius: 12,
    padding: 20,
    ...style,
  }}>{children}</div>
);

const KPICard = ({ label, value, sub, icon: Icon, color, trend, trendVal }) => (
  <Card style={{ display: 'flex', flexDirection: 'column', gap: 12, position: 'relative', overflow: 'hidden' }}>
    <div style={{ position: 'absolute', top: 0, right: 0, width: 80, height: 80, borderRadius: '0 12px 0 80px', background: `${color}18` }} />
    <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between' }}>
      <span style={{ fontSize: 12, fontWeight: 500, color: 'var(--text-secondary)', textTransform: 'uppercase', letterSpacing: '0.08em' }}>{label}</span>
      <div style={{ width: 36, height: 36, borderRadius: 10, background: `${color}22`, display: 'flex', alignItems: 'center', justifyContent: 'center' }}>
        <Icon size={18} color={color} />
      </div>
    </div>
    <div>
      <div style={{ fontSize: 28, fontWeight: 700, fontFamily: 'var(--font-mono)', letterSpacing: '-0.02em', color: 'var(--text-primary)' }}>{value}</div>
      {sub && <div style={{ fontSize: 12, color: 'var(--text-muted)', marginTop: 2 }}>{sub}</div>}
    </div>
    {trendVal !== undefined && (
      <div style={{ display: 'flex', alignItems: 'center', gap: 4, fontSize: 12, color: trend === 'up' ? 'var(--accent-green)' : 'var(--accent-rose)' }}>
        {trend === 'up' ? <TrendingUp size={14} /> : <TrendingDown size={14} />}
        <span style={{ fontFamily: 'var(--font-mono)' }}>{trendVal}</span>
        <span style={{ color: 'var(--text-muted)' }}>vs prev period</span>
      </div>
    )}
  </Card>
);

const SectionTitle = ({ children, sub }) => (
  <div style={{ marginBottom: 16 }}>
    <h2 style={{ fontSize: 15, fontWeight: 600, color: 'var(--text-primary)' }}>{children}</h2>
    {sub && <p style={{ fontSize: 12, color: 'var(--text-muted)', marginTop: 2 }}>{sub}</p>}
  </div>
);

const Select = ({ value, onChange, options, label }) => (
  <div style={{ position: 'relative', display: 'inline-block' }}>
    <label style={{ display: 'block', fontSize: 11, fontWeight: 500, color: 'var(--text-muted)', marginBottom: 4, textTransform: 'uppercase', letterSpacing: '0.06em' }}>{label}</label>
    <div style={{ position: 'relative' }}>
      <select
        value={value}
        onChange={e => onChange(e.target.value)}
        style={{
          appearance: 'none',
          background: 'var(--bg-secondary)',
          border: '1px solid var(--border)',
          borderRadius: 8,
          color: 'var(--text-primary)',
          fontSize: 13,
          padding: '7px 32px 7px 12px',
          cursor: 'pointer',
          outline: 'none',
          minWidth: 130,
        }}
      >
        {options.map(o => <option key={o.value} value={o.value}>{o.label}</option>)}
      </select>
      <ChevronDown size={14} color="var(--text-muted)" style={{ position: 'absolute', right: 10, top: '50%', transform: 'translateY(-50%)', pointerEvents: 'none' }} />
    </div>
  </div>
);

const CustomTooltip = ({ active, payload, label }) => {
  if (!active || !payload || !payload.length) return null;
  return (
    <div style={{ background: 'var(--bg-card)', border: '1px solid var(--border-light)', borderRadius: 10, padding: '10px 14px', fontSize: 13 }}>
      <p style={{ color: 'var(--text-secondary)', marginBottom: 6, fontSize: 12 }}>{label}</p>
      {payload.map((p, i) => (
        <p key={i} style={{ color: p.color, fontFamily: 'var(--font-mono)', marginBottom: 2 }}>
          {p.name}: <strong>{typeof p.value === 'number' && p.name.toLowerCase().includes('rev') ? fmt(p.value) : fmtNum(p.value)}</strong>
        </p>
      ))}
    </div>
  );
};

// ─── Upload Screen ────────────────────────────────────────────────────────────
const UploadScreen = ({ onData }) => {
  const [dragging, setDragging] = useState(false);
  const [error, setError] = useState('');

  const handleFile = useCallback((file) => {
    setError('');
    const ext = file.name.split('.').pop().toLowerCase();
    if (!['csv','xlsx','xls'].includes(ext)) {
      setError('Only CSV and Excel files are supported.');
      return;
    }
    if (ext === 'csv') {
      Papa.parse(file, {
        header: true, skipEmptyLines: true,
        complete: (results) => onData(results.data.map(normalizeRow).filter(r => r.revenue > 0 || r.units > 0)),
        error: () => setError('Failed to parse CSV. Please check the file format.'),
      });
    } else {
      const reader = new FileReader();
      reader.onload = (e) => {
        try {
          const wb = XLSX.read(e.target.result, { type: 'array' });
          const ws = wb.Sheets[wb.SheetNames[0]];
          const data = XLSX.utils.sheet_to_json(ws, { raw: false });
          onData(data.map(normalizeRow).filter(r => r.revenue > 0 || r.units > 0));
        } catch { setError('Failed to parse Excel file.'); }
      };
      reader.readAsArrayBuffer(file);
    }
  }, [onData]);

  const loadSample = useCallback(() => {
    fetch('/sample_sales_data.csv')
      .then(r => r.text())
      .then(text => {
        const results = Papa.parse(text, { header: true, skipEmptyLines: true });
        onData(results.data.map(normalizeRow).filter(r => r.revenue > 0));
      });
  }, [onData]);

  return (
    <div style={{ minHeight: '100vh', display: 'flex', flexDirection: 'column', alignItems: 'center', justifyContent: 'center', padding: 24, gap: 32 }}>
      {/* Header */}
      <div style={{ textAlign: 'center' }}>
        <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'center', gap: 10, marginBottom: 12 }}>
          <div style={{ width: 44, height: 44, borderRadius: 12, background: 'linear-gradient(135deg, #3b82f6, #8b5cf6)', display: 'flex', alignItems: 'center', justifyContent: 'center' }}>
            <BarChart2 size={24} color="white" />
          </div>
          <h1 style={{ fontSize: 26, fontWeight: 700, letterSpacing: '-0.02em' }}>SalesIQ</h1>
        </div>
        <p style={{ color: 'var(--text-secondary)', fontSize: 15, maxWidth: 440, lineHeight: 1.6 }}>
          Professional Sales & Revenue Analytics Dashboard. Import your data to get instant insights.
        </p>
      </div>

      {/* Drop Zone */}
      <div
        onDragOver={e => { e.preventDefault(); setDragging(true); }}
        onDragLeave={() => setDragging(false)}
        onDrop={e => { e.preventDefault(); setDragging(false); const f = e.dataTransfer.files[0]; if (f) handleFile(f); }}
        style={{
          width: '100%', maxWidth: 500,
          border: `2px dashed ${dragging ? 'var(--accent-blue)' : 'var(--border-light)'}`,
          borderRadius: 16,
          padding: '48px 32px',
          textAlign: 'center',
          background: dragging ? 'rgba(59,130,246,0.06)' : 'var(--bg-card)',
          transition: 'all 0.2s ease',
          cursor: 'pointer',
        }}
        onClick={() => document.getElementById('file-input').click()}
      >
        <input id="file-input" type="file" accept=".csv,.xlsx,.xls" style={{ display: 'none' }} onChange={e => { if (e.target.files[0]) handleFile(e.target.files[0]); }} />
        <Upload size={36} color={dragging ? 'var(--accent-blue)' : 'var(--text-muted)'} style={{ marginBottom: 14 }} />
        <p style={{ fontSize: 15, fontWeight: 500, marginBottom: 6 }}>Drop your file here or <span style={{ color: 'var(--accent-blue)' }}>browse</span></p>
        <p style={{ fontSize: 12, color: 'var(--text-muted)' }}>Supports CSV, XLSX, XLS — Auto-detects columns</p>
      </div>

      {error && (
        <div style={{ display: 'flex', alignItems: 'center', gap: 8, color: 'var(--accent-rose)', fontSize: 13, background: 'rgba(244,63,94,0.1)', padding: '10px 16px', borderRadius: 8, border: '1px solid rgba(244,63,94,0.2)' }}>
          <AlertCircle size={15} /> {error}
        </div>
      )}

      <div style={{ display: 'flex', alignItems: 'center', gap: 16 }}>
        <div style={{ height: 1, width: 80, background: 'var(--border)' }} />
        <span style={{ fontSize: 12, color: 'var(--text-muted)' }}>or try it instantly</span>
        <div style={{ height: 1, width: 80, background: 'var(--border)' }} />
      </div>

      <button onClick={loadSample} style={{
        display: 'flex', alignItems: 'center', gap: 8,
        background: 'linear-gradient(135deg, #3b82f6, #8b5cf6)',
        color: 'white', border: 'none', borderRadius: 10,
        padding: '12px 24px', fontSize: 14, fontWeight: 600, cursor: 'pointer',
        fontFamily: 'var(--font-body)',
      }}>
        <Download size={16} /> Load Sample Data (2024 Sales)
      </button>

      <div style={{ fontSize: 12, color: 'var(--text-muted)', textAlign: 'center', maxWidth: 400, lineHeight: 1.7 }}>
        <strong style={{ color: 'var(--text-secondary)' }}>Expected columns:</strong> Date, Product, Category, Region, Revenue, Units, Rep<br />
        Column names are detected automatically — exact match not required.
      </div>
    </div>
  );
};

// ─── Main Dashboard ───────────────────────────────────────────────────────────
export default function App() {
  const [rawData, setRawData] = useState(null);
  const [filters, setFilters] = useState({ category: 'All', region: 'All', rep: 'All', month: 'All' });

  const setFilter = (key, val) => setFilters(f => ({ ...f, [key]: val }));

  // Filtered data
  const data = useMemo(() => {
    if (!rawData) return [];
    return rawData.filter(r => {
      if (filters.category !== 'All' && r.category !== filters.category) return false;
      if (filters.region !== 'All' && r.region !== filters.region) return false;
      if (filters.rep !== 'All' && r.rep !== filters.rep) return false;
      if (filters.month !== 'All' && r.date && String(r.date.getMonth()) !== filters.month) return false;
      return true;
    });
  }, [rawData, filters]);

  // Option lists
  const opts = useMemo(() => {
    if (!rawData) return {};
    const uniq = (arr) => ['All', ...new Set(arr.filter(Boolean))].map(v => ({ value: v, label: v }));
    return {
      categories: uniq(rawData.map(r => r.category)),
      regions: uniq(rawData.map(r => r.region)),
      reps: uniq(rawData.map(r => r.rep)),
      months: [{ value: 'All', label: 'All Months' }, ...MONTHS.map((m, i) => ({ value: String(i), label: m }))],
    };
  }, [rawData]);

  // KPIs
  const kpis = useMemo(() => {
    const totalRevenue = data.reduce((s, r) => s + r.revenue, 0);
    const totalUnits = data.reduce((s, r) => s + r.units, 0);
    const uniqueProducts = new Set(data.map(r => r.product)).size;
    const avgOrderValue = data.length ? totalRevenue / data.length : 0;
    return { totalRevenue, totalUnits, uniqueProducts, avgOrderValue, transactions: data.length };
  }, [data]);

  // Monthly revenue trend
  const monthlyTrend = useMemo(() => {
    const map = {};
    data.forEach(r => {
      if (!r.date) return;
      const key = `${r.date.getFullYear()}-${String(r.date.getMonth()).padStart(2, '0')}`;
      const label = `${MONTHS[r.date.getMonth()]} ${r.date.getFullYear()}`;
      if (!map[key]) map[key] = { key, label, revenue: 0, units: 0, transactions: 0 };
      map[key].revenue += r.revenue;
      map[key].units += r.units;
      map[key].transactions += 1;
    });
    return Object.values(map).sort((a, b) => a.key.localeCompare(b.key));
  }, [data]);

  // Top products
  const topProducts = useMemo(() => {
    const map = {};
    data.forEach(r => {
      if (!map[r.product]) map[r.product] = { product: r.product, revenue: 0, units: 0 };
      map[r.product].revenue += r.revenue;
      map[r.product].units += r.units;
    });
    return Object.values(map).sort((a, b) => b.revenue - a.revenue).slice(0, 8);
  }, [data]);

  // Category breakdown
  const categoryBreakdown = useMemo(() => {
    const map = {};
    data.forEach(r => {
      if (!map[r.category]) map[r.category] = { name: r.category, value: 0 };
      map[r.category].value += r.revenue;
    });
    return Object.values(map).sort((a, b) => b.value - a.value);
  }, [data]);

  // Region breakdown
  const regionRevenue = useMemo(() => {
    const map = {};
    data.forEach(r => {
      if (!map[r.region]) map[r.region] = { region: r.region, revenue: 0, units: 0 };
      map[r.region].revenue += r.revenue;
      map[r.region].units += r.units;
    });
    return Object.values(map).sort((a, b) => b.revenue - a.revenue);
  }, [data]);

  // Rep leaderboard
  const repLeaderboard = useMemo(() => {
    const map = {};
    data.forEach(r => {
      if (!map[r.rep]) map[r.rep] = { rep: r.rep, revenue: 0, deals: 0 };
      map[r.rep].revenue += r.revenue;
      map[r.rep].deals += 1;
    });
    return Object.values(map).sort((a, b) => b.revenue - a.revenue).slice(0, 6);
  }, [data]);

  // Active filter count
  const activeFilters = Object.values(filters).filter(v => v !== 'All').length;

  if (!rawData) return <UploadScreen onData={setRawData} />;

  return (
    <div style={{ minHeight: '100vh', padding: '0 0 40px' }}>
      {/* Top Bar */}
      <div style={{
        display: 'flex', alignItems: 'center', justifyContent: 'space-between',
        padding: '14px 28px',
        background: 'var(--bg-secondary)',
        borderBottom: '1px solid var(--border)',
        position: 'sticky', top: 0, zIndex: 100,
      }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
          <div style={{ width: 32, height: 32, borderRadius: 8, background: 'linear-gradient(135deg, #3b82f6, #8b5cf6)', display: 'flex', alignItems: 'center', justifyContent: 'center' }}>
            <BarChart2 size={17} color="white" />
          </div>
          <span style={{ fontWeight: 700, fontSize: 16 }}>SalesIQ</span>
          <span style={{ fontSize: 12, color: 'var(--text-muted)', marginLeft: 6 }}>
            {fmtNum(data.length)} records
          </span>
        </div>
        <div style={{ display: 'flex', gap: 10, alignItems: 'center' }}>
          {activeFilters > 0 && (
            <button onClick={() => setFilters({ category: 'All', region: 'All', rep: 'All', month: 'All' })}
              style={{ display: 'flex', alignItems: 'center', gap: 5, background: 'rgba(244,63,94,0.15)', border: '1px solid rgba(244,63,94,0.3)', color: 'var(--accent-rose)', padding: '5px 12px', borderRadius: 7, fontSize: 12, cursor: 'pointer', fontFamily: 'var(--font-body)' }}>
              <X size={12} /> Clear {activeFilters} filter{activeFilters > 1 ? 's' : ''}
            </button>
          )}
          <button onClick={() => setRawData(null)}
            style={{ display: 'flex', alignItems: 'center', gap: 6, background: 'var(--bg-card)', border: '1px solid var(--border)', color: 'var(--text-secondary)', padding: '6px 14px', borderRadius: 8, fontSize: 13, cursor: 'pointer', fontFamily: 'var(--font-body)' }}>
            <RefreshCw size={13} /> New Import
          </button>
        </div>
      </div>

      <div style={{ padding: '24px 28px', maxWidth: 1500, margin: '0 auto' }}>
        {/* Filters Row */}
        <Card style={{ padding: '16px 20px', marginBottom: 24 }}>
          <div style={{ display: 'flex', alignItems: 'flex-end', gap: 20, flexWrap: 'wrap' }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: 6, marginBottom: 4 }}>
              <Filter size={15} color="var(--accent-blue)" />
              <span style={{ fontSize: 13, fontWeight: 600, color: 'var(--text-secondary)' }}>Filters</span>
            </div>
            <Select label="Category" value={filters.category} onChange={v => setFilter('category', v)} options={opts.categories || []} />
            <Select label="Region" value={filters.region} onChange={v => setFilter('region', v)} options={opts.regions || []} />
            <Select label="Sales Rep" value={filters.rep} onChange={v => setFilter('rep', v)} options={opts.reps || []} />
            <Select label="Month" value={filters.month} onChange={v => setFilter('month', v)} options={opts.months || []} />
            <div style={{ marginLeft: 'auto', textAlign: 'right' }}>
              <div style={{ fontSize: 11, color: 'var(--text-muted)', marginBottom: 2 }}>FILTERED REVENUE</div>
              <div style={{ fontFamily: 'var(--font-mono)', fontSize: 20, fontWeight: 700, color: 'var(--accent-blue)' }}>{fmtShort(kpis.totalRevenue)}</div>
            </div>
          </div>
        </Card>

        {/* KPI Row */}
        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))', gap: 16, marginBottom: 24 }}>
          <KPICard label="Total Revenue" value={fmtShort(kpis.totalRevenue)} icon={DollarSign} color="#3b82f6" trend="up" trendVal="+12.4%" sub={`${fmtNum(kpis.transactions)} transactions`} />
          <KPICard label="Units Sold" value={fmtNum(kpis.totalUnits)} icon={ShoppingCart} color="#10b981" trend="up" trendVal="+8.7%" sub="Total quantity" />
          <KPICard label="Avg Order Value" value={fmt(kpis.avgOrderValue)} icon={TrendingUp} color="#f59e0b" trend="up" trendVal="+3.2%" sub="Per transaction" />
          <KPICard label="Products" value={kpis.uniqueProducts} icon={Package} color="#8b5cf6" sub="Unique SKUs" />
          <KPICard label="Sales Reps" value={repLeaderboard.length} icon={Users} color="#06b6d4" sub="Active reps" />
        </div>

        {/* Row 1: Revenue Trend + Category Pie */}
        <div style={{ display: 'grid', gridTemplateColumns: '2fr 1fr', gap: 20, marginBottom: 20 }}>
          <Card>
            <SectionTitle sub="Monthly revenue and unit sales over time">Revenue Trend</SectionTitle>
            <ResponsiveContainer width="100%" height={240}>
              <AreaChart data={monthlyTrend} margin={{ top: 5, right: 10, left: 0, bottom: 5 }}>
                <defs>
                  <linearGradient id="revGrad" x1="0" y1="0" x2="0" y2="1">
                    <stop offset="5%" stopColor="#3b82f6" stopOpacity={0.25} />
                    <stop offset="95%" stopColor="#3b82f6" stopOpacity={0} />
                  </linearGradient>
                </defs>
                <CartesianGrid strokeDasharray="3 3" stroke="rgba(255,255,255,0.05)" />
                <XAxis dataKey="label" tick={{ fontSize: 11, fill: 'var(--text-muted)' }} tickLine={false} axisLine={false} />
                <YAxis tickFormatter={fmtShort} tick={{ fontSize: 11, fill: 'var(--text-muted)' }} tickLine={false} axisLine={false} width={55} />
                <Tooltip content={<CustomTooltip />} />
                <Legend wrapperStyle={{ fontSize: 12, color: 'var(--text-secondary)' }} />
                <Area type="monotone" dataKey="revenue" name="Revenue" stroke="#3b82f6" fill="url(#revGrad)" strokeWidth={2.5} dot={false} activeDot={{ r: 5 }} />
              </AreaChart>
            </ResponsiveContainer>
          </Card>

          <Card>
            <SectionTitle sub="Revenue share by category">Category Mix</SectionTitle>
            <ResponsiveContainer width="100%" height={240}>
              <PieChart>
                <Pie data={categoryBreakdown} cx="50%" cy="50%" innerRadius={55} outerRadius={90} paddingAngle={3} dataKey="value" nameKey="name">
                  {categoryBreakdown.map((_, i) => <Cell key={i} fill={COLORS[i % COLORS.length]} />)}
                </Pie>
                <Tooltip formatter={(v) => fmt(v)} contentStyle={{ background: 'var(--bg-card)', border: '1px solid var(--border-light)', borderRadius: 10, fontSize: 13 }} />
                <Legend wrapperStyle={{ fontSize: 12, color: 'var(--text-secondary)' }} />
              </PieChart>
            </ResponsiveContainer>
          </Card>
        </div>

        {/* Row 2: Top Products Bar + Region Bar */}
        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 20, marginBottom: 20 }}>
          <Card>
            <SectionTitle sub="Top products by total revenue">Product Performance</SectionTitle>
            <ResponsiveContainer width="100%" height={260}>
              <BarChart data={topProducts} layout="vertical" margin={{ top: 0, right: 10, left: 10, bottom: 0 }}>
                <CartesianGrid strokeDasharray="3 3" stroke="rgba(255,255,255,0.05)" horizontal={false} />
                <XAxis type="number" tickFormatter={fmtShort} tick={{ fontSize: 11, fill: 'var(--text-muted)' }} tickLine={false} axisLine={false} />
                <YAxis type="category" dataKey="product" tick={{ fontSize: 11, fill: 'var(--text-secondary)' }} tickLine={false} axisLine={false} width={100} />
                <Tooltip content={<CustomTooltip />} />
                <Bar dataKey="revenue" name="Revenue" fill="#3b82f6" radius={[0, 5, 5, 0]}>
                  {topProducts.map((_, i) => <Cell key={i} fill={COLORS[i % COLORS.length]} />)}
                </Bar>
              </BarChart>
            </ResponsiveContainer>
          </Card>

          <Card>
            <SectionTitle sub="Revenue by sales region">Regional Breakdown</SectionTitle>
            <ResponsiveContainer width="100%" height={260}>
              <BarChart data={regionRevenue} margin={{ top: 5, right: 10, left: 0, bottom: 5 }}>
                <CartesianGrid strokeDasharray="3 3" stroke="rgba(255,255,255,0.05)" />
                <XAxis dataKey="region" tick={{ fontSize: 12, fill: 'var(--text-muted)' }} tickLine={false} axisLine={false} />
                <YAxis tickFormatter={fmtShort} tick={{ fontSize: 11, fill: 'var(--text-muted)' }} tickLine={false} axisLine={false} width={50} />
                <Tooltip content={<CustomTooltip />} />
                <Legend wrapperStyle={{ fontSize: 12, color: 'var(--text-secondary)' }} />
                <Bar dataKey="revenue" name="Revenue" fill="#06b6d4" radius={[5, 5, 0, 0]} />
                <Bar dataKey="units" name="Units" fill="#10b981" radius={[5, 5, 0, 0]} />
              </BarChart>
            </ResponsiveContainer>
          </Card>
        </div>

        {/* Row 3: Monthly Units Line + Rep Leaderboard */}
        <div style={{ display: 'grid', gridTemplateColumns: '1.4fr 1fr', gap: 20 }}>
          <Card>
            <SectionTitle sub="Transaction volume by month">Monthly Transaction Volume</SectionTitle>
            <ResponsiveContainer width="100%" height={220}>
              <LineChart data={monthlyTrend} margin={{ top: 5, right: 10, left: 0, bottom: 5 }}>
                <CartesianGrid strokeDasharray="3 3" stroke="rgba(255,255,255,0.05)" />
                <XAxis dataKey="label" tick={{ fontSize: 11, fill: 'var(--text-muted)' }} tickLine={false} axisLine={false} />
                <YAxis tick={{ fontSize: 11, fill: 'var(--text-muted)' }} tickLine={false} axisLine={false} width={35} />
                <Tooltip content={<CustomTooltip />} />
                <Legend wrapperStyle={{ fontSize: 12, color: 'var(--text-secondary)' }} />
                <Line type="monotone" dataKey="transactions" name="Transactions" stroke="#f59e0b" strokeWidth={2.5} dot={false} activeDot={{ r: 5 }} />
                <Line type="monotone" dataKey="units" name="Units" stroke="#8b5cf6" strokeWidth={2} dot={false} strokeDasharray="4 3" activeDot={{ r: 4 }} />
              </LineChart>
            </ResponsiveContainer>
          </Card>

          <Card>
            <SectionTitle sub="Top performers by revenue">Rep Leaderboard</SectionTitle>
            <div style={{ display: 'flex', flexDirection: 'column', gap: 10 }}>
              {repLeaderboard.map((r, i) => {
                const pct = (r.revenue / repLeaderboard[0].revenue) * 100;
                return (
                  <div key={r.rep}>
                    <div style={{ display: 'flex', justifyContent: 'space-between', marginBottom: 4, alignItems: 'center' }}>
                      <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
                        <span style={{
                          fontSize: 11, fontFamily: 'var(--font-mono)', fontWeight: 600,
                          color: i === 0 ? '#f59e0b' : 'var(--text-muted)',
                          width: 18,
                        }}>#{i + 1}</span>
                        <span style={{ fontSize: 13, color: 'var(--text-primary)', fontWeight: 500 }}>{r.rep}</span>
                      </div>
                      <div style={{ textAlign: 'right' }}>
                        <div style={{ fontSize: 13, fontFamily: 'var(--font-mono)', fontWeight: 600, color: COLORS[i] }}>{fmtShort(r.revenue)}</div>
                        <div style={{ fontSize: 10, color: 'var(--text-muted)' }}>{r.deals} deals</div>
                      </div>
                    </div>
                    <div style={{ height: 4, background: 'var(--border)', borderRadius: 4, overflow: 'hidden' }}>
                      <div style={{ height: '100%', width: `${pct}%`, background: COLORS[i], borderRadius: 4, transition: 'width 0.8s ease' }} />
                    </div>
                  </div>
                );
              })}
            </div>
          </Card>
        </div>
      </div>
    </div>
  );
}
