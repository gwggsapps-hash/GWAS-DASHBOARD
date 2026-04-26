import React, { useState, useMemo, useCallback, useRef } from "react";
import Papa from "papaparse";
import {
  BarChart, Bar, XAxis, YAxis, Tooltip, ResponsiveContainer,
  CartesianGrid, PieChart, Pie, Cell, Legend, AreaChart, Area,
} from "recharts";
import {
  Upload, Wrench, Users, Car, HardHat, TrendingUp, Award,
  Gauge, RefreshCw, Download, Search, Filter, ChevronLeft,
  ChevronRight, FileSpreadsheet, FileText, X, CheckCircle2,
  Activity, Eye, Phone, MapPin, Mail,
} from "lucide-react";

// ── XLSX via window (loaded from CDN in index.html) ────────────────────────
function makeXLSX(filename, sheets) {
  const XLSX = window.XLSX;
  if (!XLSX) { alert("Excel library not loaded yet. Please wait a moment and try again."); return; }
  const wb = XLSX.utils.book_new();
  sheets.forEach(({ name, data }) => {
    if (!data || !data.length) return;
    const ws = Array.isArray(data[0])
      ? XLSX.utils.aoa_to_sheet(data)
      : XLSX.utils.json_to_sheet(data);
    XLSX.utils.book_append_sheet(wb, ws, name.slice(0, 31));
  });
  XLSX.writeFile(wb, filename);
}

// ── Brand ──────────────────────────────────────────────────────────────────
const B = {
  red: "#C8102E", redDark: "#9A0E26", redLight: "#E63946",
  navy: "#0F1B2D", navyMid: "#1F2D43",
  cream: "#FAF7F2", white: "#FFFFFF",
  border: "#E8E5E0", borderDark: "#D4D0C8",
  gold: "#D4A017", text: "#1A2332", mute: "#6B7280",
};

const CO = {
  name: "Gulf Way Auto Service LLC",
  address: "5 4a St, Ras Al Khor Industrial Area 1, Dubai, UAE",
  phone: "+971 50 605 0030",
  hotline: "800 GULFWAY",
  email: "enquiry@gwauto.ae",
  website: "gwauto.ae",
  hours: "Mon - Sat: 8:00 AM - 7:00 PM",
};

// ── Helpers ────────────────────────────────────────────────────────────────
const clean = (v) =>
  v == null || String(v).trim() === "" || String(v).trim().toUpperCase() === "NULL"
    ? "" : String(v).trim();

const fmt = (n) =>
  n == null || n === "" ? "-" : Number(n).toLocaleString("en-US");

const dateStr = () => new Date().toISOString().slice(0, 10);

const safeFile = (s) => String(s).replace(/[^a-z0-9]/gi, "_").slice(0, 28);

function normalizeRow(row) {
  return {
    tokenNo:  clean(row.id             || row.token    || ""),
    customer: clean(row.custom_field_1 || row.customer || ""),
    vehicle:  clean(row.custom_field_2 || row.vehicle  || ""),
    crew:     clean(row.custom_field_3 || row.crew     || ""),
    reading:  clean(row.custom_field_4 || row.reading  || ""),
  };
}

// ── Mileage buckets ────────────────────────────────────────────────────────
const BUCKETS = [
  { key: "0-25k",   label: "0 - 25,000 km",      min: 0,      max: 25000,    color: "#0F6B2F" },
  { key: "25-50k",  label: "25,000 - 50,000 km",  min: 25000,  max: 50000,    color: "#1F6FA8" },
  { key: "50-75k",  label: "50,000 - 75,000 km",  min: 50000,  max: 75000,    color: "#D4A017" },
  { key: "75-100k", label: "75,000 - 100,000 km", min: 75000,  max: 100000,   color: "#D86A1F" },
  { key: "100k+",   label: "Above 100,000 km",     min: 100000, max: Infinity, color: "#C8102E" },
];

function bucketFor(km) {
  return BUCKETS.find((b) => km >= b.min && km < b.max) || BUCKETS[0];
}

// ── Vehicle index (one row per vehicle, deduped) ───────────────────────────
function buildVIndex(rows) {
  const map = new Map();
  rows.forEach((r) => {
    if (!r.vehicle) return;
    const km = parseFloat(r.reading) || 0;
    if (!map.has(r.vehicle)) {
      map.set(r.vehicle, {
        vehicle: r.vehicle, maxKm: km, latest: r, visits: 1,
        customers: new Set(r.customer ? [r.customer] : []),
        crews:     new Set(r.crew     ? [r.crew]     : []),
        history:   [r],
      });
    } else {
      const v = map.get(r.vehicle);
      v.visits++;
      if (r.customer) v.customers.add(r.customer);
      if (r.crew)     v.crews.add(r.crew);
      v.history.push(r);
      if (km > v.maxKm) { v.maxKm = km; v.latest = r; }
    }
  });
  return Array.from(map.values()).map((v) => ({
    ...v, customers: [...v.customers], crews: [...v.crews],
  }));
}

// ── KPI computation ────────────────────────────────────────────────────────
function computeKpis(rows) {
  const valid = rows.filter((r) => r.customer || r.vehicle || r.crew || r.reading);
  const total = valid.length;

  const custs = valid.map((r) => r.customer).filter(Boolean);
  const vehs  = valid.map((r) => r.vehicle).filter(Boolean);
  const crews = valid.map((r) => r.crew).filter(Boolean);

  const uCusts = new Set(custs).size;
  const uVehs  = new Set(vehs).size;
  const uCrew  = new Set(crews).size;

  const crewMap = {};
  crews.forEach((c) => (crewMap[c] = (crewMap[c] || 0) + 1));
  const crewSorted = Object.entries(crewMap).sort((a, b) => b[1] - a[1]);
  const topCrew = crewSorted[0] || ["--", 0];

  const custMap = {};
  custs.forEach((c) => (custMap[c] = (custMap[c] || 0) + 1));
  const custSorted = Object.entries(custMap).sort((a, b) => b[1] - a[1]);
  const topCust = custSorted[0] || ["--", 0];

  const kms = valid.map((r) => parseFloat(r.reading)).filter((n) => !isNaN(n) && n > 0);
  const avgKm  = kms.length ? Math.round(kms.reduce((a, b) => a + b, 0) / kms.length) : 0;
  const maxKm  = kms.length ? Math.max(...kms) : 0;
  const completion = total ? Math.round((kms.length / total) * 1000) / 10 : 0;
  const repeatRate = uCusts
    ? Math.round((Object.values(custMap).filter((c) => c > 1).length / uCusts) * 1000) / 10
    : 0;

  const vIndex = buildVIndex(valid);
  const buckets = BUCKETS.map((b) => ({
    ...b,
    vehicles: vIndex.filter((v) => v.maxKm >= b.min && v.maxKm < b.max),
  }));

  // Timeline: 12 periods by token number
  const nums = valid.map((r) => parseInt(r.tokenNo)).filter((n) => !isNaN(n)).sort((a, b) => a - b);
  const timeline = [];
  if (nums.length) {
    const mn = nums[0], mx = nums[nums.length - 1], span = (mx - mn) || 1;
    for (let i = 0; i < 12; i++) {
      const lo = mn + (span / 12) * i;
      const hi = mn + (span / 12) * (i + 1);
      timeline.push({
        period: "P" + (i + 1),
        range: Math.round(lo) + "-" + Math.round(hi),
        jobs: nums.filter((t) => t >= lo && (i === 11 ? t <= hi : t < hi)).length,
      });
    }
  }

  return { total, uCusts, uVehs, uCrew, topCrew, topCust, avgKm, maxKm,
           completion, repeatRate, crewSorted, custSorted, kms, buckets,
           timeline, valid, vIndex };
}

// ── PDF letterhead (opens new window → print → Save as PDF) ───────────────
function openPDF(vehicle, history) {
  const win = window.open("", "_blank", "width=900,height=1100");
  if (!win) { alert("Please allow pop-ups to open the PDF report."); return; }

  const today = new Date().toLocaleDateString("en-GB",
    { day: "2-digit", month: "long", year: "numeric" });

  const sorted  = [...history].sort((a, b) => parseInt(a.tokenNo) - parseInt(b.tokenNo));
  const custs   = [...new Set(history.map((h) => h.customer).filter(Boolean))];
  const crews   = [...new Set(history.map((h) => h.crew).filter(Boolean))];
  const kms     = history.map((h) => parseFloat(h.reading)).filter((n) => !isNaN(n) && n > 0);
  const minKm   = kms.length ? Math.min(...kms) : null;
  const maxKm   = kms.length ? Math.max(...kms) : null;
  const dist    = minKm !== null && maxKm !== null && maxKm > minKm ? maxKm - minKm : null;

  const rows = sorted.map((h, i) => `
    <tr>
      <td>${i + 1}</td>
      <td class="mo"><b style="color:#C8102E">#${h.tokenNo || "-"}</b></td>
      <td>${h.customer || "<i style='color:#9CA3AF'>Not recorded</i>"}</td>
      <td>${h.crew ? `<span class="tag">${h.crew}</span>` : "-"}</td>
      <td class="r mo"><b>${h.reading ? fmt(parseInt(h.reading)) : "-"}</b></td>
    </tr>`).join("");

  win.document.write(`<!DOCTYPE html><html><head><meta charset="utf-8"/>
<title>Service History - ${vehicle}</title>
<style>
  @page{size:A4;margin:0}*{box-sizing:border-box;margin:0;padding:0}
  body{font-family:'Helvetica Neue',Arial,sans-serif;color:#1A2332;background:#fff}
  .page{width:210mm;min-height:297mm;padding:16mm 14mm;position:relative}
  .lh{display:flex;justify-content:space-between;align-items:flex-start;padding-bottom:12px;border-bottom:4px solid #C8102E}
  .mark{width:56px;height:56px;background:#C8102E;color:#fff;display:flex;align-items:center;justify-content:center;font-family:Georgia,serif;font-weight:900;font-size:26px;box-shadow:4px 4px 0 #0F1B2D;flex-shrink:0}
  .brand{display:flex;align-items:center;gap:12px}
  .bname{font-family:Georgia,serif;font-size:19px;font-weight:900;color:#0F1B2D}
  .btag{font-size:9px;letter-spacing:3px;color:#C8102E;text-transform:uppercase;margin-top:3px;font-weight:700}
  .contact{text-align:right;font-size:10px;color:#4B5563;line-height:1.65}
  .contact b{color:#0F1B2D}
  .dtitle{margin-top:20px;padding:12px 15px;background:#0F1B2D;color:#fff;display:flex;justify-content:space-between;align-items:center}
  .dtitle h1{font-size:14px;font-weight:700;letter-spacing:2px;text-transform:uppercase}
  .dno{font-size:9.5px;color:#FAD9DF;letter-spacing:1px}
  .vb{margin-top:14px;padding:15px 17px;background:linear-gradient(90deg,#FAF7F2,#fff);border:1px solid #E8E5E0;border-left:6px solid #C8102E;display:flex;justify-content:space-between;align-items:center}
  .vlab{font-size:9px;letter-spacing:2px;color:#6B7280;text-transform:uppercase}
  .vnum{font-family:'Courier New',monospace;font-size:28px;font-weight:900;color:#0F1B2D;letter-spacing:2px;margin-top:2px}
  .vstats{display:flex;gap:28px}
  .sv{font-family:'Courier New',monospace;font-size:19px;font-weight:900;color:#C8102E}
  .ig{margin-top:12px;display:grid;grid-template-columns:1fr 1fr;border:1px solid #E8E5E0}
  .ic{padding:10px 13px;border-right:1px solid #E8E5E0;border-bottom:1px solid #E8E5E0}
  .ic:nth-child(2n){border-right:none}.ic:nth-last-child(-n+2){border-bottom:none}
  .il{font-size:8px;letter-spacing:1.5px;color:#6B7280;text-transform:uppercase;margin-bottom:3px}
  .iv{font-size:11px;color:#0F1B2D;font-weight:600}
  .sh{margin-top:18px;padding-bottom:5px;border-bottom:2px solid #C8102E;font-size:11px;letter-spacing:2px;color:#0F1B2D;text-transform:uppercase;font-weight:700}
  table{width:100%;border-collapse:collapse;margin-top:8px;font-size:11px}
  thead th{background:#0F1B2D;color:#fff;text-align:left;padding:8px 9px;font-size:9px;letter-spacing:1px;text-transform:uppercase;font-weight:700}
  thead th.r{text-align:right}
  tbody td{padding:7px 9px;border-bottom:1px solid #E8E5E0}
  tbody td.mo{font-family:'Courier New',monospace}
  tbody td.r{text-align:right}
  tbody tr:nth-child(even) td{background:#FAF7F2}
  .tag{display:inline-block;padding:1px 6px;background:#FFEAEC;color:#9A0E26;font-family:'Courier New',monospace;font-size:10px;font-weight:700}
  .note{margin-top:11px;padding:9px 11px;background:#FAF7F2;border-left:3px solid #D4A017;font-size:9.5px;color:#6B5A2C;line-height:1.6}
  .foot{margin-top:18px;border-top:2px solid #C8102E;padding-top:8px;display:flex;justify-content:space-between;font-size:8.5px;color:#6B7280}
  .bar{position:fixed;top:12px;right:12px;display:flex;gap:8px;z-index:99}
  .bar button{padding:9px 14px;border:none;cursor:pointer;font-size:11px;font-weight:700;letter-spacing:1px;text-transform:uppercase}
  .bp{background:#C8102E;color:#fff}.bc{background:#0F1B2D;color:#fff}
  @media print{.bar{display:none}body{-webkit-print-color-adjust:exact;print-color-adjust:exact}}
</style></head><body>
<div class="bar">
  <button class="bp" onclick="window.print()">Save as PDF</button>
  <button class="bc" onclick="window.close()">Close</button>
</div>
<div class="page">
  <div class="lh">
    <div class="brand">
      <div class="mark">GW</div>
      <div>
        <div class="bname">${CO.name}</div>
        <div class="btag">Trusted Vehicle &amp; Bike Repair Services</div>
      </div>
    </div>
    <div class="contact">
      <b>${CO.address}</b><br>
      Tel: <b>${CO.phone}</b> | Hotline: <b>${CO.hotline}</b><br>
      ${CO.email} | ${CO.website}<br>
      <span style="color:#C8102E">${CO.hours}</span>
    </div>
  </div>
  <div class="dtitle">
    <h1>Vehicle Service History Report</h1>
    <div class="dno">REF: GWAS-VHR-${vehicle} &nbsp; ${today}</div>
  </div>
  <div class="vb">
    <div>
      <div class="vlab">Vehicle / Bike Number</div>
      <div class="vnum">${vehicle}</div>
    </div>
    <div class="vstats">
      <div><div class="vlab">Total Visits</div><div class="sv">${history.length}</div></div>
      <div><div class="vlab">Last Reading</div><div class="sv">${maxKm ? fmt(maxKm) : "-"} <span style="font-size:10px;color:#6B7280">km</span></div></div>
      ${dist !== null ? `<div><div class="vlab">Distance Covered</div><div class="sv">${fmt(dist)} <span style="font-size:10px;color:#6B7280">km</span></div></div>` : ""}
    </div>
  </div>
  <div class="ig">
    <div class="ic"><div class="il">Registered Customer(s)</div><div class="iv">${custs.join(", ") || "Not recorded"}</div></div>
    <div class="ic"><div class="il">Servicing Crew</div><div class="iv">${crews.join(", ") || "Not recorded"}</div></div>
    <div class="ic"><div class="il">First Service Token</div><div class="iv">#${sorted[0]?.tokenNo || "-"}</div></div>
    <div class="ic"><div class="il">Latest Service Token</div><div class="iv">#${sorted[sorted.length - 1]?.tokenNo || "-"}</div></div>
  </div>
  <div class="sh">Service Log</div>
  <table>
    <thead><tr>
      <th style="width:32px">#</th><th>Token No</th><th>Customer Name</th><th>Crew</th><th class="r">Odometer (km)</th>
    </tr></thead>
    <tbody>${rows}</tbody>
  </table>
  <div class="note">
    <b>Disclaimer:</b> This report is generated from internal service records of ${CO.name}.
    Odometer readings are recorded at time of each visit.
    For queries contact ${CO.phone} or ${CO.email}.
  </div>
  <div class="foot">
    <span>${CO.name} | ${CO.website}</span>
    <span>Generated ${today} | Page 1 of 1</span>
  </div>
</div></body></html>`);
  win.document.close();
}

// ── Main Component ─────────────────────────────────────────────────────────
export default function App() {
  const [rows,       setRows]       = useState([]);
  const [fileName,   setFileName]   = useState("");
  const [loading,    setLoading]    = useState(false);
  const [parseErr,   setParseErr]   = useState("");
  const [search,     setSearch]     = useState("");
  const [crewFilter, setCrewFilter] = useState("ALL");
  const [page,       setPage]       = useState(1);
  const [drag,       setDrag]       = useState(false);
  const [modal,      setModal]      = useState(null);
  const PAGE = 15;
  const fileRef = useRef(null);

  const handleFile = useCallback((file) => {
    if (!file) return;
    setLoading(true); setParseErr(""); setFileName(file.name);
    const parse = (d) => new Promise((res, rej) =>
      Papa.parse(file, { header: true, delimiter: d, skipEmptyLines: true,
        transformHeader: (h) => h.trim().toLowerCase(),
        complete: res, error: rej }));
    parse(";")
      .then((r) => r.data.length && Object.keys(r.data[0]).length >= 2
        ? r.data : parse(",").then((r2) => r2.data))
      .then((data) => { setRows(data.map(normalizeRow)); setPage(1); setLoading(false); })
      .catch((e) => { setParseErr(e.message || "Parse failed"); setLoading(false); });
  }, []);

  const kpis    = useMemo(() => computeKpis(rows), [rows]);
  const crewOpts = useMemo(() => ["ALL", ...[...new Set(rows.map((r) => r.crew).filter(Boolean))].sort()], [rows]);

  const filtered = useMemo(() => {
    const q = search.trim().toLowerCase();
    return rows.filter((r) => {
      if (crewFilter !== "ALL" && r.crew !== crewFilter) return false;
      if (!q) return true;
      return [r.tokenNo, r.customer, r.vehicle, r.crew, r.reading]
        .some((v) => v.toLowerCase().includes(q));
    });
  }, [rows, search, crewFilter]);

  const pageCount = Math.max(1, Math.ceil(filtered.length / PAGE));
  const paged     = filtered.slice((page - 1) * PAGE, page * PAGE);
  const hasData   = rows.length > 0;
  const reset     = () => { setRows([]); setFileName(""); setSearch(""); setCrewFilter("ALL"); setPage(1); setModal(null); };

  // ── Export functions ──────────────────────────────────────────────────────
  const toRow = (r) => ({ "Token No": r.tokenNo, Customer: r.customer,
    "Vehicle/Bike": r.vehicle, Crew: r.crew,
    "Reading km": r.reading ? parseInt(r.reading) : "" });

  const xAll    = () => makeXLSX(`GW_Records_${dateStr()}.xlsx`,      [{ name:"Service Records", data: kpis.valid.map(toRow) }]);
  const xCust   = () => makeXLSX(`GW_Customers_${dateStr()}.xlsx`,    [{ name:"Customers", data: kpis.custSorted.map(([n,c],i) => ({ Rank:i+1, Customer:n, Visits:c, Status:c>1?"Repeat":"First-time" })) }]);
  const xVehs   = () => makeXLSX(`GW_Vehicles_${dateStr()}.xlsx`,     [{ name:"Vehicles",  data: kpis.vIndex.slice().sort((a,b)=>b.maxKm-a.maxKm).map((v,i)=>({ Rank:i+1,"Vehicle/Bike":v.vehicle,Visits:v.visits,"Latest km":v.maxKm||"",Bucket:bucketFor(v.maxKm).label,Customers:v.customers.join(", "),Crews:v.crews.join(", ") })) }]);
  const xCrew   = () => makeXLSX(`GW_Crew_${dateStr()}.xlsx`,         [{ name:"Crew", data: kpis.crewSorted.map(([n,c],i)=>({ Rank:i+1,"Crew Code":n,Jobs:c,"Share %":Math.round(c/kpis.total*10000)/100 })) }]);
  const xTCrew  = () => { const c=kpis.topCrew[0]; makeXLSX(`GW_TopCrew_${safeFile(c)}_${dateStr()}.xlsx`, [{ name:c.slice(0,31), data: kpis.valid.filter((r)=>r.crew===c).map(toRow) }]); };
  const xTCust  = () => { const n=kpis.topCust[0]; makeXLSX(`GW_VIP_${safeFile(n)}_${dateStr()}.xlsx`,    [{ name:"VIP Visits", data: kpis.valid.filter((r)=>r.customer===n).map(toRow) }]); };
  const xRead   = () => makeXLSX(`GW_Readings_${dateStr()}.xlsx`,
    [{ name:"Stats", data:[["Metric","Value"],["With reading",kpis.kms.length],["Avg km",kpis.avgKm],["Max km",kpis.maxKm],["Min km",kpis.kms.length?Math.min(...kpis.kms):0]] },
     { name:"All readings", data: kpis.valid.filter((r)=>r.reading&&!isNaN(parseFloat(r.reading))).map(toRow) }]);
  const xQual   = () => {
    const w=kpis.valid.filter((r)=>r.reading&&!isNaN(parseFloat(r.reading)));
    const wo=kpis.valid.filter((r)=>!r.reading||isNaN(parseFloat(r.reading)));
    makeXLSX(`GW_Quality_${dateStr()}.xlsx`,[
      { name:"Summary", data:[["Total",kpis.total],["With reading",w.length],["Without",wo.length],["Completion %",kpis.completion]] },
      { name:"With reading", data:w.map(toRow) },{ name:"Missing reading", data:wo.map(toRow) }]);
  };
  const xBucket = (bk) => makeXLSX(`GW_${bk.key}_${dateStr()}.xlsx`,
    [{ name:bk.key, data:[...bk.vehicles].sort((a,b)=>b.maxKm-a.maxKm).map((v,i)=>({ "S.No":i+1,"Vehicle/Bike":v.vehicle,"Latest km":v.maxKm,Visits:v.visits,Customers:v.customers.join(", "),Crews:v.crews.join(", "),"Last Token":v.latest.tokenNo })) }]);
  const xVehicle = (veh) => {
    const h=[...rows.filter((r)=>r.vehicle===veh)].sort((a,b)=>parseInt(a.tokenNo)-parseInt(b.tokenNo));
    const kv=h.map((x)=>parseFloat(x.reading)).filter((n)=>!isNaN(n)&&n>0);
    makeXLSX(`GW_Vehicle_${safeFile(veh)}_${dateStr()}.xlsx`,[
      { name:"Summary", data:[["Vehicle/Bike",veh],["Total visits",h.length],["First token",h[0]?.tokenNo||""],["Latest token",h[h.length-1]?.tokenNo||""],["Latest km",kv.length?Math.max(...kv):""],["Distance km",kv.length>1?Math.max(...kv)-Math.min(...kv):""],["Customer(s)",[...new Set(h.map((x)=>x.customer).filter(Boolean))].join(", ")],["Crew(s)",[...new Set(h.map((x)=>x.crew).filter(Boolean))].join(", ")]] },
      { name:"Service log", data:h.map((x,i)=>({ "S.No":i+1,Token:x.tokenNo,Customer:x.customer,Crew:x.crew,"km":x.reading?parseInt(x.reading):"" })) }]);
  };
  const xMaster = () => {
    const sh=[
      { name:"Service Records", data:kpis.valid.map(toRow) },
      { name:"KPI Summary", data:[["Metric","Value"],["Total tokens",kpis.total],["Unique customers",kpis.uCusts],["Unique vehicles",kpis.uVehs],["Active crew",kpis.uCrew],["Top crew",kpis.topCrew[0]+" ("+kpis.topCrew[1]+" jobs)"],["VIP customer",kpis.topCust[0]+" ("+kpis.topCust[1]+" visits)"],["Avg km",kpis.avgKm],["Max km",kpis.maxKm],["Completion %",kpis.completion],["Repeat rate %",kpis.repeatRate]] },
      { name:"Crew Leaderboard",    data:kpis.crewSorted.map(([n,c],i)=>({ Rank:i+1,"Crew Code":n,Jobs:c })) },
      { name:"Customer Leaderboard",data:kpis.custSorted.map(([n,c],i)=>({ Rank:i+1,Customer:n,Visits:c })) },
      { name:"Vehicle Master",      data:kpis.vIndex.slice().sort((a,b)=>b.maxKm-a.maxKm).map((v,i)=>({ Rank:i+1,Vehicle:v.vehicle,"Latest km":v.maxKm,Visits:v.visits,Bucket:bucketFor(v.maxKm).label })) },
    ];
    kpis.buckets.forEach((bk)=>sh.push({ name:"Mileage "+bk.key, data:[...bk.vehicles].sort((a,b)=>b.maxKm-a.maxKm).map((v,i)=>({ "S.No":i+1,Vehicle:v.vehicle,"Latest km":v.maxKm,Visits:v.visits,Customers:v.customers.join(", "),Crews:v.crews.join(", ") })) }));
    makeXLSX(`GW_MasterReport_${dateStr()}.xlsx`,sh);
  };

  // ── Inline styles ─────────────────────────────────────────────────────────
  const css = `
    @import url('https://fonts.googleapis.com/css2?family=Playfair+Display:wght@700;900&family=Inter:wght@400;500;600;700&family=JetBrains+Mono:wght@500;700&display=swap');
    .fd{font-family:'Playfair Display',serif}
    .fm{font-family:'JetBrains Mono',monospace;font-feature-settings:'tnum'}
    .sh{box-shadow:0 1px 0 rgba(15,27,45,.04),0 4px 12px rgba(15,27,45,.05)}
    .shm{box-shadow:0 2px 0 rgba(15,27,45,.06),0 8px 24px rgba(15,27,45,.08)}
    .stripe{background:repeating-linear-gradient(90deg,#C8102E 0,#C8102E 24px,#0F1B2D 24px,#0F1B2D 28px)}
    .pill{display:inline-flex;align-items:center;gap:3px;padding:2px 8px;background:#FFF5F5;color:#C8102E;border:1px solid #FCE0E4;cursor:pointer;font-size:10px;font-weight:700;border-radius:2px;transition:all .15s}
    .pill:hover{background:#C8102E;color:#fff;border-color:#C8102E}
    .vlink{color:#C8102E;background:none;border:none;border-bottom:1px dashed transparent;cursor:pointer;font-family:'JetBrains Mono',monospace;font-weight:700;font-size:inherit;padding:0;transition:all .15s}
    .vlink:hover{border-bottom-color:#C8102E;background:#FFF5F5}
    .ibtn{width:27px;height:27px;display:inline-flex;align-items:center;justify-content:center;border:none;cursor:pointer;transition:transform .15s}
    .ibtn:hover{transform:scale(1.15)}
    input,select{font-family:'Inter',sans-serif}
    input:focus,select:focus{outline:2px solid #C8102E;outline-offset:1px}
    *{box-sizing:border-box}
  `;

  // ── Render ────────────────────────────────────────────────────────────────
  return (
    <div style={{ minHeight:"100vh", background:B.cream, color:B.text, fontFamily:"'Inter',sans-serif" }}>
      <style>{css}</style>

      {/* Header */}
      <header className="sh" style={{ background:B.white, borderBottom:`1px solid ${B.border}`, position:"sticky", top:0, zIndex:30 }}>
        <div className="stripe" style={{ height:6 }} />
        <div style={{ maxWidth:1600, margin:"0 auto", padding:"14px 24px", display:"flex", alignItems:"center", justifyContent:"space-between" }}>
          <div style={{ display:"flex", alignItems:"center", gap:16 }}>
            <div className="fd" style={{ width:54, height:54, background:B.red, color:"#fff", display:"flex", alignItems:"center", justifyContent:"center", fontSize:22, fontWeight:900, boxShadow:`4px 4px 0 ${B.navy}`, flexShrink:0 }}>GW</div>
            <div>
              <div className="fd" style={{ fontSize:21, fontWeight:900, color:B.navy, lineHeight:1 }}>{CO.name}</div>
              <div style={{ fontSize:10, letterSpacing:"0.25em", color:B.red, fontWeight:700, textTransform:"uppercase", marginTop:5 }}>Service Analytics &amp; Fleet Intelligence</div>
            </div>
          </div>
          {hasData && (
            <div style={{ display:"flex", alignItems:"center", gap:10 }}>
              <div className="fm" style={{ display:"flex", alignItems:"center", gap:6, padding:"6px 12px", background:"#F0F9F4", border:"1px solid #BFE5CB", color:"#0F6B2F", fontSize:11 }}>
                <CheckCircle2 size={14}/> {fileName}
              </div>
              <button onClick={xMaster} style={{ display:"flex", alignItems:"center", gap:6, padding:"8px 16px", background:B.red, color:"#fff", border:"none", cursor:"pointer", fontSize:13, fontWeight:700 }}>
                <FileSpreadsheet size={15}/> Master Report
              </button>
              <button onClick={reset} style={{ padding:8, background:"none", border:"none", cursor:"pointer", color:B.mute }}>
                <RefreshCw size={16}/>
              </button>
            </div>
          )}
        </div>
      </header>

      <main style={{ maxWidth:1600, margin:"0 auto", padding:"32px 24px" }}>

        {/* Upload zone */}
        {!hasData && (
          <div
            onClick={() => fileRef.current?.click()}
            onDragEnter={(e) => { e.preventDefault(); setDrag(true); }}
            onDragLeave={() => setDrag(false)}
            onDragOver={(e) => e.preventDefault()}
            onDrop={(e) => { e.preventDefault(); setDrag(false); handleFile(e.dataTransfer.files[0]); }}
            className="shm"
            style={{ background:B.white, border:`2px ${drag?"solid":"dashed"} ${drag?B.red:B.borderDark}`, borderTop:`4px solid ${B.red}`, padding:80, cursor:"pointer", textAlign:"center" }}
          >
            <input ref={fileRef} type="file" accept=".csv" style={{ display:"none" }} onChange={(e) => handleFile(e.target.files[0])} />
            <div style={{ width:80, height:80, background:B.red, boxShadow:`4px 4px 0 ${B.navy}`, display:"flex", alignItems:"center", justifyContent:"center", margin:"0 auto 24px" }}>
              <Upload size={36} color="#fff"/>
            </div>
            <div className="fd" style={{ fontSize:34, fontWeight:900, color:B.navy, marginBottom:12 }}>Upload Your Service Log</div>
            <p style={{ color:B.mute, maxWidth:500, margin:"0 auto 24px" }}>Drop your garage CSV — all KPIs, crew analytics, mileage fleet registry, XLSX exports, and branded PDF reports are generated instantly.</p>
            <div className="fm" style={{ display:"inline-flex", alignItems:"center", gap:12, padding:"10px 20px", background:B.cream, border:`1px solid ${B.border}`, fontSize:12 }}>
              <span style={{ color:B.red, fontWeight:700 }}>.CSV</span>
              <span style={{ color:B.borderDark }}>|</span>
              <span>Auto-detects ; or , delimiter</span>
              <span style={{ color:B.borderDark }}>|</span>
              <span>Up to 50,000 rows</span>
            </div>
            {loading && <div className="fm" style={{ marginTop:20, color:B.red, fontWeight:700 }}>PARSING...</div>}
            {parseErr && <div className="fm" style={{ marginTop:20, color:B.red }}>{parseErr}</div>}
          </div>
        )}

        {/* Dashboard */}
        {hasData && (
          <>
            {/* 01 KPIs */}
            <ST eyebrow="01 - Performance Indicators" title="At-a-Glance KPIs" sub="Click the download tag on any metric to export the underlying data as XLSX." />
            <div style={{ display:"grid", gridTemplateColumns:"repeat(4,1fr)", gap:14, marginBottom:14 }}>
              <KV icon={<Wrench size={18}/>}    label="Service Tokens"    value={fmt(kpis.total)}       sub="Total jobs logged"              accent onExport={xAll}   tag="Records"   />
              <KV icon={<Users size={18}/>}     label="Unique Customers"  value={fmt(kpis.uCusts)}      sub={kpis.repeatRate+"% repeat rate"}       onExport={xCust}  tag="Customers" />
              <KV icon={<Car size={18}/>}       label="Vehicles Serviced" value={fmt(kpis.uVehs)}       sub="Distinct units"                        onExport={xVehs}  tag="Fleet"     />
              <KV icon={<HardHat size={18}/>}   label="Active Crew"       value={fmt(kpis.uCrew)}       sub={"Top: "+kpis.topCrew[0]}               onExport={xCrew}  tag="Crew"      />
            </div>
            <div style={{ display:"grid", gridTemplateColumns:"repeat(4,1fr)", gap:14, marginBottom:52 }}>
              <KV icon={<Award size={18}/>}     label="Top Crew Output"   value={fmt(kpis.topCrew[1])}  sub={kpis.topCrew[0]+" - jobs"}             onExport={xTCrew} tag="Top Crew"  />
              <KV icon={<TrendingUp size={18}/>}label="VIP Customer"      value={fmt(kpis.topCust[1])}  sub={kpis.topCust[0]+" - visits"}           onExport={xTCust} tag="VIP"       />
              <KV icon={<Gauge size={18}/>}     label="Avg Reading"       value={fmt(kpis.avgKm)}       sub="km across logs"                        onExport={xRead}  tag="Readings"  />
              <KV icon={<Activity size={18}/>}  label="Data Quality"      value={kpis.completion+"%"}   sub="Reading completion"                    onExport={xQual}  tag="Quality"   />
            </div>

            {/* 02 Mileage Fleet Registry */}
            <ST eyebrow="02 - Mileage Fleet Registry" title="Vehicles by Kilometers Driven" sub="Each unique vehicle appears in exactly one bucket based on its latest odometer reading. Zero duplicates." />
            <div style={{ display:"grid", gridTemplateColumns:"repeat(5,1fr)", gap:14, marginBottom:52 }}>
              {kpis.buckets.map((bk) => (
                <BC key={bk.key} bk={bk}
                  onExport={() => xBucket(bk)}
                  onPick={(v) => setModal({ vehicle:v, history:rows.filter((r)=>r.vehicle===v) })} />
              ))}
            </div>

            {/* 03 Charts */}
            <ST eyebrow="03 - Visual Analytics" title="Crew and Workload Distribution" />
            <div style={{ display:"grid", gridTemplateColumns:"2fr 1fr", gap:14, marginBottom:14 }}>
              <PN>
                <CH title="Crew Leaderboard" sub="Top 10 by jobs handled" onExport={xCrew}/>
                <ResponsiveContainer width="100%" height={280}>
                  <BarChart data={kpis.crewSorted.slice(0,10).map(([n,c])=>({name:n,jobs:c}))} margin={{top:6,right:12,left:0,bottom:0}}>
                    <CartesianGrid stroke={B.border} strokeDasharray="3 3"/>
                    <XAxis dataKey="name" tick={{fill:B.mute,fontSize:11}} stroke={B.borderDark}/>
                    <YAxis tick={{fill:B.mute,fontSize:11}} stroke={B.borderDark}/>
                    <Tooltip contentStyle={{background:B.white,border:`2px solid ${B.red}`,borderRadius:0}}/>
                    <Bar dataKey="jobs" fill={B.red} radius={[2,2,0,0]}/>
                  </BarChart>
                </ResponsiveContainer>
              </PN>
              <PN>
                <CH title="Workload Share" sub="By crew distribution"/>
                <ResponsiveContainer width="100%" height={280}>
                  <PieChart>
                    <Pie
                      data={[...kpis.crewSorted.slice(0,7).map(([n,c])=>({name:n,value:c})),
                             ...(kpis.crewSorted.length>7?[{name:"Others",value:kpis.crewSorted.slice(7).reduce((s,[,c])=>s+c,0)}]:[])]}
                      dataKey="value" nameKey="name" cx="50%" cy="50%" innerRadius={52} outerRadius={90} paddingAngle={2}>
                      {[B.red,B.navy,B.gold,B.redDark,"#1F6FA8","#0F6B2F","#D86A1F",B.navyMid].map((c,i)=><Cell key={i} fill={c}/>)}
                    </Pie>
                    <Tooltip contentStyle={{background:B.white,border:`2px solid ${B.red}`,borderRadius:0}}/>
                    <Legend wrapperStyle={{fontSize:11}}/>
                  </PieChart>
                </ResponsiveContainer>
              </PN>
            </div>
            <div style={{ display:"grid", gridTemplateColumns:"1fr 2fr", gap:14, marginBottom:52 }}>
              <PN>
                <CH title="Mileage Buckets" sub="Unique vehicles per band"/>
                <ResponsiveContainer width="100%" height={240}>
                  <BarChart data={kpis.buckets.map((bk)=>({range:bk.key,count:bk.vehicles.length}))}>
                    <CartesianGrid stroke={B.border} strokeDasharray="3 3"/>
                    <XAxis dataKey="range" tick={{fill:B.mute,fontSize:10}} stroke={B.borderDark}/>
                    <YAxis tick={{fill:B.mute,fontSize:11}} stroke={B.borderDark}/>
                    <Tooltip contentStyle={{background:B.white,border:`2px solid ${B.red}`,borderRadius:0}}/>
                    <Bar dataKey="count" fill={B.navy} radius={[2,2,0,0]}/>
                  </BarChart>
                </ResponsiveContainer>
              </PN>
              <PN>
                <CH title="Job Volume Timeline" sub="12 chronological periods by token number"/>
                <ResponsiveContainer width="100%" height={240}>
                  <AreaChart data={kpis.timeline}>
                    <defs>
                      <linearGradient id="rg" x1="0" y1="0" x2="0" y2="1">
                        <stop offset="0%" stopColor={B.red} stopOpacity={0.4}/>
                        <stop offset="100%" stopColor={B.red} stopOpacity={0}/>
                      </linearGradient>
                    </defs>
                    <CartesianGrid stroke={B.border} strokeDasharray="3 3"/>
                    <XAxis dataKey="period" tick={{fill:B.mute,fontSize:11}} stroke={B.borderDark}/>
                    <YAxis tick={{fill:B.mute,fontSize:11}} stroke={B.borderDark}/>
                    <Tooltip contentStyle={{background:B.white,border:`2px solid ${B.red}`,borderRadius:0}}
                      labelFormatter={(l,p)=>p?.[0]?"Tokens "+p[0].payload.range:l}/>
                    <Area type="monotone" dataKey="jobs" stroke={B.red} strokeWidth={2.5} fill="url(#rg)"/>
                  </AreaChart>
                </ResponsiveContainer>
              </PN>
            </div>

            {/* 04 Service Log */}
            <ST eyebrow="04 - Service Register" title="Token-Level Service Log" sub="Click a vehicle number to open its branded PDF report. Row icons: green = XLSX history, red = PDF, navy = quick preview." />
            <div className="sh" style={{ background:B.white, border:`1px solid ${B.border}`, borderTop:`3px solid ${B.red}` }}>
              {/* Controls */}
              <div style={{ padding:"18px 22px", borderBottom:`1px solid ${B.border}`, display:"flex", alignItems:"center", gap:14, flexWrap:"wrap" }}>
                <div style={{ flex:1 }}>
                  <div className="fd" style={{ fontSize:19, fontWeight:900, color:B.navy }}>Service Log</div>
                  <div style={{ fontSize:10, color:B.red, fontWeight:700, textTransform:"uppercase", letterSpacing:"0.2em", marginTop:3 }}>{fmt(filtered.length)} of {fmt(rows.length)} records</div>
                </div>
                <div style={{ display:"flex", alignItems:"center", gap:10, flexWrap:"wrap" }}>
                  <div style={{ position:"relative" }}>
                    <Search size={13} style={{ position:"absolute", left:9, top:"50%", transform:"translateY(-50%)", color:B.mute }}/>
                    <input value={search} onChange={(e)=>{setSearch(e.target.value);setPage(1);}} placeholder="Search token, customer, vehicle..." className="fm"
                      style={{ paddingLeft:30, paddingRight:10, paddingTop:7, paddingBottom:7, fontSize:12, background:B.cream, border:`1px solid ${B.border}`, color:B.text, width:270 }}/>
                  </div>
                  <div style={{ position:"relative" }}>
                    <Filter size={13} style={{ position:"absolute", left:9, top:"50%", transform:"translateY(-50%)", color:B.mute }}/>
                    <select value={crewFilter} onChange={(e)=>{setCrewFilter(e.target.value);setPage(1);}} className="fm"
                      style={{ paddingLeft:30, paddingRight:10, paddingTop:7, paddingBottom:7, fontSize:12, background:B.cream, border:`1px solid ${B.border}`, color:B.text, appearance:"none", cursor:"pointer" }}>
                      {crewOpts.map((c)=><option key={c} value={c}>{c==="ALL"?"All Crew":c}</option>)}
                    </select>
                  </div>
                  {(search||crewFilter!=="ALL")&&(
                    <button onClick={()=>{setSearch("");setCrewFilter("ALL");}} style={{ padding:7, background:"none", border:"none", cursor:"pointer", color:B.mute }}><X size={14}/></button>
                  )}
                </div>
              </div>
              {/* Table */}
              <div style={{ overflowX:"auto" }}>
                <table style={{ width:"100%", borderCollapse:"collapse", fontSize:13 }}>
                  <thead>
                    <tr style={{ background:B.navy }}>
                      {["Token","Customer","Vehicle / Bike No","Crew","Reading (km)","Reports"].map((h,i)=>(
                        <th key={h} style={{ padding:"9px 18px", textAlign:i>=4?"right":"left", color:"#fff", fontSize:9.5, letterSpacing:"0.18em", textTransform:"uppercase", fontWeight:700, whiteSpace:"nowrap" }}>{h}</th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {paged.map((r,i)=>(
                      <tr key={i} style={{ background:i%2===0?B.white:B.cream, borderBottom:`1px solid ${B.border}` }}>
                        <td className="fm" style={{ padding:"9px 18px", color:B.red, fontWeight:700 }}>#{r.tokenNo||"-"}</td>
                        <td style={{ padding:"9px 18px" }}>{r.customer||<span style={{color:B.mute}}>-</span>}</td>
                        <td style={{ padding:"9px 18px" }}>
                          {r.vehicle
                            ? <button className="vlink" onClick={()=>openPDF(r.vehicle,rows.filter((x)=>x.vehicle===r.vehicle))} title={"PDF report for "+r.vehicle}>{r.vehicle}</button>
                            : <span style={{color:B.mute}}>-</span>}
                        </td>
                        <td style={{ padding:"9px 18px" }}>
                          {r.crew?<span className="fm" style={{ padding:"2px 7px", background:"#FFEAEC", color:B.redDark, fontWeight:700, fontSize:11 }}>{r.crew}</span>:<span style={{color:B.mute}}>-</span>}
                        </td>
                        <td className="fm" style={{ padding:"9px 18px", textAlign:"right", fontWeight:700 }}>
                          {r.reading?fmt(parseInt(r.reading)):<span style={{color:B.mute}}>-</span>}
                        </td>
                        <td style={{ padding:"9px 18px", textAlign:"right" }}>
                          {r.vehicle&&(
                            <div style={{ display:"flex", alignItems:"center", justifyContent:"flex-end", gap:5 }}>
                              <button className="ibtn" onClick={()=>xVehicle(r.vehicle)}  title="History XLSX" style={{ background:"#0F6B2F", color:"#fff" }}><FileSpreadsheet size={12}/></button>
                              <button className="ibtn" onClick={()=>openPDF(r.vehicle,rows.filter((x)=>x.vehicle===r.vehicle))} title="PDF letterhead" style={{ background:B.red, color:"#fff" }}><FileText size={12}/></button>
                              <button className="ibtn" onClick={()=>setModal({vehicle:r.vehicle,history:rows.filter((x)=>x.vehicle===r.vehicle)})} title="Quick preview" style={{ background:B.navy, color:"#fff" }}><Eye size={12}/></button>
                            </div>
                          )}
                        </td>
                      </tr>
                    ))}
                    {paged.length===0&&<tr><td colSpan={6} style={{ padding:"44px 18px", textAlign:"center", color:B.mute }}>No matching records.</td></tr>}
                  </tbody>
                </table>
              </div>
              {/* Pagination */}
              <div style={{ padding:"12px 22px", borderTop:`1px solid ${B.border}`, background:B.cream, display:"flex", alignItems:"center", justifyContent:"space-between" }}>
                <div className="fm" style={{ fontSize:11, color:B.mute, textTransform:"uppercase", letterSpacing:"0.15em" }}>Page {page} of {pageCount}</div>
                <div style={{ display:"flex", gap:7 }}>
                  <PB disabled={page===1}        onClick={()=>setPage((p)=>Math.max(1,p-1))}><ChevronLeft size={14}/></PB>
                  <PB disabled={page===pageCount} onClick={()=>setPage((p)=>Math.min(pageCount,p+1))}><ChevronRight size={14}/></PB>
                </div>
              </div>
            </div>

            {/* Master CTA */}
            <div className="shm" style={{ marginTop:52, padding:"30px 34px", background:`linear-gradient(135deg,${B.navy},${B.navyMid})`, borderTop:`4px solid ${B.red}`, display:"flex", alignItems:"center", justifyContent:"space-between", flexWrap:"wrap", gap:16 }}>
              <div>
                <div className="fd" style={{ fontSize:22, fontWeight:900, color:"#fff" }}>Master Report Package</div>
                <p style={{ fontSize:13, color:"#9CA3AF", marginTop:6 }}>Multi-sheet Excel: records, KPI summary, crew, customers, vehicle master + 5 mileage bucket sheets.</p>
              </div>
              <button onClick={xMaster} style={{ display:"flex", alignItems:"center", gap:8, padding:"11px 22px", background:B.red, color:"#fff", border:"none", cursor:"pointer", fontWeight:700, fontSize:14 }}>
                <Download size={16}/> Download Master .xlsx
              </button>
            </div>
          </>
        )}
      </main>

      {/* Footer */}
      <footer style={{ background:B.white, borderTop:`1px solid ${B.border}`, marginTop:60 }}>
        <div style={{ maxWidth:1600, margin:"0 auto", padding:"28px 24px", display:"grid", gridTemplateColumns:"repeat(4,1fr)", gap:22 }}>
          <div>
            <div className="fd" style={{ fontSize:17, fontWeight:900, color:B.navy }}>{CO.name}</div>
            <p style={{ fontSize:12, color:B.mute, marginTop:7 }}>Trusted vehicle and bike repair services.</p>
          </div>
          <FC icon={<MapPin size={13}/>} label="Location">{CO.address}</FC>
          <FC icon={<Phone size={13}/>}  label="Contact">{CO.phone}<br/>{CO.hotline}</FC>
          <FC icon={<Mail size={13}/>}   label="Online">{CO.email}<br/>{CO.website}</FC>
        </div>
        <div className="stripe" style={{ height:5 }}/>
      </footer>

      {/* History Modal */}
      {modal&&(
        <div onClick={()=>setModal(null)} style={{ position:"fixed", inset:0, background:"rgba(15,27,45,.75)", zIndex:40, display:"flex", alignItems:"center", justifyContent:"center", padding:16 }}>
          <div onClick={(e)=>e.stopPropagation()} style={{ width:"100%", maxWidth:760, maxHeight:"85vh", display:"flex", flexDirection:"column", background:B.white, borderTop:`4px solid ${B.red}` }}>
            <div style={{ padding:"16px 22px", borderBottom:`1px solid ${B.border}`, display:"flex", alignItems:"center", justifyContent:"space-between" }}>
              <div>
                <div style={{ fontSize:10, color:B.red, fontWeight:700, letterSpacing:"0.2em", textTransform:"uppercase" }}>Vehicle History</div>
                <div className="fd fm" style={{ fontSize:22, fontWeight:900, color:B.navy, marginTop:2 }}>{modal.vehicle}</div>
                <div style={{ fontSize:12, color:B.mute, marginTop:2 }}>{modal.history.length} visits</div>
              </div>
              <button onClick={()=>setModal(null)} style={{ background:"none", border:"none", cursor:"pointer", color:B.mute }}><X size={20}/></button>
            </div>
            <div style={{ flex:1, overflowY:"auto" }}>
              <table style={{ width:"100%", borderCollapse:"collapse", fontSize:13 }}>
                <thead>
                  <tr style={{ background:B.navy }}>
                    {["#","Token","Customer","Crew","km"].map((h,i)=>(
                      <th key={h} style={{ padding:"8px 16px", textAlign:i===4?"right":"left", color:"#fff", fontSize:9.5, letterSpacing:"0.15em", textTransform:"uppercase", fontWeight:700 }}>{h}</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {[...modal.history].sort((a,b)=>parseInt(a.tokenNo)-parseInt(b.tokenNo)).map((h,i)=>(
                    <tr key={i} style={{ background:i%2===0?B.white:B.cream, borderBottom:`1px solid ${B.border}` }}>
                      <td className="fm" style={{ padding:"8px 16px", color:B.mute }}>{i+1}</td>
                      <td className="fm" style={{ padding:"8px 16px", color:B.red, fontWeight:700 }}>#{h.tokenNo}</td>
                      <td style={{ padding:"8px 16px" }}>{h.customer||"-"}</td>
                      <td style={{ padding:"8px 16px" }}>{h.crew&&<span className="fm" style={{ padding:"2px 6px", background:"#FFEAEC", color:B.redDark, fontWeight:700, fontSize:11 }}>{h.crew}</span>}</td>
                      <td className="fm" style={{ padding:"8px 16px", textAlign:"right", fontWeight:700 }}>{h.reading?fmt(parseInt(h.reading)):"-"}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            <div style={{ padding:"14px 22px", borderTop:`1px solid ${B.border}`, background:B.cream, display:"flex", justifyContent:"flex-end", gap:10 }}>
              <button onClick={()=>xVehicle(modal.vehicle)} style={{ display:"flex", alignItems:"center", gap:6, padding:"8px 14px", background:"#0F6B2F", color:"#fff", border:"none", cursor:"pointer", fontWeight:700, fontSize:12 }}>
                <FileSpreadsheet size={13}/> History XLSX
              </button>
              <button onClick={()=>openPDF(modal.vehicle,modal.history)} style={{ display:"flex", alignItems:"center", gap:6, padding:"8px 14px", background:B.red, color:"#fff", border:"none", cursor:"pointer", fontWeight:700, fontSize:12 }}>
                <FileText size={13}/> PDF Letterhead
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

// ── Sub-components ─────────────────────────────────────────────────────────
function ST({ eyebrow, title, sub }) {
  return (
    <div style={{ marginBottom:18 }}>
      <div style={{ fontSize:10, color:B.red, fontWeight:700, textTransform:"uppercase", letterSpacing:"0.3em" }}>{eyebrow}</div>
      <div className="fd" style={{ fontSize:27, fontWeight:900, color:B.navy, marginTop:4 }}>{title}</div>
      {sub&&<p style={{ fontSize:13, color:B.mute, marginTop:5, maxWidth:720 }}>{sub}</p>}
    </div>
  );
}
function PN({ children }) {
  return <div className="sh" style={{ background:B.white, border:`1px solid ${B.border}`, borderTop:`3px solid ${B.red}`, padding:18 }}>{children}</div>;
}
function CH({ title, sub, onExport }) {
  return (
    <div style={{ display:"flex", alignItems:"flex-start", justifyContent:"space-between", paddingBottom:10, borderBottom:`2px solid ${B.red}`, marginBottom:14 }}>
      <div>
        <div className="fd" style={{ fontSize:17, fontWeight:900, color:B.navy }}>{title}</div>
        <div style={{ fontSize:10, color:B.mute, fontWeight:700, textTransform:"uppercase", letterSpacing:"0.2em", marginTop:3 }}>{sub}</div>
      </div>
      {onExport&&<button onClick={onExport} className="pill"><Download size={10}/> XLSX</button>}
    </div>
  );
}
function KV({ icon, label, value, sub, accent, onExport, tag }) {
  return (
    <div className="sh" style={{ background:B.white, border:`1px solid ${B.border}`, borderTop:`3px solid ${accent?B.red:B.navy}`, padding:18 }}>
      <div style={{ display:"flex", alignItems:"center", justifyContent:"space-between", marginBottom:10 }}>
        <div style={{ fontSize:10, color:B.mute, fontWeight:700, textTransform:"uppercase", letterSpacing:"0.2em" }}>{label}</div>
        <div style={{ color:accent?B.red:B.navy }}>{icon}</div>
      </div>
      <div className="fd" style={{ fontSize:34, fontWeight:900, color:accent?B.red:B.navy, marginBottom:7 }}>{value}</div>
      <div style={{ display:"flex", alignItems:"center", justifyContent:"space-between", gap:8 }}>
        <div style={{ fontSize:12, color:B.mute, overflow:"hidden", textOverflow:"ellipsis", whiteSpace:"nowrap", flex:1 }}>{sub}</div>
        {onExport&&<button onClick={onExport} className="pill"><Download size={10}/>{tag}</button>}
      </div>
    </div>
  );
}
function BC({ bk, onExport, onPick }) {
  const [all,setAll]=useState(false);
  return (
    <div className="sh" style={{ background:B.white, border:`1px solid ${B.border}`, borderTop:`3px solid ${bk.color}`, display:"flex", flexDirection:"column" }}>
      <div style={{ padding:"15px 15px 10px" }}>
        <div style={{ fontSize:9, color:bk.color, fontWeight:700, textTransform:"uppercase", letterSpacing:"0.18em" }}>{bk.label}</div>
        <div style={{ display:"flex", alignItems:"baseline", justifyContent:"space-between", marginTop:7 }}>
          <div className="fd" style={{ fontSize:30, fontWeight:900, color:B.navy }}>{fmt(bk.vehicles.length)}</div>
          <div style={{ fontSize:10, color:B.mute, fontWeight:600, textTransform:"uppercase" }}>unique</div>
        </div>
      </div>
      <div style={{ flex:1, padding:"9px 15px", background:B.cream, borderTop:`1px solid ${B.border}` }}>
        <div style={{ fontSize:9, color:B.mute, fontWeight:700, textTransform:"uppercase", marginBottom:7 }}>Top vehicles</div>
        <div style={{ maxHeight:150, overflowY:"auto" }}>
          {bk.vehicles.length===0&&<div style={{ fontSize:11, color:B.mute, fontStyle:"italic" }}>None in this band.</div>}
          {bk.vehicles.slice(0,all?50:5).map((v)=>(
            <button key={v.vehicle} onClick={()=>onPick(v.vehicle)} style={{ display:"flex", alignItems:"center", justifyContent:"space-between", width:"100%", background:"transparent", border:"none", cursor:"pointer", padding:"3px 5px", marginBottom:2 }}>
              <span className="fm" style={{ fontSize:11, fontWeight:700, color:B.navy }}>{v.vehicle}</span>
              <span className="fm" style={{ fontSize:11, color:bk.color }}>{fmt(v.maxKm)} km</span>
            </button>
          ))}
        </div>
        {bk.vehicles.length>5&&!all&&<button onClick={()=>setAll(true)} style={{ background:"none", border:"none", cursor:"pointer", fontSize:10, color:bk.color, fontWeight:700, textTransform:"uppercase", marginTop:5 }}>+{bk.vehicles.length-5} more</button>}
      </div>
      <button onClick={onExport} style={{ display:"flex", alignItems:"center", justifyContent:"center", gap:6, padding:10, background:bk.color, color:"#fff", border:"none", cursor:"pointer", fontWeight:700, fontSize:12 }}>
        <FileSpreadsheet size={13}/> Download .xlsx
      </button>
    </div>
  );
}
function PB({ children, disabled, onClick }) {
  return <button disabled={disabled} onClick={onClick} style={{ padding:7, background:B.white, border:`1px solid ${B.border}`, cursor:disabled?"not-allowed":"pointer", color:B.text, opacity:disabled?0.3:1 }}>{children}</button>;
}
function FC({ icon, label, children }) {
  return (
    <div>
      <div style={{ display:"flex", alignItems:"center", gap:6, fontSize:10, color:B.red, fontWeight:700, textTransform:"uppercase", letterSpacing:"0.2em", marginBottom:7 }}>{icon}{label}</div>
      <div style={{ fontSize:12, color:B.text, lineHeight:1.7 }}>{children}</div>
    </div>
  );
}
