// src/components/BarbeariaOccupancyApp.jsx
import React, { useState, useMemo, useEffect, useCallback } from "react";
import * as XLSX from "xlsx";
import {
  ResponsiveContainer,
  BarChart,
  Bar,
  LineChart,
  Line,
  XAxis,
  YAxis,
  Tooltip,
  Legend,
  CartesianGrid,
  PieChart,
  Pie,
  Cell,
} from "recharts";
import { motion } from "framer-motion";
import { Download, Upload } from "lucide-react";
import "./BarbeariaOccupancyApp.css";

const COLORS = [
  "#4f46e5",
  "#06b6d4",
  "#10b981",
  "#f59e0b",
  "#ef4444",
  "#a78bfa",
  "#f97316",
];

const MONTHS = [
  { short: "Jan", name: "January", num: 1 },
  { short: "Feb", name: "February", num: 2 },
  { short: "Mar", name: "March", num: 3 },
  { short: "Apr", name: "April", num: 4 },
  { short: "May", name: "May", num: 5 },
  { short: "Jun", name: "June", num: 6 },
  { short: "Jul", name: "July", num: 7 },
  { short: "Aug", name: "August", num: 8 },
  { short: "Sep", name: "September", num: 9 },
  { short: "Oct", name: "October", num: 10 },
  { short: "Nov", name: "November", num: 11 },
  { short: "Dec", name: "December", num: 12 },
];

function normalizeKey(k = "") {
  return String(k).toLowerCase().replace(/[^a-z0-9]+/g, "");
}

function parseNumber(v) {
  if (v === undefined || v === null || v === "") return 0;
  if (typeof v === "number") return v;
  const s = String(v).trim().replace(/\s+/g, "");
  if (!s) return 0;
  if (s.includes("%")) {
    const cleaned = s.replace("%", "").replace(",", ".").replace(/[^0-9.-]/g, "");
    const n = parseFloat(cleaned || 0);
    return isNaN(n) ? 0 : n / 100;
  }
  const cleaned = s.replace(",", ".").replace(/[^0-9.-]/g, "");
  const n = parseFloat(cleaned || 0);
  if (isNaN(n)) return 0;
  // se estiver em 18.87 (sem %), assumir percent se estiver 1..100
  if (n > 1 && n <= 100) return n / 100;
  return n;
}

export default function BarbeariaOccupancyApp() {
  const [rawWorkbook, setRawWorkbook] = useState(null);
  const [availableSheets, setAvailableSheets] = useState([]);
  const [selectedSheet, setSelectedSheet] = useState(null);
  const [consolidated, setConsolidated] = useState([]);
  const [years, setYears] = useState([]);
  const [selectedYear, setSelectedYear] = useState(null);
  const [selectedBarber, setSelectedBarber] = useState("All");
  const [barbersList, setBarbersList] = useState([]);
  const [filePath, setFilePath] = useState(null);

  // --- detecção de formato da sheet ---
  const sheetLooksConsolidated = (ws) => {
    const hdrRow = XLSX.utils.sheet_to_json(ws, { header: 1, range: 0, defval: "" })[0] || [];
    const normalized = hdrRow.map((h) => normalizeKey(h));
    const need = ["year", "month", "barber", "minutes"];
    return need.every((n) => normalized.includes(n));
  };

  const sheetLooksWideMonthly = (ws) => {
    const hdrRow = XLSX.utils.sheet_to_json(ws, { header: 1, range: 0, defval: "" })[0] || [];
    const normalized = hdrRow.map((h) => normalizeKey(h));
    const sample = MONTHS.slice(0, 3);
    let foundCount = 0;
    for (const m of sample) {
      const mk = m.short.toLowerCase();
      if (normalized.some((n) => n.startsWith(mk) && (n.includes("minutes") || n.includes("occupancy") || n.includes("hair")))) {
        foundCount++;
      }
    }
    return foundCount >= 2;
  };

  // --- parsers ---
  const parseConsolidatedSheet = useCallback((ws, sheetName) => {
    const json = XLSX.utils.sheet_to_json(ws, { defval: "" });
    const out = json.map((r) => {
      const norm = {};
      Object.entries(r).forEach(([k, v]) => (norm[normalizeKey(k)] = v));

      // corrigido: inferência de ano a partir do nome da sheet (sem backtick bug)
      const yearFromNameMatch = sheetName && sheetName.match(/\b(20\d{2})\b/);
      const Year = norm["year"] || norm["ano"] || norm["anio"] || (yearFromNameMatch ? Number(yearFromNameMatch[1]) : new Date().getFullYear());
      const Month = norm["month"] || norm["mes"] || norm["monthname"] || "";
      const MonthNumber = Number(norm["monthnumber"] || norm["monthnum"] || (Month ? (MONTHS.find((m) => m.name.toLowerCase().startsWith(String(Month).toLowerCase()))?.num || 0) : 0));
      const Barber = norm["barber"] || norm["barbername"] || norm["name"] || "";
      const Hair30 = parseNumber(norm["hair30"] ?? norm["hair"] ?? 0);
      const Beard30 = parseNumber(norm["beard30"] ?? norm["beard"] ?? 0);
      const HB60 = parseNumber(norm["hb60"] ?? norm["hair+beard60"] ?? norm["hairbeard60"] ?? 0);
      const Minutes = parseNumber(norm["minutes"] ?? norm["mins"] ?? 0);
      const Occupancy = parseNumber(norm["occupancy"] ?? norm["occ"] ?? 0);

      return {
        Year: Number(Year) || new Date().getFullYear(),
        Month,
        MonthNumber: Number(MonthNumber || 0),
        Barber: String(Barber || "").trim(),
        Hair30,
        Beard30,
        HB60,
        Minutes,
        Occupancy,
      };
    });

    return out.filter((r) => r.Barber || r.Minutes || r.Hair30 || r.Beard30 || r.HB60 || r.Occupancy);
  }, []);

  const parseWideMonthlySheet = useCallback((ws, sheetName) => {
    const json = XLSX.utils.sheet_to_json(ws, { defval: "" });
    const headerRow = XLSX.utils.sheet_to_json(ws, { header: 1, range: 0, defval: "" })[0] || [];
    const normMap = {};
    headerRow.forEach((h) => (normMap[normalizeKey(h)] = h));

    const possibleBarber = ["barbername", "barber", "barber_name", "name"];
    let barberOrig = null;
    for (const k of possibleBarber) {
      if (k in normMap) {
        barberOrig = normMap[k];
        break;
      }
    }
    if (!barberOrig) barberOrig = headerRow[0];

    const yearMatch = sheetName && sheetName.match(/\b(20\d{2})\b/);
    const inferredYear = yearMatch ? Number(yearMatch[1]) : new Date().getFullYear();

    const out = [];
    for (const rawRow of json) {
      const normRow = {};
      Object.entries(rawRow).forEach(([k, v]) => (normRow[normalizeKey(k)] = v));
      const barber = normRow[normalizeKey(barberOrig)] || Object.values(rawRow)[0] || "";
      const empty = (() => {
        if (String(barber).trim() !== "") return false;
        for (const v of Object.values(normRow)) {
          const s = String(v || "").trim();
          if (s && s !== "0" && s !== "0,00%" && s !== "0.00%") return false;
        }
        return true;
      })();
      if (empty) continue;

      for (const m of MONTHS) {
        const ms = m.short.toLowerCase();
        const hairKey = `${ms}hair30`;
        const beardKey = `${ms}beard30`;
        const hbKey = `${ms}hairbeard60`;
        const minutesKey = `${ms}minutes`;
        const occKey = `${ms}occupancy`;

        const getNorm = (nk) => {
          if (nk in normRow) return normRow[nk];
          for (const k of Object.keys(normRow)) {
            if (k.startsWith(nk)) return normRow[k];
          }
          return "";
        };

        const hair = parseNumber(getNorm(hairKey));
        const beard = parseNumber(getNorm(beardKey));
        const hb = parseNumber(getNorm(hbKey));
        const minutes = parseNumber(getNorm(minutesKey));
        const occRaw = getNorm(occKey);
        let occ = parseNumber(occRaw);
        if (occRaw && !String(occRaw).includes("%") && occ > 1 && occ <= 100) occ = occ / 100;

        if (hair || beard || hb || minutes || occ) {
          out.push({
            Year: inferredYear,
            Month: m.name,
            MonthNumber: m.num,
            Barber: String(barber || "").trim(),
            Hair30: hair,
            Beard30: beard,
            HB60: hb,
            Minutes: minutes,
            Occupancy: occ,
          });
        }
      }
    }

    return out;
  }, []);

  // parse sheet smart: consolidated preferred, else wide monthly, else fallbacks
  const parseSheetSmart = useCallback((wb, sheetName) => {
    if (!wb || !sheetName) return;
    const ws = wb.Sheets[sheetName];
    if (!ws) return;

    let out = [];
    if (sheetLooksConsolidated(ws)) {
      out = parseConsolidatedSheet(ws, sheetName);
    } else if (sheetLooksWideMonthly(ws)) {
      out = parseWideMonthlySheet(ws, sheetName);
    } else {
      const tryConsol = parseConsolidatedSheet(ws, sheetName);
      if (tryConsol && tryConsol.length) out = tryConsol;
      else {
        const tryWide = parseWideMonthlySheet(ws, sheetName);
        out = tryWide || [];
      }
    }

    // setar dados e listas derivadas a partir do out (evita stale state)
    setConsolidated(out);
    const yrs = [...new Set(out.map((r) => r.Year))].filter(Boolean).sort();
    setYears(yrs.length ? yrs : [new Date().getFullYear()]);
    setSelectedYear(yrs[0] || new Date().getFullYear());
    const bars = [...new Set(out.map((r) => r.Barber))].filter(Boolean).sort();
    setBarbersList(bars);
    setSelectedBarber("All");
  }, [parseConsolidatedSheet, parseWideMonthlySheet]);

  // file upload
  function handleFile(e) {
    const file = e.target.files[0];
    if (!file) return;
    setFilePath(file.path || file.name);

    const reader = new FileReader();
    reader.onload = (evt) => {
      const data = evt.target.result;
      const wb = XLSX.read(data, { type: "array" });
      setRawWorkbook(wb);
      const sheets = wb.SheetNames || [];
      setAvailableSheets(sheets);

      const exactConsolidated = sheets.find((s) => /consolidated/i.test(s));
      const consolidatedLike = sheets.find((s) => {
        try {
          const ws = wb.Sheets[s];
          return sheetLooksConsolidated(ws);
        } catch {
          return false;
        }
      });
      const wideLike = sheets.find((s) => {
        try {
          const ws = wb.Sheets[s];
          return sheetLooksWideMonthly(ws);
        } catch {
          return false;
        }
      });

      const prefer = exactConsolidated || consolidatedLike || wideLike || sheets[0];
      setSelectedSheet(prefer || null);

      if (prefer) {
        // parse inteligente e derivar listas a partir do resultado (sem usar consolidated stale)
        let out = [];
        if (sheetLooksConsolidated(wb.Sheets[prefer])) {
          out = parseConsolidatedSheet(wb.Sheets[prefer], prefer);
        } else {
          out = parseWideMonthlySheet(wb.Sheets[prefer], prefer);
        }
        setConsolidated(out);
        const yrs = [...new Set(out.map((r) => r.Year))].filter(Boolean).sort();
        setYears(yrs.length ? yrs : [new Date().getFullYear()]);
        setSelectedYear(yrs[0] || new Date().getFullYear());
        const bars = [...new Set(out.map((r) => r.Barber))].filter(Boolean).sort();
        setBarbersList(bars);
        setSelectedBarber("All");
      }
    };
    reader.readAsArrayBuffer(file);
  }

  // reparse when user selects another sheet
  useEffect(() => {
    if (!rawWorkbook || !selectedSheet) return;
    parseSheetSmart(rawWorkbook, selectedSheet);
  }, [rawWorkbook, selectedSheet, parseSheetSmart]);

  // --- derived UI data ---
  const filtered = useMemo(() => {
    if (!selectedYear) return consolidated;
    return consolidated.filter(
      (r) => r.Year === selectedYear && (selectedBarber === "All" || r.Barber === selectedBarber)
    );
  }, [consolidated, selectedYear, selectedBarber]);

  const totalsByBarber = useMemo(() => {
    const map = {};
    consolidated.forEach((r) => {
      const name = r.Barber || "—";
      if (!map[name]) map[name] = { Minutes: 0, Hair30: 0, Beard30: 0, HB60: 0 };
      map[name].Minutes += Number(r.Minutes || 0);
      map[name].Hair30 += Number(r.Hair30 || 0);
      map[name].Beard30 += Number(r.Beard30 || 0);
      map[name].HB60 += Number(r.HB60 || 0);
    });
    return Object.keys(map).map((k) => ({ Barber: k, ...map[k] })).sort((a, b) => b.Minutes - a.Minutes);
  }, [consolidated]);

  const monthlyTrend = useMemo(() => {
    const months = Array.from({ length: 12 }, (_, i) => i + 1);
    const res = months.map((m) => ({ MonthNumber: m }));
    years.forEach((yr) => {
      months.forEach((mn) => {
        const sum = consolidated.filter((r) => r.Year === yr && r.MonthNumber === mn).reduce((s, x) => s + Number(x.Minutes || 0), 0);
        res[mn - 1][yr] = sum;
      });
    });
    return res;
  }, [consolidated, years]);

  function exportExcel() {
    if (!consolidated.length) return;
    const wb = XLSX.utils.book_new();
    const wsData = consolidated.map((r) => ({
      Year: r.Year,
      Month: r.Month,
      MonthNumber: r.MonthNumber,
      Barber: r.Barber,
      Hair30: r.Hair30,
      Beard30: r.Beard30,
      HB60: r.HB60,
      Minutes: r.Minutes,
      Occupancy: r.Occupancy,
    }));
    const ws = XLSX.utils.json_to_sheet(wsData);
    XLSX.utils.book_append_sheet(wb, ws, "Consolidated_export");
    XLSX.writeFile(wb, "ocupacao_barbearia_export.xlsx");
  }

  // path do arquivo que você subiu (disponível no ambiente)
  const exampleFilePath = "/mnt/data/Taxa de ocupação Barbearia do Kelvin.xlsx";

  return (
    <div className="occupancy-app p-6 max-w-7xl mx-auto">
      <motion.div initial={{ opacity: 0, y: -6 }} animate={{ opacity: 1, y: 0 }} className="mb-6">
        <h1 className="text-2xl font-bold">App — Taxa de Ocupação (Barbearia)</h1>
        <p className="text-sm text-gray-400">Faça upload da planilha; o app buscará por um consolidated pronto ou por uma sheet com colunas mensais (modelo tipo "Barbers"). Colunas extras serão descartadas automaticamente.</p>
      </motion.div>

      <div className="occupancy-controls flex gap-4 mb-6 items-center">
        <label className="flex items-center gap-2 bg-white/5 border border-gray-700 rounded-2xl px-4 py-2 cursor-pointer hover:scale-[1.01] transition">
          <Upload size={16} />
          <input type="file" accept=".xlsx,.xls" onChange={handleFile} className="hidden" />
          <span>Upload Excel</span>
        </label>

        <button onClick={exportExcel} className={`flex items-center gap-2 px-4 py-2 rounded-2xl text-white ${consolidated.length ? "bg-indigo-600" : "bg-gray-600/60 cursor-not-allowed"}`} disabled={!consolidated.length}>
          <Download size={16} /> Exportar Consolidado
        </button>

        <div className="ml-auto flex gap-3 items-center">
          <select value={selectedSheet || ""} onChange={(e) => setSelectedSheet(e.target.value)} className="px-3 py-2 rounded bg-transparent border border-gray-700">
            <option value="">Escolha a sheet</option>
            {availableSheets.map((s) => <option key={s} value={s}>{s}</option>)}
          </select>

          <select value={selectedYear || ""} onChange={(e) => setSelectedYear(Number(e.target.value) || null)} className="px-3 py-2 rounded bg-transparent border border-gray-700">
            <option value="">Todos os anos</option>
            {years.map((y) => <option key={y} value={y}>{y}</option>)}
          </select>

          <select value={selectedBarber} onChange={(e) => setSelectedBarber(e.target.value)} className="px-3 py-2 rounded bg-transparent border border-gray-700">
            <option value="All">Todos os Barbeiros</option>
            {barbersList.map((b) => <option key={b} value={b}>{b}</option>)}
          </select>
        </div>
      </div>

      {/* charts + tabela */}
      <div className="occupancy-grid three-cols grid grid-cols-1 lg:grid-cols-3 gap-4 mb-6">
        <div className="card bg-white/5 p-4 rounded-2xl shadow-md border border-gray-700">
          <h3 className="font-semibold mb-2">Top Barbeiros (por minutos)</h3>
          <div className="top-list space-y-2">
            {totalsByBarber.length ? totalsByBarber.slice(0, 5).map((b, i) => (
              <div key={b.Barber} className="row flex justify-between">
                <div className="text-sm text-gray-100">{i + 1}. {b.Barber}</div>
                <div className="mono font-mono text-sm text-gray-200">{Math.round(b.Minutes)}</div>
              </div>
            )) : <div className="text-sm text-gray-400">Nenhum dado carregado</div>}
          </div>
        </div>

        <div className="card bg-white/5 p-4 rounded-2xl shadow-md border border-gray-700 col-span-2">
          <h3 className="font-semibold mb-2">Tendência Mensal</h3>
          <ResponsiveContainer width="100%" height={240}>
            <LineChart data={monthlyTrend}>
              <CartesianGrid strokeDasharray="3 3" />
              <XAxis dataKey="MonthNumber" />
              <YAxis />
              <Tooltip />
              <Legend />
              {years.map((y, idx) => <Line key={y} type="monotone" dataKey={String(y)} stroke={COLORS[idx % COLORS.length]} />)}
            </LineChart>
          </ResponsiveContainer>
        </div>
      </div>

      <div className="occupancy-grid two-cols grid grid-cols-1 lg:grid-cols-2 gap-4 mb-6">
        <div className="card bg-white/5 p-4 rounded-2xl shadow-md border border-gray-700">
          <h3 className="font-semibold mb-2">Gráfico por Barbeiro</h3>
          <ResponsiveContainer width="100%" height={300}>
            <BarChart data={totalsByBarber} layout="vertical">
              <CartesianGrid strokeDasharray="3 3" />
              <XAxis type="number" />
              <YAxis dataKey="Barber" type="category" width={140} />
              <Tooltip />
              <Bar dataKey="Minutes" fill={COLORS[0]} />
            </BarChart>
          </ResponsiveContainer>
        </div>

        <div className="card bg-white/5 p-4 rounded-2xl shadow-md border border-gray-700">
          <h3 className="font-semibold mb-2">Distribuição por Tipo de Serviço (Ano Selecionado)</h3>
          <ResponsiveContainer width="100%" height={300}>
            <PieChart>
              {(() => {
                const displayYear = selectedYear || years[0];
                const svc = consolidated.filter((r) => r.Year === displayYear).reduce((acc, r) => { acc.Hair30 += Number(r.Hair30 || 0); acc.Beard30 += Number(r.Beard30 || 0); acc.HB60 += Number(r.HB60 || 0); return acc; }, { Hair30: 0, Beard30: 0, HB60: 0 });
                const data = [{ name: "Hair30", value: svc.Hair30 }, { name: "Beard30", value: svc.Beard30 }, { name: "Hair+Beard", value: svc.HB60 }];
                return <Pie data={data} dataKey="value" nameKey="name" cx="50%" cy="50%" outerRadius={80} label>{data.map((entry, idx) => <Cell key={idx} fill={COLORS[idx % COLORS.length]} />)}</Pie>;
              })()}
            </PieChart>
          </ResponsiveContainer>
        </div>
      </div>

      <div className="card bg-white/5 p-4 rounded-2xl shadow-md border border-gray-700 mb-6">
        <h3 className="font-semibold mb-2">Tabela Consolidada</h3>
        <div className="table-wrap overflow-auto max-h-72">
          <table className="table w-full text-sm">
            <thead className="sticky top-0 bg-gray-900/50">
              <tr>
                <th className="p-2 text-left">Year</th>
                <th className="p-2 text-left">Month</th>
                <th className="p-2 text-left">Barber</th>
                <th className="p-2 text-right">Hair30</th>
                <th className="p-2 text-right">Beard30</th>
                <th className="p-2 text-right">HB60</th>
                <th className="p-2 text-right">Minutes</th>
                <th className="p-2 text-right">Occupancy</th>
              </tr>
            </thead>
            <tbody>
              {filtered.slice(0, 200).map((r, idx) => (
                <tr key={idx} className={idx % 2 ? "bg-white/2" : "bg-transparent"}>
                  <td className="p-2">{r.Year}</td>
                  <td className="p-2">{r.Month}</td>
                  <td className="p-2">{r.Barber}</td>
                  <td className="p-2 text-right">{r.Hair30}</td>
                  <td className="p-2 text-right">{r.Beard30}</td>
                  <td className="p-2 text-right">{r.HB60}</td>
                  <td className="p-2 text-right">{Math.round(Number(r.Minutes || 0))}</td>
                  <td className="p-2 text-right">{(Number(r.Occupancy || 0) * 100).toFixed(2)}%</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>

      <div className="flex gap-3 actions">
        <button onClick={() => window.print()} className="px-4 py-2 rounded bg-gray-800 text-white">Imprimir / Exportar PDF</button>

        {filePath ? (
          <a href={filePath} className="px-4 py-2 rounded bg-indigo-600 text-white">Abrir arquivo carregado</a>
        ) : (
          <a href={exampleFilePath} className="px-4 py-2 rounded bg-indigo-600 text-white">Abrir arquivo de exemplo</a>
        )}
      </div>

      <div className="helper mt-8 text-xs">Dica: você pode subir qualquer arquivo com a estrutura esperada — o app vai escolher a sheet adequada automaticamente.</div>
    </div>
  );
}
