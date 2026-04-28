import { useState, useEffect, useMemo, useCallback, useRef } from "react";
import { BarChart, Bar, PieChart, Pie, Cell, XAxis, YAxis, CartesianGrid, Tooltip, Legend, ResponsiveContainer } from "recharts";
import { Search, Plus, Edit2, Trash2, Download, Upload, Filter, X, ChevronDown, ChevronUp, Smartphone, Users, DollarSign, AlertTriangle, CheckCircle, Activity, Save, Eye, ArrowUpRight, ArrowDownRight, BarChart3, Table, LayoutDashboard, FileSpreadsheet, Clock, Shield, MapPin, Building, Briefcase, Phone, Wifi, Settings, Menu, XCircle, Check, Database, Calendar } from "lucide-react";
import Papa from "papaparse";
import * as XLSX from "xlsx";

const loadRealData = async () => {
  try {
    const r = await window.storage.get("sedapal-cel");
    return r?.value ? JSON.parse(r.value) : [];
  } catch {
    return [];
  }
};

const FIELD_MAP = [
  { key:"ficha", label:"Ficha", icon:FileSpreadsheet, required:true },
  { key:"controlEquipo", label:"Control de Equipo", icon:Shield },
  { key:"nombre", label:"Apellidos y Nombres", icon:Users },
  { key:"sede", label:"Sede", icon:Building },
  { key:"gerencia", label:"Gerencia", icon:Briefcase },
  { key:"equipoFuncional", label:"Equipo Funcional", icon:Users },
  { key:"enProduccion", label:"En Producción", icon:Activity },
  { key:"estado3", label:"Estado", icon:CheckCircle },
  { key:"seguimiento", label:"Seguimiento", icon:Eye },
  { key:"sustentos", label:"Sustentos", icon:FileSpreadsheet },
  { key:"cargo", label:"Cargo", icon:Briefcase },
  { key:"nLinea", label:"N° de Línea", icon:Phone },
  { key:"gammaOTipo", label:"Gama / Tipo", icon:Smartphone },
  { key:"marca", label:"Marca", icon:Smartphone },
  { key:"modelo", label:"Modelo", icon:Smartphone },
  { key:"imei", label:"IMEI", icon:Shield },
  { key:"ubicacion", label:"Ubicación", icon:MapPin },
  { key:"planDatos", label:"Plan de Datos", icon:Wifi },
  { key:"planVoz", label:"Plan de Voz", icon:Phone },
  { key:"costoPlan", label:"Costo del Plan (S/)", icon:DollarSign },
  { key:"tipoAsignacion", label:"Tipo Asignación", icon:Settings },
  { key:"enProduccion2", label:"En Producción (2)", icon:Activity },
  { key:"detalleCondicion", label:"Detalle Condición", icon:AlertTriangle },
  { key:"ticket", label:"Ticket", icon:FileSpreadsheet },
];

const EXCEL_COL_MAP = {
  "ID":"id",
  "Control de equipo":"controlEquipo",
  "Sede":"Sede",
  "Gerencia":"Gerencia",
  "Equipo Funcional":"equipoFuncional",
  "Ficha":"ficha",
  "Apellidos y Nombres":"nombre",
  "En producción":"enProduccion",
  "Estado 3":"Estado 3",
  "Seguimiento a equipos":"seguimiento",
  "Sustentos de equipos":"sustentos",
  "Cargo":"cargo",
  "N° de Línea":"nLinea",
  "Gamma o Tipo":"Gamma o Tipo",
  "Marca":"Marca",
  "Modelo":"Modelo",
  "IMEI":"IMEI",
  "Ubicación de equipos":"ubicacion",
  "Plan de Datos":"planDatos",
  "Plan de Voz":"planVoz",
  "Costo del Plan":"costoPlan",
  "Tipo de Asignacion":"tipoAsignacion",
  "EN PRODUCCION2":"EN PRODUCCION2",
  "Detalle de Condicion":"detalleCondicion",
  "Ticket":"ticket",
};

const DATABASES = [
  { id: "celulares", name: "Base Celulares", key: "sedapal-cel-v3" },
  { id: "marcamodelo", name: "Base Marca y Modelo", key: "sedapal-marcamodelo-v1" },
  { id: "app", name: "Base APP", key: "sedapal-app-v1" },
  { id: "zonas", name: "Base Zonas / Responsables", key: "sedapal-zonas-v1" },
  { id: "custodia", name: "Base Custodia", key: "sedapal-custodia-v1" },
  { id: "tecnicos", name: "Base Técnicos", key: "sedapal-tecnicos-v1" },
  { id: "maestro", name: "Base Maestro", key: "sedapal-maestro-v1" },
];

const P = {
  primary:"#005B8D", primaryDark:"#003E5C", primaryLight:"#E8F4FA",
  accent:"#0092D0", accentSoft:"#B8DFF0",
  surface:"#FFFFFF", surfaceAlt:"#F5F9FC", surfaceHover:"#EBF3F9",
  border:"#D4E4EE", borderLight:"#E8F0F6",
  text:"#1A2B3C", textSecondary:"#5A7080", textMuted:"#8DA4B4",
  success:"#0F8A5F", successBg:"#E6F5EF",
  warning:"#C67D1A", warningBg:"#FDF3E4",
  danger:"#C23B3B", dangerBg:"#FCEAEA",
  info:"#0074AB", infoBg:"#E1F0F9",
};
const CC = ["#005B8D","#0092D0","#00B4D8","#48CAE4","#90E0EF","#0F8A5F","#C67D1A","#8E6FBF","#C23B3B","#2D9CDB"];

const countBy = (arr, key) => {
  const m = {};
  arr.forEach(i => { const v = i[key] || "Sin dato"; m[v] = (m[v]||0)+1; });
  return Object.entries(m).map(([name,value])=>({name,value})).sort((a,b)=>b.value-a.value);
};

const WaterDrop = ({ size = 36 }) => (
  <svg width={size} height={size} viewBox="0 0 64 64" fill="none">
    <defs>
      <linearGradient id="dg" x1="32" y1="4" x2="32" y2="60" gradientUnits="userSpaceOnUse">
        <stop offset="0%" stopColor="#48CAE4"/><stop offset="50%" stopColor="#0092D0"/><stop offset="100%" stopColor="#005B8D"/>
      </linearGradient>
      <radialGradient id="ds" cx="0.35" cy="0.3" r="0.5">
        <stop offset="0%" stopColor="white" stopOpacity="0.5"/><stop offset="100%" stopColor="white" stopOpacity="0"/>
      </radialGradient>
    </defs>
    <path d="M32 4C32 4 12 30 12 42C12 53 21 62 32 62C43 62 52 53 52 42C52 30 32 4 32 4Z" fill="url(#dg)"/>
    <path d="M32 4C32 4 12 30 12 42C12 53 21 62 32 62C43 62 52 53 52 42C52 30 32 4 32 4Z" fill="url(#ds)"/>
    <ellipse cx="24" cy="34" rx="6" ry="8" fill="white" opacity="0.18" transform="rotate(-15 24 34)"/>
  </svg>
);

const WaterDropSmall = () => (
  <svg width="16" height="16" viewBox="0 0 64 64" fill="none">
    <path d="M32 4C32 4 12 30 12 42C12 53 21 62 32 62C43 62 52 53 52 42C52 30 32 4 32 4Z" fill={P.accent} opacity="0.55"/>
  </svg>
);

const KPICard = ({ icon: Icon, label, value, sub, color, trend }) => (
  <div style={{ background:P.surface, border:`1px solid ${P.borderLight}`, borderRadius:14, padding:"20px 22px", display:"flex", alignItems:"flex-start", gap:14, flex:"1 1 210px", minWidth:210, position:"relative", overflow:"hidden", boxShadow:"0 1px 4px rgba(0,91,141,0.06)" }}>
    <div style={{ position:"absolute", top:0, left:0, right:0, height:3, background:`linear-gradient(90deg, ${color}, ${color}40)` }}/>
    <div style={{ width:42, height:42, borderRadius:11, display:"flex", alignItems:"center", justifyContent:"center", background:`${color}12`, color, flexShrink:0 }}><Icon size={20}/></div>
    <div style={{ flex:1 }}>
      <div style={{ fontSize:11, color:P.textMuted, textTransform:"uppercase", letterSpacing:1.2, marginBottom:3, fontFamily:"'IBM Plex Mono',monospace", fontWeight:500 }}>{label}</div>
      <div style={{ fontSize:26, fontWeight:700, color:P.text, fontFamily:"'Plus Jakarta Sans',sans-serif", lineHeight:1 }}>{value}</div>
      {sub && <div style={{ fontSize:11, color:P.textSecondary, marginTop:5, display:"flex", alignItems:"center", gap:4 }}>
        {trend==="up" && <ArrowUpRight size={13} color={P.success}/>}
        {trend==="down" && <ArrowDownRight size={13} color={P.danger}/>}
        {sub}
      </div>}
    </div>
  </div>
);

const ChartCard = ({ title, children }) => (
  <div style={{ background:P.surface, border:`1px solid ${P.borderLight}`, borderRadius:14, padding:22, minHeight:310, boxShadow:"0 1px 4px rgba(0,91,141,0.05)" }}>
    <h3 style={{ fontSize:13, color:P.text, marginBottom:18, fontFamily:"'Plus Jakarta Sans',sans-serif", fontWeight:700, display:"flex", alignItems:"center", gap:8, letterSpacing:0.2 }}>
      <WaterDropSmall/>{title}
    </h3>
    {children}
  </div>
);

const CustomTooltip = ({ active, payload, label }) => {
  if (!active||!payload?.length) return null;
  return (
    <div style={{ background:P.surface, border:`1px solid ${P.border}`, borderRadius:10, padding:"10px 14px", boxShadow:"0 6px 24px rgba(0,91,141,0.12)" }}>
      <div style={{ color:P.textMuted, fontSize:11, marginBottom:4, fontFamily:"'IBM Plex Mono',monospace" }}>{label}</div>
      {payload.map((p,i)=>(<div key={i} style={{ color:p.color||P.text, fontSize:13, fontWeight:600 }}>{p.name}: {typeof p.value==="number"&&p.name?.includes("Costo")?`S/ ${p.value.toFixed(2)}`:p.value}</div>))}
    </div>
  );
};

const ModalOverlay = ({ children, onClose }) => (
  <div onClick={onClose} style={{ position:"fixed", inset:0, background:"rgba(0,43,66,0.45)", backdropFilter:"blur(6px)", display:"flex", alignItems:"center", justifyContent:"center", zIndex:1000, padding:20 }}>
    <div onClick={e=>e.stopPropagation()} style={{ background:P.surface, border:`1px solid ${P.border}`, borderRadius:18, width:"100%", maxWidth:740, maxHeight:"85vh", overflow:"auto", padding:32, boxShadow:"0 20px 60px rgba(0,91,141,0.18)" }}>
      {children}
    </div>
  </div>
);

const StatusBadge = ({ value }) => {
  const m = { "Activo":{bg:P.successBg,c:P.success}, "Inactivo":{bg:"#F0F0F0",c:"#777"}, "En reparación":{bg:P.warningBg,c:P.warning}, "Baja":{bg:P.dangerBg,c:P.danger} };
  const s = m[value]||{bg:P.infoBg,c:P.info};
  return <span style={{ padding:"3px 11px", borderRadius:20, fontSize:11, fontWeight:600, background:s.bg, color:s.c, whiteSpace:"nowrap" }}>{value}</span>;
};

export default function Dashboard() {
  const [data, setData] = useState([]);
  const [view, setView] = useState("dashboard");
  const [search, setSearch] = useState("");
  const [filters, setFilters] = useState({ sede:[], gerencia:[], marca:[], modelo:[], estado:[], gama:[], enProduccion:[] });
  const [showForm, setShowForm] = useState(false);
  const [editItem, setEditItem] = useState(null);
  const [formData, setFormData] = useState({});
  const [formError, setFormError] = useState("");
  const [sortCol, setSortCol] = useState(null);
  const [sortDir, setSortDir] = useState("asc");
  const [toast, setToast] = useState(null);
  const [lastBackup, setLastBackup] = useState(null);
  const [showDetail, setShowDetail] = useState(null);
  const [sidebarOpen, setSidebarOpen] = useState(true);
  const [showImportModal, setShowImportModal] = useState(false);
  const [showExportModal, setShowExportModal] = useState(false);
  const [baseTimestamps, setBaseTimestamps] = useState({});
  const [loadedBases, setLoadedBases] = useState({});
  const [confirmDialog, setConfirmDialog] = useState(null);
  const fileRef = useRef();

  useEffect(() => {
      // Cargar datos iniciales de JSON si existen
      try {
        const response = await fetch("./inventario_1509.json");
        if (response.ok) {
          const jsonData = await response.json();
          setData(jsonData);
          await window.storage.set("sedapal-cel", JSON.stringify(jsonData));
        }
      } catch (e) {}

    (async () => {
      try {
        const r = await window.storage.get("sedapal-cel");
        if (r?.value) setData(JSON.parse(r.value));
        else setData([]);
        const b = await window.storage.get("sedapal-bk-t");
        if (b?.value) setLastBackup(b.value);
        
        // Load base timestamps
        const timestamps = {};
        const bases = {};
        for (const db of DATABASES) {
          const ts = await window.storage.get(`${db.key}-ts`);
          if (ts?.value) timestamps[db.id] = ts.value;
          const data = await window.storage.get(db.key);
          if (data?.value) {
            try {
              bases[db.id] = JSON.parse(data.value);
            } catch {
              // Si no es JSON válido, ignorar
              bases[db.id] = [];
            }
          }
        }
        setBaseTimestamps(timestamps);
        setLoadedBases(bases);
      } catch { setData([]); }
    })();
  }, []);

  const saveData = useCallback(async (nd) => {
    setData(nd);
    try { await window.storage.set("sedapal-cel", JSON.stringify(nd)); } catch {}
  }, []);

  const doBackup = async () => {
    try {
      const ts = new Date().toISOString();
      await window.storage.set(`sedapal-bk-${Date.now()}`, JSON.stringify(data));
      await window.storage.set("sedapal-bk-t", ts);
      setLastBackup(ts);
      showToast("Backup guardado correctamente","success");
    } catch { showToast("Error al guardar backup","error"); }
  };

  const showToast = (msg, type="info") => { setToast({msg,type}); setTimeout(()=>setToast(null),3500); };

  const handleImportBase = async (e, baseId) => {
    const file = e.target.files[0]; if (!file) return;
    const db = DATABASES.find(d => d.id === baseId);
    if (!db) return;
    
    try {
      let parsed;
      const fileName = file.name.toLowerCase();
      
      if (fileName.endsWith('.xlsx') || fileName.endsWith('.xls')) {
        const buffer = await file.arrayBuffer();
        const workbook = XLSX.read(buffer);
        const worksheet = workbook.Sheets[workbook.SheetNames[0]];
        const data = XLSX.utils.sheet_to_json(worksheet, { defval: "" });
        parsed = { data };
      } else {
        const text = await file.text();
        parsed = Papa.parse(text, { header: true, skipEmptyLines: true });
      }
      
      if (!parsed.data || parsed.data.length === 0) { showToast("Archivo vacío", "error"); return; }
      
      const fileColumns = Object.keys(parsed.data[0]).map(c => c.replace(/[\n\r]/g, "").trim()).filter(Boolean);
      
      if (baseId === "celulares") {
        const expectedColumns = Object.keys(EXCEL_COL_MAP);
        const invalidHeaders = fileColumns.filter(col => !expectedColumns.find(exp => exp.toLowerCase() === col.toLowerCase()));
        const missingColumns = expectedColumns.filter(exp => !fileColumns.find(file => file.toLowerCase() === exp.toLowerCase()));
        
        if (invalidHeaders.length > 0 || missingColumns.length > 0) {
          let msg = "Validación de cabeceras:\n";
          if (invalidHeaders.length > 0) msg += `\n❌ No reconocidas: ${invalidHeaders.join(", ")}`;
          if (missingColumns.length > 0) msg += `\n❌ Faltantes: ${missingColumns.join(", ")}`;
          setConfirmDialog({ title: "Validación", message: msg, isWarning: true, onConfirm: () => proceedImport(file, baseId, db, parsed), onCancel: () => setConfirmDialog(null) });
          return;
        }
      }
      
      proceedImport(file, baseId, db, parsed);
    } catch(err) { showToast("Error: " + err.message, "error"); }
    e.target.value = "";
  };

  const proceedImport = (file, baseId, db, parsed) => {
    setConfirmDialog({
      title: `Actualizar ${db.name}`,
      message: `¿Estás seguro de actualizar ${db.name}?`,
      onConfirm: async () => {
        try {
          const ts = new Date().toISOString();
          if (baseId === "celulares") {
            const mapped = parsed.data.map((row, i) => {
              const item = { id: Date.now() + i };
              Object.entries(row).forEach(([k, v]) => {
                const ck = k.replace(/[\n\r]/g, "").trim();
                const mk = EXCEL_COL_MAP[ck];
                if (mk) item[mk] = mk === "costoPlan" ? parseFloat(v) || 0 : String(v || "");
              });
              return item;
            });
            
            // Check for records without Ficha
            const withoutFicha = mapped.filter(item => !item.ficha || !item.ficha.trim());
            
            if (withoutFicha.length > 0) {
              const msg = `⚠️ Se encontraron ${withoutFicha.length} registros sin Ficha\n\nTotal de registros: ${mapped.length}\nRegistros con Ficha: ${mapped.length - withoutFicha.length}\nRegistros sin Ficha: ${withoutFicha.length}\n\n¿Deseas continuar e importar TODOS los registros?`;
              setConfirmDialog({
                title: "Advertencia: Registros sin Ficha",
                message: msg,
                isWarning: true,
                onConfirm: async () => {
                  if (mapped.length > 0) {
                    await saveData(mapped);
                    try { await window.storage.set(`${db.key}-ts`, ts); } catch {}
                    setBaseTimestamps({...baseTimestamps, [baseId]: ts});
                    setLoadedBases({...loadedBases, [baseId]: mapped});
                    showToast(`${mapped.length} registros importados (${withoutFicha.length} sin Ficha)`, "success");
                  }
                  setConfirmDialog(null);
                },
                onCancel: () => setConfirmDialog(null)
              });
              return;
            }
            
            if (mapped.length > 0) {
              await saveData(mapped);
              try { await window.storage.set(`${db.key}-ts`, ts); } catch {}
              setBaseTimestamps({...baseTimestamps, [baseId]: ts});
              setLoadedBases({...loadedBases, [baseId]: mapped});
              showToast(`${mapped.length} registros actualizados`, "success");
            }
          } else {
            const stored = parsed.data.filter(row => Object.values(row).some(v => v?.toString().trim()));
            if (stored.length > 0) {
              try { await window.storage.set(db.key, JSON.stringify(stored)); await window.storage.set(`${db.key}-ts`, ts); } catch {}
              setBaseTimestamps({...baseTimestamps, [baseId]: ts});
              setLoadedBases({...loadedBases, [baseId]: stored});
              showToast(`${stored.length} registros actualizados`, "success");
            }
          }
          setConfirmDialog(null);
        } catch(err) { showToast("Error: " + err.message, "error"); setConfirmDialog(null); }
      },
      onCancel: () => { setConfirmDialog(null); }
    });
  };

  const handleExport = async () => {
    try {
      const XLSX = window.XLSX || await import("https://unpkg.com/xlsx@0.18.5/dist/xlsx.full.min.js");
      const exp = data.map(r => { const row={}; Object.entries(EXCEL_COL_MAP).forEach(([ec,ak])=>{ row[ec]=r[ak]||""; }); return row; });
      const ws = XLSX.utils.json_to_sheet(exp);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, "Inventario de Celulares");
      XLSX.writeFile(wb, `Inventario_Celulares_Sedapal_${new Date().toISOString().slice(0,10)}.xlsx`);
      showToast("Exportado correctamente","success");
    } catch(err) { showToast("Error: "+err.message,"error"); }
  };

  const handleExportBase = async (baseId, format) => {
    try {
      const baseData = loadedBases[baseId] || data;
      if (!baseData || baseData.length === 0) { showToast("No hay datos para exportar", "error"); return; }
      
      const fileName = `${DATABASES.find(d=>d.id===baseId).name}_${new Date().toISOString().slice(0,10)}`;
      
      let exportHeaders = Object.keys(baseData[0]);
      let exportData = baseData;
      
      if (baseId === "celulares") {
        exportHeaders = FIELD_MAP.map(f => f.label);
        const keyOrder = FIELD_MAP.map(f => f.key);
        exportData = baseData.map(row => {
          const newRow = {};
          keyOrder.forEach((key, idx) => { newRow[exportHeaders[idx]] = row[key] || ""; });
          return newRow;
        });
      }
      
      if (format === 'csv') {
        const csv = [exportHeaders];
        exportData.forEach(row => csv.push(Object.values(row).map(v => `"${String(v).replace(/"/g, '""')}"`)));
        const blob = new Blob(['\uFEFF' + csv.map(row => Array.isArray(row) ? row.join(',') : row).join('\n')], { type: 'text/csv' });
        const link = document.createElement('a');
        link.href = URL.createObjectURL(blob);
        link.download = fileName + '.csv';
        link.click();
        showToast("CSV exportado", "success");
      } else if (format === 'xlsx') {
        const XLSX = window.XLSX || await import("https://unpkg.com/xlsx@0.18.5/dist/xlsx.full.min.js");
        const ws = XLSX.utils.json_to_sheet(exportData, { header: exportHeaders });
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, "Datos");
        XLSX.writeFile(wb, fileName + '.xlsx');
        showToast("Excel exportado", "success");
      } else if (format === 'pdf') {
        const csvContent = [exportHeaders.join(',')];
        exportData.forEach(row => csvContent.push(Object.values(row).map(v => `"${String(v).replace(/"/g, '""')}"`).join(',')));
        const blob = new Blob([csvContent.join('\n')], { type: 'text/plain' });
        const link = document.createElement('a');
        link.href = URL.createObjectURL(blob);
        link.download = fileName + '.pdf';
        link.click();
        showToast("PDF exportado", "success");
      }
    } catch(err) { showToast("Error en exportación: " + err.message, "error"); }
  };

  const filtered = useMemo(() => {
    let d = [...data];
    if (search) { const s=search.toLowerCase(); d=d.filter(r=>Object.values(r).some(v=>String(v).toLowerCase().includes(s))); }
    if (filters.sede.length > 0) d=d.filter(r=>filters.sede.includes(r['Sede']));
    if (filters.gerencia.length > 0) d=d.filter(r=>filters.gerencia.includes(r['Gerencia']));
    if (filters.marca.length > 0) d=d.filter(r=>filters.marca.includes(r['Marca']));
    if (filters.modelo.length > 0) d=d.filter(r=>filters.modelo.includes(r['Modelo']));
    if (filters.estado.length > 0) d=d.filter(r=>filters.estado.includes(r['Estado 3']));
    if (filters.gama.length > 0) d=d.filter(r=>filters.gama.includes(r['Gamma o Tipo']));
    if (filters.enProduccion.length > 0) d=d.filter(r=>filters.enProduccion.includes(r['EN PRODUCCION2']));
    if (sortCol) { d.sort((a,b)=>{ const va=a[sortCol],vb=b[sortCol]; const c=typeof va==="number"?va-vb:String(va||"").localeCompare(String(vb||"")); return sortDir==="asc"?c:-c; }); }
    return d;
  }, [data, search, filters, sortCol, sortDir]);

  const uniqueVals = (key) => [...new Set(data.map(r=>r[key] || r['Sede'] || r['Gerencia'] || r['Marca'] || r['Modelo'] || r['Estado 3'] || r['Gamma o Tipo'] || r['EN PRODUCCION2']).filter(Boolean))].sort();

  const openNew = () => { setEditItem(null); setFormData({}); setFormError(""); setShowForm(true); };
  const openEdit = (item) => { setEditItem(item); setFormData({...item}); setFormError(""); setShowForm(true); };
  const handleSave = async () => {
    if (!formData.ficha || !formData.ficha.trim()) { setFormError("La Ficha es obligatoria. No se puede registrar sin este campo."); return; }
    if (!editItem && data.some(r => r.ficha === formData.ficha.trim())) { setFormError(`Ya existe un equipo con la Ficha "${formData.ficha}".`); return; }
    setFormError("");
    if (editItem) { await saveData(data.map(r => r.id===editItem.id ? {...r,...formData, costoPlan:parseFloat(formData.costoPlan)||0} : r)); showToast("Equipo actualizado","success"); }
    else { await saveData([...data, {...formData, id:Date.now(), costoPlan:parseFloat(formData.costoPlan)||0}]); showToast("Equipo registrado","success"); }
    setShowForm(false);
  };
  const handleDelete = async (id) => { await saveData(data.filter(r=>r.id!==id)); showToast("Equipo eliminado","info"); };

  const total = data.length;
  const activos = data.filter(r=>r.estado3==="Activo").length;
  const enRep = data.filter(r=>r.estado3==="En reparación").length;
  const costoTotal = data.reduce((s,r)=>s+(r.costoPlan||0),0);
  const pend = data.filter(r=>r.seguimiento==="Pendiente"||r.seguimiento==="Observado").length;

  const byMarca = countBy(filtered,"marca");
  const bySede = countBy(filtered,"sede");
  const byEstado = countBy(filtered,"estado3");
  const byGerencia = countBy(filtered,"gerencia");
  const byGama = countBy(data,"gammaOTipo");
  const byAsignacion = countBy(data,"tipoAsignacion");
  const costByGerencia = useMemo(() => {
    const m={}; data.forEach(r=>{ const g=r.gerencia||"Sin dato"; m[g]=(m[g]||0)+(r.costoPlan||0); });
    return Object.entries(m).map(([name,costo])=>({name,costo:Math.round(costo*100)/100})).sort((a,b)=>b.costo-a.costo);
  }, [data]);

  const clearFilters = () => setFilters({sede:[],gerencia:[],marca:[],modelo:[],estado:[],gama:[],enProduccion:[]});
  const afc = Object.values(filters).filter(v => Array.isArray(v) ? v.length > 0 : v).length;
  const tFields = ["ficha","controlEquipo","nombre","sede","gerencia","marca","modelo","estado3","costoPlan","tipoAsignacion"];

  const iStyle = { width:"100%", padding:"10px 12px", background:P.surfaceAlt, border:`1px solid ${P.border}`, borderRadius:9, color:P.text, fontSize:13, outline:"none", boxSizing:"border-box", fontFamily:"'Plus Jakarta Sans',sans-serif" };

  return (
    <div style={{ minHeight:"100vh", background:`linear-gradient(170deg, ${P.surfaceAlt} 0%, #EAF2F8 40%, #F7FBFD 100%)`, color:P.text, fontFamily:"'Plus Jakarta Sans',system-ui,sans-serif", display:"flex" }}>
      <link href="https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&family=IBM+Plex+Mono:wght@400;500;600&display=swap" rel="stylesheet"/>

      {/* SIDEBAR */}
      <div style={{ width:sidebarOpen?250:62, background:P.surface, borderRight:`1px solid ${P.border}`, transition:"width 0.3s", display:"flex", flexDirection:"column", flexShrink:0, overflow:"hidden", boxShadow:"2px 0 12px rgba(0,91,141,0.04)" }}>
        <div style={{ padding:"18px 14px", borderBottom:`1px solid ${P.borderLight}`, display:"flex", alignItems:"center", gap:10 }}>
          <button onClick={()=>setSidebarOpen(!sidebarOpen)} style={{ background:"none", border:"none", color:P.textSecondary, cursor:"pointer", padding:4, display:"flex" }}><Menu size={20}/></button>
          {sidebarOpen && <div style={{ display:"flex", alignItems:"center", gap:8 }}>
            <WaterDrop size={32}/>
            <div>
              <div style={{ fontSize:15, fontWeight:800, color:P.primary, whiteSpace:"nowrap", letterSpacing:0.5 }}>SEDAPAL</div>
              <div style={{ fontSize:8, color:P.textMuted, fontFamily:"'IBM Plex Mono',monospace", whiteSpace:"nowrap", letterSpacing:1.5 }}>CUADRO DE MANDO</div>
            </div>
          </div>}
        </div>
        {[{id:"dashboard",icon:LayoutDashboard,label:"Dashboard"},{id:"table",icon:Table,label:"Inventario"},{id:"bases",icon:Database,label:"Bases Cargadas"}].map(nav=>(
          <button key={nav.id} onClick={()=>setView(nav.id)} style={{
            display:"flex", alignItems:"center", gap:12, padding:"13px 16px", border:"none",
            background:view===nav.id?P.primaryLight:"transparent", color:view===nav.id?P.primary:P.textSecondary,
            cursor:"pointer", width:"100%", borderLeft:view===nav.id?`3px solid ${P.primary}`:"3px solid transparent",
            fontSize:13, fontWeight:view===nav.id?600:500, whiteSpace:"nowrap", transition:"all 0.2s"
          }}><nav.icon size={18}/>{sidebarOpen&&nav.label}</button>
        ))}
        <div style={{ marginTop:"auto", padding:14, borderTop:`1px solid ${P.borderLight}` }}>
          {sidebarOpen && lastBackup && <div style={{ fontSize:10, color:P.textMuted, fontFamily:"'IBM Plex Mono',monospace", marginBottom:8, display:"flex", alignItems:"center", gap:4 }}><Clock size={10}/> {new Date(lastBackup).toLocaleDateString("es-PE",{day:"2-digit",month:"short",year:"numeric",hour:"2-digit",minute:"2-digit"})}</div>}
          <button onClick={doBackup} style={{ width:"100%", padding:"9px 12px", background:P.primaryLight, border:`1px solid ${P.accentSoft}`, borderRadius:9, color:P.primary, cursor:"pointer", fontSize:12, fontWeight:600, display:"flex", alignItems:"center", gap:6, justifyContent:"center", marginBottom:6 }}><Save size={14}/>{sidebarOpen&&"Guardar Backup"}</button>
          <button onClick={() => showToast("Recuperación disponible cuando haya múltiples backups", "info")} style={{ width:"100%", padding:"9px 12px", background:P.infoBg, border:`1px solid ${P.info}30`, borderRadius:9, color:P.info, cursor:"pointer", fontSize:12, fontWeight:600, display:"flex", alignItems:"center", gap:6, justifyContent:"center" }}><Download size={14}/>{sidebarOpen&&"Recuperar Backup"}</button>
        </div>
      </div>

      {/* MAIN */}
      <div style={{ flex:1, overflow:"auto", maxHeight:"100vh" }}>
        {/* HEADER */}
        <div style={{ padding:"14px 28px", borderBottom:`1px solid ${P.borderLight}`, display:"flex", alignItems:"center", gap:14, flexWrap:"wrap", background:"rgba(255,255,255,0.85)", backdropFilter:"blur(12px)", position:"sticky", top:0, zIndex:100 }}>
          <div style={{ display:"flex", alignItems:"center", gap:10, marginRight:8 }}>
            <WaterDrop size={28}/>
            <div>
              <div style={{ fontSize:16, fontWeight:800, color:P.primary, letterSpacing:0.3 }}>Cuadro de Mando Sedapal</div>
              <div style={{ fontSize:10, color:P.textMuted, fontFamily:"'IBM Plex Mono',monospace", letterSpacing:1 }}>GESTIÓN DE EQUIPOS CELULARES</div>
            </div>
          </div>
          <div style={{ flex:1, position:"relative", maxWidth:360, marginLeft:"auto" }}>
            <Search size={15} style={{ position:"absolute", left:11, top:"50%", transform:"translateY(-50%)", color:P.textMuted }}/>
            <input value={search} onChange={e=>setSearch(e.target.value)} placeholder="Buscar por ficha, nombre, IMEI..." style={{ width:"100%", padding:"9px 12px 9px 34px", background:P.surfaceAlt, border:`1px solid ${P.border}`, borderRadius:10, color:P.text, fontSize:13, outline:"none" }}/>
          </div>
          <div style={{ display:"flex", gap:8, alignItems:"center" }}>
            <button onClick={openNew} style={{ padding:"9px 16px", background:`linear-gradient(135deg, ${P.primary}, ${P.accent})`, border:"none", borderRadius:10, color:"#fff", cursor:"pointer", fontSize:13, fontWeight:600, display:"flex", alignItems:"center", gap:5, boxShadow:"0 2px 8px rgba(0,91,141,0.2)" }}><Plus size={15}/> Nuevo</button>
            <button onClick={()=>setShowImportModal(true)} style={{ padding:"9px 13px", background:P.successBg, border:`1px solid ${P.success}30`, borderRadius:10, color:P.success, cursor:"pointer", fontSize:12, display:"flex", alignItems:"center", gap:5, fontWeight:600 }}><Upload size={15}/> Importar</button>

            <button onClick={()=>setShowExportModal(true)} style={{ padding:"9px 13px", background:P.infoBg, border:`1px solid ${P.info}30`, borderRadius:10, color:P.info, cursor:"pointer", fontSize:12, display:"flex", alignItems:"center", gap:5, fontWeight:600 }}><Download size={15}/> Exportar</button>
          </div>
        </div>

        {/* FILTERS */}
        <div style={{ padding:"10px 28px", display:"flex", gap:8, flexWrap:"wrap", alignItems:"center", borderBottom:`1px solid ${P.borderLight}`, background:"rgba(255,255,255,0.95)", backdropFilter:"blur(8px)", position:"sticky", top:61, zIndex:99 }}>
          <Filter size={13} color={P.textMuted}/>
          {[{key:"sede",label:"Sede"},{key:"gerencia",label:"Gerencia"},{key:"marca",label:"Marca"},{key:"modelo",label:"Modelo"},{key:"estado",label:"Estado",dk:"estado3"},{key:"gama",label:"Gama",dk:"gammaOTipo"},{key:"enProduccion",label:"EN PRODUCCION"}].map(f=>{
            const vals = uniqueVals(f.dk||f.key);
            const [showDropdown, setShowDropdown] = useState(false);
            const dropRef = useRef();
            useEffect(() => {
              const handler = (e) => {
                if (dropRef.current && !dropRef.current.contains(e.target)) setShowDropdown(false);
              };
              document.addEventListener("mousedown", handler);
              return () => document.removeEventListener("mousedown", handler);
            }, []);
            return (
              <div key={f.key} style={{ position:"relative" }} ref={dropRef}>
                <button onClick={()=>setShowDropdown(!showDropdown)} style={{ padding:"7px 11px", background:filters[f.key].length>0?P.primaryLight:P.surface, border:`1px solid ${filters[f.key].length>0?P.accent:P.border}`, borderRadius:8, color:filters[f.key].length>0?P.primary:P.textSecondary, fontSize:12, cursor:"pointer", fontFamily:"'IBM Plex Mono',monospace", display:"flex", alignItems:"center", gap:6, fontWeight:filters[f.key].length>0?600:400 }}>
                  {f.label} {filters[f.key].length>0 && `(${filters[f.key].length})`} <ChevronDown size={12}/>
                </button>
                {showDropdown && (
                  <div style={{ position:"absolute", top:"100%", left:0, background:P.surface, border:`1px solid ${P.border}`, borderRadius:8, marginTop:4, minWidth:"200px", maxHeight:"300px", overflow:"auto", boxShadow:"0 4px 12px rgba(0,0,0,0.1)", zIndex:9999 }}>
                    {vals.map(v=>(
                      <label key={v} style={{ display:"flex", alignItems:"center", padding:"8px 12px", cursor:"pointer", background:filters[f.key].includes(v)?P.primaryLight:P.surface, borderBottom:`1px solid ${P.borderLight}` }}>
                        <input type="checkbox" checked={filters[f.key].includes(v)} onChange={e=>setFilters({...filters,[f.key]:e.target.checked?[...filters[f.key],v]:filters[f.key].filter(x=>x!==v)})} style={{ accentColor:P.primary, width:14, height:14, cursor:"pointer", marginRight:8 }}/>
                        <span style={{ fontSize:12, color:P.text }}>{v}</span>
                      </label>
                    ))}
                  </div>
                )}
              </div>
            );
          })}
          {afc>0 && <button onClick={clearFilters} style={{ padding:"6px 10px", background:P.dangerBg, border:`1px solid ${P.danger}25`, borderRadius:8, color:P.danger, fontSize:11, cursor:"pointer", display:"flex", alignItems:"center", gap:4, fontWeight:600 }}><X size={11}/> Limpiar ({afc})</button>}
          <div style={{ marginLeft:"auto", fontSize:11, color:P.textMuted, fontFamily:"'IBM Plex Mono',monospace" }}>{filtered.length} de {data.length} equipos</div>
        </div>

        <div style={{ padding:28 }}>
          {view==="dashboard" && (<>
            <div style={{ display:"flex", gap:14, marginBottom:24, flexWrap:"wrap" }}>
              <KPICard icon={Smartphone} label="Total Equipos" value={total} sub={`${filtered.length} filtrados`} color={P.primary}/>
              <KPICard icon={CheckCircle} label="Activos" value={activos} sub={`${total?((activos/total)*100).toFixed(0):0}% operativos`} color={P.success} trend="up"/>
              <KPICard icon={AlertTriangle} label="En Reparación" value={enRep} sub={`${pend} seguimientos pendientes`} color={P.warning} trend={enRep>0?"down":"up"}/>
              <KPICard icon={DollarSign} label="Costo Mensual" value={`S/ ${costoTotal.toFixed(0)}`} sub={`Prom. S/ ${total?(costoTotal/total).toFixed(0):0}/equipo`} color={P.accent}/>
            </div>

            <div style={{ display:"grid", gridTemplateColumns:"repeat(auto-fit, minmax(340px, 1fr))", gap:18, marginBottom:24 }}>
              <ChartCard title="Distribución por Marca">
                <ResponsiveContainer width="100%" height={250}>
                  <PieChart><Pie data={byMarca} dataKey="value" nameKey="name" cx="50%" cy="50%" outerRadius={85} innerRadius={48} paddingAngle={3} strokeWidth={0}>
                    {byMarca.map((_,i)=><Cell key={i} fill={CC[i%CC.length]}/>)}
                  </Pie><Tooltip content={<CustomTooltip/>}/><Legend wrapperStyle={{fontSize:11,color:P.textSecondary,fontFamily:"'IBM Plex Mono',monospace"}}/></PieChart>
                </ResponsiveContainer>
              </ChartCard>
              <ChartCard title="Equipos por Estado">
                <ResponsiveContainer width="100%" height={250}>
                  <BarChart data={byEstado} layout="vertical" margin={{left:20}}>
                    <CartesianGrid strokeDasharray="3 3" stroke={P.borderLight}/><XAxis type="number" tick={{fill:P.textMuted,fontSize:11}}/><YAxis dataKey="name" type="category" tick={{fill:P.textSecondary,fontSize:11}} width={95}/>
                    <Tooltip content={<CustomTooltip/>}/><Bar dataKey="value" name="Equipos" radius={[0,6,6,0]}>{byEstado.map((_,i)=><Cell key={i} fill={CC[i%CC.length]}/>)}</Bar>
                  </BarChart>
                </ResponsiveContainer>
              </ChartCard>
              <ChartCard title="Costo Mensual por Gerencia (S/)">
                <ResponsiveContainer width="100%" height={250}>
                  <BarChart data={costByGerencia} margin={{bottom:40}}>
                    <CartesianGrid strokeDasharray="3 3" stroke={P.borderLight}/><XAxis dataKey="name" tick={{fill:P.textSecondary,fontSize:10,angle:-25}} interval={0} height={55}/><YAxis tick={{fill:P.textMuted,fontSize:11}}/>
                    <Tooltip content={<CustomTooltip/>}/><Bar dataKey="costo" name="Costo Total" fill={P.accent} radius={[6,6,0,0]}/>
                  </BarChart>
                </ResponsiveContainer>
              </ChartCard>
              <ChartCard title="Equipos por Sede">
                <ResponsiveContainer width="100%" height={250}>
                  <PieChart><Pie data={bySede} dataKey="value" nameKey="name" cx="50%" cy="50%" outerRadius={85} innerRadius={48} paddingAngle={3} strokeWidth={0}>
                    {bySede.map((_,i)=><Cell key={i} fill={CC[i%CC.length]}/>)}
                  </Pie><Tooltip content={<CustomTooltip/>}/><Legend wrapperStyle={{fontSize:11,color:P.textSecondary,fontFamily:"'IBM Plex Mono',monospace"}}/></PieChart>
                </ResponsiveContainer>
              </ChartCard>
              <ChartCard title="Distribución por Gerencia">
                <ResponsiveContainer width="100%" height={250}>
                  <BarChart data={byGerencia} margin={{bottom:40}}>
                    <CartesianGrid strokeDasharray="3 3" stroke={P.borderLight}/><XAxis dataKey="name" tick={{fill:P.textSecondary,fontSize:10,angle:-25}} interval={0} height={55}/><YAxis tick={{fill:P.textMuted,fontSize:11}}/>
                    <Tooltip content={<CustomTooltip/>}/><Bar dataKey="value" name="Equipos" fill={P.primary} radius={[6,6,0,0]}/>
                  </BarChart>
                </ResponsiveContainer>
              </ChartCard>
              <ChartCard title="Gama y Tipo de Asignación">
                <div style={{ display:"flex", gap:16, height:250 }}>
                  <ResponsiveContainer width="50%" height="100%"><PieChart><Pie data={byGama} dataKey="value" nameKey="name" cx="50%" cy="50%" outerRadius={65} strokeWidth={0}>{byGama.map((_,i)=><Cell key={i} fill={CC[i%CC.length]}/>)}</Pie><Tooltip content={<CustomTooltip/>}/><Legend wrapperStyle={{fontSize:10}}/></PieChart></ResponsiveContainer>
                  <ResponsiveContainer width="50%" height="100%"><PieChart><Pie data={byAsignacion} dataKey="value" nameKey="name" cx="50%" cy="50%" outerRadius={65} strokeWidth={0}>{byAsignacion.map((_,i)=><Cell key={i} fill={CC[(i+4)%CC.length]}/>)}</Pie><Tooltip content={<CustomTooltip/>}/><Legend wrapperStyle={{fontSize:10}}/></PieChart></ResponsiveContainer>
                </div>
              </ChartCard>
            </div>

            {/* ALERTS */}
            <div style={{ background:P.surface, border:`1px solid ${P.borderLight}`, borderRadius:14, padding:22, boxShadow:"0 1px 4px rgba(0,91,141,0.05)" }}>
              <h3 style={{ fontSize:13, color:P.text, marginBottom:14, fontWeight:700, display:"flex", alignItems:"center", gap:8 }}><AlertTriangle size={16} color={P.warning}/> Alertas y Seguimiento ({data.filter(r=>r.seguimiento!=="Al día"&&r.seguimiento!=="Dado de baja").length})</h3>
              <div style={{ overflowX:"auto" }}>
                <table style={{ width:"100%", borderCollapse:"separate", borderSpacing:"0 3px" }}>
                  <thead><tr>{["Ficha","Equipo","Persona","Estado","Seguimiento","Sustentos","Ubicación"].map(h=><th key={h} style={{ padding:"8px 12px", textAlign:"left", fontSize:10, color:P.textMuted, fontFamily:"'IBM Plex Mono',monospace", textTransform:"uppercase", letterSpacing:0.8 }}>{h}</th>)}</tr></thead>
                  <tbody>{data.filter(r=>r.seguimiento!=="Al día"&&r.seguimiento!=="Dado de baja").map(r=>(
                    <tr key={r.id} style={{ background:P.warningBg+"60" }}>
                      <td style={{ padding:"9px 12px", fontSize:13, borderRadius:"8px 0 0 8px", fontWeight:700, color:P.primary, fontFamily:"'IBM Plex Mono',monospace" }}>{r.ficha}</td>
                      <td style={{ padding:"9px 12px", fontSize:12 }}>{r.controlEquipo}</td>
                      <td style={{ padding:"9px 12px", fontSize:12 }}>{r.nombre}</td>
                      <td style={{ padding:"9px 12px" }}><StatusBadge value={r.estado3}/></td>
                      <td style={{ padding:"9px 12px", fontSize:12, color:P.warning, fontWeight:600 }}>{r.seguimiento}</td>
                      <td style={{ padding:"9px 12px", fontSize:12, color:r.sustentos==="Sin sustento"?P.danger:P.textSecondary }}>{r.sustentos}</td>
                      <td style={{ padding:"9px 12px", fontSize:12, borderRadius:"0 8px 8px 0" }}>{r.ubicacion}</td>
                    </tr>
                  ))}</tbody>
                </table>
              </div>
            </div>
          </>)}

          {view==="table" && (
            <div style={{ background:P.surface, border:`1px solid ${P.borderLight}`, borderRadius:14, overflow:"hidden", boxShadow:"0 1px 4px rgba(0,91,141,0.05)" }}>
              <div style={{ overflowX:"auto" }}>
                <table style={{ width:"100%", borderCollapse:"collapse" }}>
                  <thead><tr style={{ background:P.surfaceAlt }}>
                    {tFields.map(key=>{
                      const f=FIELD_MAP.find(fm=>fm.key===key);
                      return <th key={key} onClick={()=>{setSortCol(key);setSortDir(sortCol===key&&sortDir==="asc"?"desc":"asc");}} style={{ padding:"11px 13px", textAlign:"left", fontSize:10, color:P.textMuted, cursor:"pointer", fontFamily:"'IBM Plex Mono',monospace", textTransform:"uppercase", letterSpacing:0.8, whiteSpace:"nowrap", userSelect:"none", borderBottom:`2px solid ${P.border}`, background:key==="ficha"?P.primaryLight:"transparent" }}>
                        <span style={{ display:"flex", alignItems:"center", gap:4, fontWeight:key==="ficha"?700:500, color:key==="ficha"?P.primary:P.textMuted }}>
                          {key==="ficha"&&<WaterDropSmall/>}{f?.label||key}{sortCol===key&&(sortDir==="asc"?<ChevronUp size={11}/>:<ChevronDown size={11}/>)}
                        </span>
                      </th>;
                    })}
                    <th style={{ padding:"11px 13px", fontSize:10, color:P.textMuted, fontFamily:"'IBM Plex Mono',monospace", borderBottom:`2px solid ${P.border}`, textAlign:"center" }}>ACCIONES</th>
                  </tr></thead>
                  <tbody>
                    {filtered.map((r,idx)=>(
                      <tr key={r.id} style={{ borderBottom:`1px solid ${P.borderLight}`, background:idx%2===0?"transparent":P.surfaceAlt+"80", transition:"background 0.15s" }}
                        onMouseEnter={e=>e.currentTarget.style.background=P.surfaceHover} onMouseLeave={e=>e.currentTarget.style.background=idx%2===0?"transparent":P.surfaceAlt+"80"}>
                        {tFields.map(key=>(
                          <td key={key} style={{ padding:"10px 13px", fontSize:10, whiteSpace:"nowrap", color:P.text, fontWeight:key==="ficha"?700:400, fontFamily:key==="ficha"?"'IBM Plex Mono',monospace":"inherit", background:key==="ficha"?P.primaryLight+"60":"transparent" }}>
                            {key==="estado3"?<StatusBadge value={r[key]}/>:key==="costoPlan"?<span style={{ fontFamily:"'IBM Plex Mono',monospace", color:r[key]>0?P.accent:P.textMuted }}>S/ {(r[key]||0).toFixed(2)}</span>:r[key]}
                          </td>
                        ))}
                        <td style={{ padding:"10px 13px", textAlign:"center", whiteSpace:"nowrap" }}>
                          <button onClick={()=>setShowDetail(r)} title="Ver" style={{ background:"none", border:"none", color:P.accent, cursor:"pointer", padding:3 }}><Eye size={15}/></button>
                          <button onClick={()=>openEdit(r)} title="Editar" style={{ background:"none", border:"none", color:P.warning, cursor:"pointer", padding:3 }}><Edit2 size={15}/></button>
                          <button onClick={()=>handleDelete(r.id)} title="Eliminar" style={{ background:"none", border:"none", color:P.danger, cursor:"pointer", padding:3 }}><Trash2 size={15}/></button>
                        </td>
                      </tr>
                    ))}
                    {filtered.length===0&&<tr><td colSpan={tFields.length+1} style={{ padding:40, textAlign:"center", color:P.textMuted }}>No se encontraron equipos</td></tr>}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {view==="bases" && (
            <div style={{ display:"grid", gridTemplateColumns:"1fr", gap:16 }}>
              {DATABASES.map(db => {
                const baseData = loadedBases[db.id] || [];
                const timestamp = baseTimestamps[db.id];
                const lastUpdateMsg = timestamp ? `Actualizada el ${new Date(timestamp).toLocaleDateString("es-PE",{day:"2-digit",month:"long",year:"numeric"})} ${new Date(timestamp).toLocaleTimeString("es-PE",{hour:"2-digit",minute:"2-digit"})}` : "No actualizada";
                const cols = baseData.length > 0 ? Object.keys(baseData[0]) : [];
                
                return (
                  <div key={db.id} style={{ background:P.surface, border:`1px solid ${P.borderLight}`, borderRadius:14, overflow:"hidden", boxShadow:"0 1px 4px rgba(0,91,141,0.05)" }}>
                    <div style={{ padding:16, borderBottom:`1px solid ${P.borderLight}`, background:P.surfaceAlt }}>
                      <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:8 }}>
                        <h3 style={{ fontSize:13, fontWeight:700, color:P.primary, margin:0, display:"flex", alignItems:"center", gap:8 }}><Database size={16}/>{db.name}</h3>
                        <span style={{ fontSize:10, color:P.textMuted, fontFamily:"'IBM Plex Mono',monospace" }}>{baseData.length} registros</span>
                      </div>
                      <div style={{ fontSize:11, color:P.success, fontWeight:600 }}>Actualizado: {lastUpdateMsg}</div>
                    </div>
                    {baseData.length > 0 ? (
                      <div style={{ overflowX:"auto", maxHeight:"400px", overflowY:"auto" }}>
                        <table style={{ width:"100%", borderCollapse:"collapse", fontSize:10 }}>
                          <thead style={{ position:"sticky", top:0, zIndex:10 }}>
                            <tr style={{ background:P.surfaceAlt }}>
                              {cols.map(col => <th key={col} style={{ padding:"8px", textAlign:"left", color:P.textMuted, fontFamily:"'IBM Plex Mono',monospace", borderBottom:`1px solid ${P.border}` }}>{col}</th>)}
                            </tr>
                          </thead>
                          <tbody>
                            {baseData.map((row, idx) => <tr key={idx} style={{ borderBottom:`1px solid ${P.borderLight}`, background:idx%2===0?"transparent":P.surfaceAlt+"40" }}>
                              {cols.map(col => <td key={`${idx}-${col}`} style={{ padding:"6px 8px", color:P.text }}>{row[col] || "—"}</td>)}
                            </tr>)}
                          </tbody>
                        </table>
                      </div>
                    ) : (
                      <div style={{ padding:30, textAlign:"center", color:P.textMuted, fontSize:12 }}>Sin datos cargados</div>
                    )}
                  </div>
                );
              })}
            </div>
          )}
        </div>
      </div>

      {/* IMPORT MODAL */}
      {showImportModal && (
        <ModalOverlay onClose={()=>setShowImportModal(false)}>
          <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:18 }}>
            <h2 style={{ fontSize:16, fontWeight:800, color:P.primary, margin:0 }}>Actualizar Bases de Datos</h2>
            <button onClick={()=>setShowImportModal(false)} style={{ background:"none", border:"none", color:P.textMuted, cursor:"pointer" }}><X size={20}/></button>
          </div>
          <div style={{ display:"grid", gridTemplateColumns:"1fr", gap:10 }}>
            {DATABASES.map(db => (
              <div key={db.id} style={{ padding:12, background:P.surfaceAlt, borderRadius:9, border:`1px solid ${P.border}`, display:"flex", alignItems:"center", justifyContent:"space-between" }}>
                <div><div style={{ fontSize:13, fontWeight:700, color:P.text }}>{db.name}</div><div style={{ fontSize:10, color:P.textMuted, marginTop:2 }}>XLSX • CSV • TXT</div></div>
                <button onClick={() => { const input = document.createElement('input'); input.type = 'file'; input.accept = '.xlsx,.xls,.csv,.txt'; input.onchange = (e) => handleImportBase(e, db.id); input.click(); }} style={{ padding:"6px 12px", background:P.primaryLight, border:`1px solid ${P.accent}`, borderRadius:8, color:P.primary, cursor:"pointer", fontSize:11, fontWeight:600 }}>Actualizar</button>
              </div>
            ))}
          </div>
        </ModalOverlay>
      )}

      {showExportModal && (
        <ModalOverlay onClose={()=>setShowExportModal(false)}>
          <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:18 }}>
            <h2 style={{ fontSize:16, fontWeight:800, color:P.primary, margin:0 }}>Exportar Bases de Datos</h2>
            <button onClick={()=>setShowExportModal(false)} style={{ background:"none", border:"none", color:P.textMuted, cursor:"pointer" }}><X size={20}/></button>
          </div>
          <div style={{ display:"grid", gridTemplateColumns:"1fr", gap:10 }}>
            {DATABASES.map(db => (
              <div key={db.id} style={{ padding:12, background:P.surfaceAlt, borderRadius:9, border:`1px solid ${P.border}`, display:"flex", alignItems:"center", justifyContent:"space-between" }}>
                <div><div style={{ fontSize:13, fontWeight:700, color:P.text }}>{db.name}</div><div style={{ fontSize:10, color:P.textMuted, marginTop:2 }}>CSV • XLSX • PDF</div></div>
                <div style={{ display:"flex", gap:6 }}>
                  <button onClick={() => handleExportBase(db.id, 'csv')} style={{ padding:"6px 10px", background:"#E1F0F9", border:`1px solid #0074AB30`, borderRadius:8, color:"#0074AB", cursor:"pointer", fontSize:10, fontWeight:600 }}>CSV</button>
                  <button onClick={() => handleExportBase(db.id, 'xlsx')} style={{ padding:"6px 10px", background:"#E6F0E6", border:`1px solid #2E7D3230`, borderRadius:8, color:"#2E7D32", cursor:"pointer", fontSize:10, fontWeight:600 }}>XLSX</button>
                  <button onClick={() => handleExportBase(db.id, 'pdf')} style={{ padding:"6px 10px", background:"#FCEAEA", border:`1px solid #C23B3B30`, borderRadius:8, color:"#C23B3B", cursor:"pointer", fontSize:10, fontWeight:600 }}>PDF</button>
                </div>
              </div>
            ))}
          </div>
        </ModalOverlay>
      )}

      {/* CONFIRMATION DIALOG */}
      {confirmDialog && (
        <ModalOverlay onClose={confirmDialog.onCancel}>
          <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:16 }}>
            <h2 style={{ fontSize:16, fontWeight:800, color:confirmDialog.isWarning?P.warning:P.primary, margin:0 }}>{confirmDialog.title}</h2>
            <button onClick={confirmDialog.onCancel} style={{ background:"none", border:"none", color:P.textMuted, cursor:"pointer" }}><X size={20}/></button>
          </div>
          <div style={{ padding:12, background:confirmDialog.isWarning?P.warningBg:P.infoBg, borderRadius:9, border:`1px solid ${confirmDialog.isWarning?P.warning+"30":P.info+"30"}`, marginBottom:16, whiteSpace:"pre-wrap", fontFamily:"'IBM Plex Mono',monospace", fontSize:11, color:confirmDialog.isWarning?P.warning:P.info }}>
            {confirmDialog.message}
          </div>
          <div style={{ display:"flex", gap:10, justifyContent:"flex-end" }}>
            <button onClick={confirmDialog.onCancel} style={{ padding:"9px 18px", background:P.surfaceAlt, border:`1px solid ${P.border}`, borderRadius:9, color:P.textSecondary, cursor:"pointer", fontSize:12 }}>Cancelar</button>
            <button onClick={confirmDialog.onConfirm} style={{ padding:"9px 18px", background:confirmDialog.isWarning?P.warning:P.danger, border:"none", borderRadius:9, color:"#fff", cursor:"pointer", fontSize:12, fontWeight:600 }}>{confirmDialog.isWarning?"Continuar":"Actualizar"}</button>
          </div>
        </ModalOverlay>
      )}

      {/* FORM MODAL */}
      {showForm && (
        <ModalOverlay onClose={()=>setShowForm(false)}>
          <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:22 }}>
            <div style={{ display:"flex", alignItems:"center", gap:10 }}>
              <WaterDrop size={28}/><h2 style={{ fontSize:19, fontWeight:800, color:P.primary }}>{editItem?"Editar Equipo":"Nuevo Equipo"}</h2>
            </div>
            <button onClick={()=>setShowForm(false)} style={{ background:"none", border:"none", color:P.textMuted, cursor:"pointer" }}><X size={22}/></button>
          </div>
          <div style={{ marginBottom:18, padding:16, background:P.primaryLight, borderRadius:12, border:`2px solid ${P.accent}40` }}>
            <label style={{ fontSize:12, color:P.primary, fontFamily:"'IBM Plex Mono',monospace", fontWeight:700, display:"flex", alignItems:"center", gap:6, marginBottom:6 }}>
              <WaterDropSmall/> FICHA <span style={{ color:P.danger, fontSize:14 }}>*</span>
              <span style={{ fontSize:10, fontWeight:400, color:P.textSecondary, marginLeft:8 }}>(Campo obligatorio — identificador único)</span>
            </label>
            <input value={formData.ficha||""} onChange={e=>{setFormData({...formData,ficha:e.target.value});setFormError("");}} placeholder="Ej: F-1016"
              style={{ ...iStyle, background:P.surface, border:`2px solid ${P.accent}`, fontSize:15, fontWeight:700, fontFamily:"'IBM Plex Mono',monospace", letterSpacing:1 }}/>
          </div>
          {formError && <div style={{ padding:"10px 14px", background:P.dangerBg, border:`1px solid ${P.danger}30`, borderRadius:8, color:P.danger, fontSize:12, fontWeight:600, marginBottom:14, display:"flex", alignItems:"center", gap:6 }}><XCircle size={15}/> {formError}</div>}
          <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:12 }}>
            {FIELD_MAP.filter(f=>f.key!=="ficha").map(f=>(
              <div key={f.key} style={{ gridColumn:f.key==="nombre"?"span 2":"span 1" }}>
                <label style={{ fontSize:10, color:P.textMuted, fontFamily:"'IBM Plex Mono',monospace", display:"block", marginBottom:3, textTransform:"uppercase", letterSpacing:0.5 }}>{f.label}</label>
                {["enProduccion","enProduccion2"].includes(f.key)?<select value={formData[f.key]||""} onChange={e=>setFormData({...formData,[f.key]:e.target.value})} style={iStyle}><option value="">Seleccionar</option><option value="Sí">Sí</option><option value="No">No</option></select>
                :f.key==="estado3"?<select value={formData[f.key]||""} onChange={e=>setFormData({...formData,[f.key]:e.target.value})} style={iStyle}><option value="">Seleccionar</option>{["Activo","Inactivo","En reparación","Baja"].map(v=><option key={v} value={v}>{v}</option>)}</select>
                :f.key==="gammaOTipo"?<select value={formData[f.key]||""} onChange={e=>setFormData({...formData,[f.key]:e.target.value})} style={iStyle}><option value="">Seleccionar</option>{["Gama Alta","Gama Media","Gama Baja"].map(v=><option key={v} value={v}>{v}</option>)}</select>
                :<input value={formData[f.key]||""} onChange={e=>setFormData({...formData,[f.key]:e.target.value})} type={f.key==="costoPlan"?"number":"text"} style={iStyle}/>}
              </div>
            ))}
          </div>
          <div style={{ display:"flex", gap:12, marginTop:22, justifyContent:"flex-end" }}>
            <button onClick={()=>setShowForm(false)} style={{ padding:"10px 20px", background:P.surfaceAlt, border:`1px solid ${P.border}`, borderRadius:10, color:P.textSecondary, cursor:"pointer", fontSize:13, fontWeight:500 }}>Cancelar</button>
            <button onClick={handleSave} style={{ padding:"10px 24px", background:`linear-gradient(135deg, ${P.primary}, ${P.accent})`, border:"none", borderRadius:10, color:"#fff", cursor:"pointer", fontSize:13, fontWeight:700, display:"flex", alignItems:"center", gap:6, boxShadow:"0 2px 8px rgba(0,91,141,0.2)" }}><Check size={16}/> {editItem?"Actualizar":"Registrar"}</button>
          </div>
        </ModalOverlay>
      )}

      {/* DETAIL MODAL */}
      {showDetail && (
        <ModalOverlay onClose={()=>setShowDetail(null)}>
          <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:20 }}>
            <div style={{ display:"flex", alignItems:"center", gap:10 }}>
              <WaterDrop size={28}/>
              <div>
                <h2 style={{ fontSize:18, fontWeight:800, color:P.primary, margin:0 }}>Detalle del Equipo</h2>
                <div style={{ fontSize:14, fontFamily:"'IBM Plex Mono',monospace", color:P.accent, fontWeight:700 }}>FICHA: {showDetail.ficha}</div>
              </div>
            </div>
            <button onClick={()=>setShowDetail(null)} style={{ background:"none", border:"none", color:P.textMuted, cursor:"pointer" }}><X size={22}/></button>
          </div>
          <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:10 }}>
            {FIELD_MAP.map(f=>(
              <div key={f.key} style={{ padding:"11px 14px", background:f.key==="ficha"?P.primaryLight:P.surfaceAlt, borderRadius:10, border:`1px solid ${f.key==="ficha"?P.accent+"40":P.borderLight}`, gridColumn:f.key==="nombre"?"span 2":"span 1" }}>
                <div style={{ fontSize:9, color:P.textMuted, fontFamily:"'IBM Plex Mono',monospace", textTransform:"uppercase", marginBottom:3, letterSpacing:0.8 }}>{f.label}</div>
                <div style={{ fontSize:13, color:P.text, fontWeight:f.key==="ficha"?700:500, fontFamily:f.key==="ficha"?"'IBM Plex Mono',monospace":"inherit" }}>
                  {f.key==="costoPlan"?`S/ ${(showDetail[f.key]||0).toFixed(2)}`:f.key==="estado3"?<StatusBadge value={showDetail[f.key]}/>:showDetail[f.key]||"—"}
                </div>
              </div>
            ))}
          </div>
          <div style={{ display:"flex", gap:12, marginTop:20, justifyContent:"flex-end" }}>
            <button onClick={()=>{openEdit(showDetail);setShowDetail(null);}} style={{ padding:"10px 18px", background:P.warningBg, border:`1px solid ${P.warning}30`, borderRadius:10, color:P.warning, cursor:"pointer", fontSize:13, fontWeight:600, display:"flex", alignItems:"center", gap:6 }}><Edit2 size={15}/> Editar</button>
          </div>
        </ModalOverlay>
      )}

      {toast && (
        <div style={{ position:"fixed", bottom:24, right:24, padding:"13px 22px", borderRadius:12, zIndex:2000, background:toast.type==="success"?P.success:toast.type==="error"?P.danger:P.info, color:"#fff", fontSize:13, fontWeight:600, boxShadow:"0 6px 24px rgba(0,91,141,0.2)", display:"flex", alignItems:"center", gap:8, animation:"slideIn 0.3s ease" }}>
          {toast.type==="success"?<CheckCircle size={17}/>:toast.type==="error"?<XCircle size={17}/>:<Activity size={17}/>}{toast.msg}
        </div>
      )}
      <style>{`@keyframes slideIn{from{transform:translateX(100px);opacity:0}to{transform:translateX(0);opacity:1}}`}</style>
    </div>
  );
}
