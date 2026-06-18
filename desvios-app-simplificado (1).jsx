import React, { useState, useEffect, useRef, useMemo } from "react";
import {
  Mic, Camera, MapPin, FileSpreadsheet, Upload, Download, Users, Building2,
  LayoutDashboard, ClipboardList, ListChecks, X, CheckCircle2, AlertTriangle,
  Plus, Pencil, Trash2, LogOut, Loader2, MapPinned, User
} from "lucide-react";
import {
  PieChart, Pie, Cell, BarChart, Bar, XAxis, YAxis, Tooltip, ResponsiveContainer,
  LineChart, Line, CartesianGrid, Legend
} from "recharts";
import * as XLSX from "xlsx";

/* ============================================================
   PALETA / DESIGN TOKENS (alinhado ao Design System da Etapa 4)
   ============================================================ */
const C = {
  primary: "#0B5FA5",
  primaryDark: "#073D6B",
  accent: "#F2A900",
  success: "#1E8E3E",
  danger: "#D93025",
  bg: "#F1F3F4",
  card: "#FFFFFF",
  text: "#1A1C1E",
  textMuted: "#5F6368",
};

const LOCAIS = ["Escritório", "Deslocamento", "Execução"];

/* ============================================================
   HELPERS DE PERSISTÊNCIA (window.storage)
   ============================================================ */
async function storageGet(key, shared = true) {
  try {
    const res = await window.storage.get(key, shared);
    return res ? JSON.parse(res.value) : null;
  } catch {
    return null;
  }
}
async function storageSet(key, value, shared = true) {
  try {
    await window.storage.set(key, JSON.stringify(value), shared);
  } catch (e) {
    console.error("Erro ao salvar", key, e);
  }
}

/* ============================================================
   CONEXÃO COM PLANILHA (Google Sheets via Apps Script)
   ============================================================
   1) Cole abaixo a URL do Web App publicado a partir do Google Apps
      Script (veja o arquivo "planilha-google-sheets/INSTRUCOES.md").
   2) Deixe SHEET_API_URL = "" para usar o armazenamento interno do
      artefato (modo demonstração, sem planilha).
   3) Para trocar para OUTRA planilha compartilhada: normalmente NÃO
      é preciso alterar nada aqui — basta atualizar o SPREADSHEET_ID
      dentro do próprio Apps Script (Code.gs) e republicar a mesma
      implantação ("Implantar" > "Gerenciar implantações" > editar).
      Só troque a URL abaixo se você criar um NOVO projeto Apps
      Script (nova implantação = nova URL).
   ============================================================ */
const SHEET_API_URL = ""; // ex.: "https://script.google.com/macros/s/SEU_ID/exec"

async function sheetGet(sheetName) {
  if (!SHEET_API_URL) return null;
  try {
    const res = await fetch(`${SHEET_API_URL}?sheet=${encodeURIComponent(sheetName)}`);
    if (!res.ok) return null;
    const json = await res.json();
    return Array.isArray(json) ? json : null;
  } catch (e) {
    console.error("Erro ao ler planilha", sheetName, e);
    return null;
  }
}

// action: "append" | "upsert" | "update" | "delete" | "replaceAll"
async function sheetPost(sheetName, action, data, id) {
  if (!SHEET_API_URL) return false;
  try {
    await fetch(SHEET_API_URL, {
      method: "POST",
      // text/plain evita preflight CORS (Apps Script não responde OPTIONS)
      headers: { "Content-Type": "text/plain;charset=utf-8" },
      body: JSON.stringify({ sheet: sheetName, action, data, id }),
    });
    return true;
  } catch (e) {
    console.error("Erro ao gravar na planilha", sheetName, e);
    return false;
  }
}

// Normaliza tipos vindos do Google Sheets (números/strings/"" -> tipos esperados)
function normalizeCadastroRow(row) {
  const out = { ...row };
  ["id", "empresaId", "areaId", "matricula"].forEach((k) => {
    if (out[k] !== undefined && out[k] !== null) out[k] = String(out[k]);
  });
  return out;
}
function normalizeDesvioRow(row) {
  return {
    ...row,
    id: String(row.id),
    matricula: String(row.matricula),
    tratado: row.tratado === true || row.tratado === "TRUE" || row.tratado === "Sim",
    temFoto: row.temFoto === true || row.temFoto === "TRUE",
    lat: row.lat === "" || row.lat === undefined || row.lat === null ? null : Number(row.lat),
    lng: row.lng === "" || row.lng === undefined || row.lng === null ? null : Number(row.lng),
  };
}

/* ============================================================
   DADOS INICIAIS (seed) — substituem o "banco" no primeiro uso
   ============================================================ */
const SEED_EMPRESAS = [
  { id: "emp1", nome: "Energia Distribuidora S.A." },
  { id: "emp2", nome: "Energia Construções Ltda." },
];
const SEED_AREAS = [
  { id: "a1", empresaId: "emp1", nome: "Manutenção de Linhas" },
  { id: "a2", empresaId: "emp1", nome: "Operação de Subestações" },
  { id: "a3", empresaId: "emp1", nome: "SSMA" },
  { id: "a4", empresaId: "emp2", nome: "Obras Civis" },
];
const SEED_USUARIOS = [
  { id: "u1", nome: "João Silva", empresaId: "emp1", areaId: "a1", cargo: "Eletricista de Linha Viva", matricula: "00123", perfil: "colaborador" },
  { id: "u2", nome: "Maria Souza", empresaId: "emp1", areaId: "a3", cargo: "Analista de SSMA", matricula: "00045", perfil: "gestor" },
  { id: "u3", nome: "Carlos Pereira", empresaId: "emp1", areaId: "a2", cargo: "Técnico de Operação", matricula: "00078", perfil: "colaborador" },
  { id: "u4", nome: "Patrícia Lima", empresaId: "emp2", areaId: "a4", cargo: "Engenheira Civil", matricula: "00210", perfil: "colaborador" },
  { id: "u5", nome: "Ana Admin", empresaId: "emp1", areaId: "a3", cargo: "Administrador(a) de Sistema", matricula: "00001", perfil: "admin" },
];

/* ============================================================
   FUNÇÕES UTILITÁRIAS
   ============================================================ */
function uid() {
  return Math.random().toString(36).slice(2, 10) + Date.now().toString(36);
}
function formatDateTime(iso) {
  const d = new Date(iso);
  return d.toLocaleDateString("pt-BR") + " " + d.toLocaleTimeString("pt-BR", { hour: "2-digit", minute: "2-digit" });
}
function dateKey(iso) {
  return new Date(iso).toISOString().slice(0, 10);
}

// Compacta uma imagem para JPG <= ~500KB (RF-018)
function compressImage(file, maxBytes = 500 * 1024) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      const img = new Image();
      img.onload = () => {
        let quality = 0.85;
        let scale = 1;
        const canvas = document.createElement("canvas");
        const ctx = canvas.getContext("2d");

        const tryEncode = () => {
          canvas.width = Math.max(1, Math.round(img.width * scale));
          canvas.height = Math.max(1, Math.round(img.height * scale));
          ctx.clearRect(0, 0, canvas.width, canvas.height);
          ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
          const dataUrl = canvas.toDataURL("image/jpeg", quality);
          const approxBytes = Math.ceil((dataUrl.length - dataUrl.indexOf(",") - 1) * 0.75);
          if (approxBytes > maxBytes && (quality > 0.3 || scale > 0.3)) {
            if (quality > 0.3) quality -= 0.1;
            else scale -= 0.1;
            tryEncode();
          } else {
            resolve(dataUrl);
          }
        };
        tryEncode();
      };
      img.onerror = reject;
      img.src = e.target.result;
    };
    reader.onerror = reject;
    reader.readAsDataURL(file);
  });
}

// Hook simples para reconhecimento de voz (Web Speech API) — RF-014/015/016
function useSpeechRecognition(onResult) {
  const [listening, setListening] = useState(false);
  const [erro, setErro] = useState("");
  const supported = typeof window !== "undefined" && (window.SpeechRecognition || window.webkitSpeechRecognition);

  const start = () => {
    setErro("");
    if (!supported) {
      setErro("Reconhecimento de voz não é suportado neste navegador. Digite a descrição manualmente.");
      return;
    }
    try {
      const SR = window.SpeechRecognition || window.webkitSpeechRecognition;
      const rec = new SR();
      rec.lang = "pt-BR";
      rec.interimResults = false;
      rec.maxAlternatives = 1;
      rec.onresult = (e) => {
        const texto = e.results?.[0]?.[0]?.transcript || "";
        if (texto) onResult(texto);
        setListening(false);
      };
      rec.onerror = (e) => {
        setListening(false);
        if (e.error === "not-allowed" || e.error === "service-not-allowed") {
          setErro("Permissão de microfone negada. Habilite o microfone para este site e tente novamente.");
        } else if (e.error === "no-speech") {
          setErro("Nenhuma fala foi detectada. Tente novamente.");
        } else {
          setErro("Não foi possível usar o microfone (" + e.error + "). Digite a descrição manualmente.");
        }
      };
      rec.onend = () => setListening(false);
      rec.start();
      setListening(true);
    } catch (err) {
      setListening(false);
      setErro("Não foi possível iniciar o reconhecimento de voz. Digite a descrição manualmente.");
    }
  };

  return { start, listening, supported: !!supported, erro };
}

// Captura geolocalização (RF-019/020)
function captureLocation(setLoc) {
  try {
    if (!navigator.geolocation) {
      setLoc({ status: "indisponivel" });
      return;
    }
    setLoc({ status: "carregando" });
    navigator.geolocation.getCurrentPosition(
      (pos) => setLoc({ status: "ok", lat: pos.coords.latitude, lng: pos.coords.longitude }),
      (err) => {
        if (err && err.code === 1) setLoc({ status: "negado" });
        else setLoc({ status: "indisponivel" });
      },
      { enableHighAccuracy: true, timeout: 8000, maximumAge: 0 }
    );
  } catch {
    setLoc({ status: "indisponivel" });
  }
}

/* ============================================================
   COMPONENTES PEQUENOS REUTILIZÁVEIS
   ============================================================ */
function SegmentedControl({ options, value, onChange }) {
  return (
    <div className="flex flex-wrap gap-2">
      {options.map((opt) => (
        <button
          key={opt}
          type="button"
          onClick={() => onChange(opt)}
          className={`px-4 py-2.5 rounded-full text-sm font-semibold border transition-colors min-h-[44px] ${
            value === opt
              ? "bg-[var(--primary)] text-white border-[var(--primary)]"
              : "bg-white text-[var(--text-muted)] border-gray-300 hover:border-[var(--primary)]"
          }`}
          style={value === opt ? { backgroundColor: C.primary, borderColor: C.primary } : {}}
        >
          {opt}
        </button>
      ))}
    </div>
  );
}

function StatusBadge({ tratado }) {
  return tratado ? (
    <span className="inline-flex items-center gap-1 px-2.5 py-1 rounded-full text-xs font-semibold bg-green-100 text-green-700">
      <CheckCircle2 size={14} /> Tratado
    </span>
  ) : (
    <span className="inline-flex items-center gap-1 px-2.5 py-1 rounded-full text-xs font-semibold bg-red-100 text-red-700">
      <AlertTriangle size={14} /> Não tratado
    </span>
  );
}

function Card({ children, className = "" }) {
  return (
    <div className={`bg-white rounded-2xl shadow-sm border border-gray-100 p-4 ${className}`}>
      {children}
    </div>
  );
}

function FieldLabel({ children, required }) {
  return (
    <label className="block text-sm font-semibold text-gray-700 mb-1.5">
      {children} {required && <span style={{ color: C.danger }}>*</span>}
    </label>
  );
}

/* ============================================================
   ABA: REGISTRAR DESVIO  (Tela crítica — RF-010 a RF-026)
   ============================================================ */
function RegistroTab({ currentUser, empresas, areas, desvios, onSalvar }) {
  const empresa = empresas.find((e) => e.id === currentUser.empresaId);
  const area = areas.find((a) => a.id === currentUser.areaId);

  const [local, setLocal] = useState("");
  const [tratado, setTratado] = useState(null);
  const [descricao, setDescricao] = useState("");
  const [foto, setFoto] = useState(null); // dataURL JPG <=500KB
  const [fotoProcessando, setFotoProcessando] = useState(false);
  const [loc, setLoc] = useState({ status: "carregando" });
  const [enviando, setEnviando] = useState(false);
  const [protocoloGerado, setProtocoloGerado] = useState(null);

  useEffect(() => {
    captureLocation(setLoc);
  }, []);

  const { start: falar, listening, erro: vozErro } = useSpeechRecognition((texto) => {
    setDescricao((prev) => (prev ? prev + " " + texto : texto).slice(0, 2000));
  });

  const handleFoto = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setFotoProcessando(true);
    try {
      const dataUrl = await compressImage(file, 500 * 1024);
      setFoto(dataUrl);
    } finally {
      setFotoProcessando(false);
    }
  };

  const podeEnviar = local && tratado !== null && descricao.trim().length > 0 && !enviando;

  const limparFormulario = () => {
    setLocal("");
    setTratado(null);
    setDescricao("");
    setFoto(null);
    setProtocoloGerado(null);
    captureLocation(setLoc);
  };

  const handleEnviar = async () => {
    if (!podeEnviar) return;
    setEnviando(true);
    const ano = new Date().getFullYear();
    const protocolo = `${ano}-${String(desvios.length + 1).padStart(6, "0")}`;
    const novo = {
      id: uid(),
      protocolo,
      dataHora: new Date().toISOString(),
      usuarioId: currentUser.id,
      nomeColaborador: currentUser.nome,
      empresaNome: empresa?.nome || "",
      areaNome: area?.nome || "",
      cargo: currentUser.cargo,
      matricula: currentUser.matricula,
      local,
      tratado: tratado === "Sim",
      descricao: descricao.trim(),
      lat: loc.status === "ok" ? loc.lat : null,
      lng: loc.status === "ok" ? loc.lng : null,
      temFoto: !!foto,
    };
    await onSalvar(novo, foto);
    setProtocoloGerado(protocolo);
    setEnviando(false);
  };

  if (protocoloGerado) {
    return (
      <Card className="max-w-md mx-auto text-center py-10">
        <CheckCircle2 size={56} className="mx-auto mb-3" style={{ color: C.success }} />
        <h2 className="text-xl font-bold mb-1">Desvio registrado!</h2>
        <p className="text-sm text-gray-500 mb-4">Protocolo</p>
        <div className="text-2xl font-extrabold mb-6 tracking-wide" style={{ color: C.primary }}>
          {protocoloGerado}
        </div>
        <button
          onClick={limparFormulario}
          className="w-full rounded-xl py-3 font-semibold text-white mb-2"
          style={{ backgroundColor: C.primary }}
        >
          Registrar outro desvio
        </button>
      </Card>
    );
  }

  return (
    <div className="max-w-2xl mx-auto space-y-4">
      <Card>
        <p className="text-xs font-semibold uppercase tracking-wide text-gray-400 mb-2">Dados do colaborador (preenchidos automaticamente)</p>
        <div className="grid grid-cols-2 gap-2 text-sm">
          <div><span className="text-gray-400">Nome:</span> <span className="font-medium">{currentUser.nome}</span></div>
          <div><span className="text-gray-400">Matrícula:</span> <span className="font-medium">{currentUser.matricula}</span></div>
          <div><span className="text-gray-400">Empresa:</span> <span className="font-medium">{empresa?.nome}</span></div>
          <div><span className="text-gray-400">Área:</span> <span className="font-medium">{area?.nome}</span></div>
          <div className="col-span-2"><span className="text-gray-400">Cargo:</span> <span className="font-medium">{currentUser.cargo}</span></div>
          <div className="col-span-2"><span className="text-gray-400">Data/Hora:</span> <span className="font-medium">{formatDateTime(new Date().toISOString())}</span></div>
        </div>
      </Card>

      <Card>
        <FieldLabel required>Local do evento</FieldLabel>
        <SegmentedControl options={LOCAIS} value={local} onChange={setLocal} />
      </Card>

      <Card>
        <FieldLabel required>O desvio foi tratado?</FieldLabel>
        <SegmentedControl options={["Sim", "Não"]} value={tratado} onChange={setTratado} />
      </Card>

      <Card>
        <div className="flex items-center justify-between mb-1.5 gap-2">
          <FieldLabel required>Descrição do desvio</FieldLabel>
          <button
            type="button"
            onClick={falar}
            className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-full text-xs font-semibold whitespace-nowrap ${listening ? "animate-pulse" : ""}`}
            style={{ backgroundColor: C.accent, color: C.primaryDark }}
          >
            <Mic size={14} /> {listening ? "Ouvindo..." : "Falar descrição"}
          </button>
        </div>
        <textarea
          value={descricao}
          onChange={(e) => setDescricao(e.target.value.slice(0, 2000))}
          rows={5}
          placeholder="Descreva o desvio observado..."
          className="w-full rounded-xl border border-gray-300 p-3 text-sm focus:outline-none focus:ring-2"
          style={{ "--tw-ring-color": C.primary }}
        />
        <div className="flex items-center justify-between mt-1">
          {vozErro ? (
            <span className="text-xs flex items-center gap-1" style={{ color: C.danger }}>
              <AlertTriangle size={12} /> {vozErro}
            </span>
          ) : <span />}
          <div className="text-right text-xs text-gray-400">{descricao.length}/2000</div>
        </div>
      </Card>

      <Card>
        <FieldLabel>Foto (opcional)</FieldLabel>
        <div className="flex items-center gap-3">
          <label className="inline-flex items-center gap-2 px-4 py-2.5 rounded-xl border border-gray-300 text-sm font-semibold cursor-pointer hover:border-[var(--primary)]">
            <Camera size={16} /> Tirar / selecionar foto
            <input type="file" accept="image/*" capture="environment" className="hidden" onChange={handleFoto} />
          </label>
          {fotoProcessando && <Loader2 className="animate-spin text-gray-400" size={18} />}
          {foto && <img src={foto} alt="Pré-visualização" className="w-14 h-14 object-cover rounded-lg border" />}
          {foto && (
            <button onClick={() => setFoto(null)} className="text-xs text-red-500 underline">remover</button>
          )}
        </div>
        <p className="text-xs text-gray-400 mt-1">A foto é convertida para JPG e compactada para ≤ 500KB automaticamente.</p>
      </Card>

      <Card>
        <div className="flex items-center justify-between gap-2 text-sm">
          <div className="flex items-center gap-2">
            <MapPin size={16} style={{ color: loc.status === "ok" ? C.success : C.textMuted }} />
            {loc.status === "carregando" && "Capturando localização..."}
            {loc.status === "ok" && `Localização capturada (${loc.lat.toFixed(5)}, ${loc.lng.toFixed(5)})`}
            {loc.status === "negado" && "Permissão de localização negada — o registro será enviado mesmo assim"}
            {loc.status === "indisponivel" && "Localização indisponível — o registro será enviado mesmo assim"}
          </div>
          {loc.status !== "carregando" && loc.status !== "ok" && (
            <button type="button" onClick={() => captureLocation(setLoc)} className="text-xs font-semibold underline whitespace-nowrap" style={{ color: C.primary }}>
              Tentar novamente
            </button>
          )}
        </div>
      </Card>

      <button
        disabled={!podeEnviar}
        onClick={handleEnviar}
        className="w-full rounded-xl py-3.5 font-bold text-white text-base disabled:opacity-40 transition-opacity flex items-center justify-center gap-2"
        style={{ backgroundColor: C.primary }}
      >
        {enviando && <Loader2 className="animate-spin" size={18} />}
        Enviar registro
      </button>
    </div>
  );
}

/* ============================================================
   ABA: MEUS DESVIOS / HISTÓRICO  (RF-030 a RF-033)
   ============================================================ */
function HistoricoTab({ currentUser, desvios, fotos, onTratar }) {
  const [selecionado, setSelecionado] = useState(null);
  const isGestorOuAdmin = currentUser.perfil !== "colaborador";

  const lista = useMemo(() => {
    const base = isGestorOuAdmin
      ? desvios.filter((d) => d.empresaNome === empresaNomeDoUsuario(currentUser))
      : desvios.filter((d) => d.usuarioId === currentUser.id);
    return [...base].sort((a, b) => new Date(b.dataHora) - new Date(a.dataHora));
  }, [desvios, currentUser]);

  const exportar = () => {
    const ws = XLSX.utils.json_to_sheet(
      lista.map((d) => ({
        Protocolo: d.protocolo,
        Data: formatDateTime(d.dataHora),
        Colaborador: d.nomeColaborador,
        Matricula: d.matricula,
        Empresa: d.empresaNome,
        Area: d.areaNome,
        Cargo: d.cargo,
        Local: d.local,
        Tratado: d.tratado ? "Sim" : "Não",
        Descricao: d.descricao,
        Latitude: d.lat ?? "",
        Longitude: d.lng ?? "",
      }))
    );
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Desvios");
    XLSX.writeFile(wb, "desvios.xlsx");
  };

  return (
    <div className="max-w-3xl mx-auto space-y-3">
      <div className="flex items-center justify-between">
        <h2 className="text-lg font-bold">{isGestorOuAdmin ? "Desvios da empresa" : "Meus desvios"}</h2>
        <button onClick={exportar} className="inline-flex items-center gap-2 text-sm font-semibold px-3 py-2 rounded-xl border border-gray-300 hover:border-[var(--primary)]">
          <FileSpreadsheet size={16} /> Exportar Excel
        </button>
      </div>

      {lista.length === 0 && (
        <Card className="text-center text-gray-400 py-10">Nenhum desvio registrado ainda.</Card>
      )}

      {lista.map((d) => (
        <Card key={d.id} className="cursor-pointer hover:shadow-md transition-shadow" onClick={() => setSelecionado(d)}>
          <div className="flex items-center justify-between">
            <div>
              <div className="font-bold">{d.protocolo}</div>
              <div className="text-xs text-gray-400">{formatDateTime(d.dataHora)} · {d.local}</div>
              {isGestorOuAdmin && <div className="text-xs text-gray-400">{d.nomeColaborador} · {d.areaNome}</div>}
            </div>
            <StatusBadge tratado={d.tratado} />
          </div>
        </Card>
      ))}

      {selecionado && (
        <DetalheModal
          desvio={selecionado}
          fotoDataUrl={fotos[selecionado.id]}
          onClose={() => setSelecionado(null)}
          podeTratar={isGestorOuAdmin}
          onTratar={async (novoStatus, obs) => {
            await onTratar(selecionado.id, novoStatus, obs);
            setSelecionado({ ...selecionado, tratado: novoStatus });
          }}
        />
      )}
    </div>
  );
}

function empresaNomeDoUsuario(user) {
  return user._empresaNomeCache;
}

function DetalheModal({ desvio, fotoDataUrl, onClose, podeTratar, onTratar }) {
  const [obs, setObs] = useState("");
  const subgrupos = useMemo(() => classificarSubgrupos(desvio.descricao), [desvio.descricao]);
  return (
    <div className="fixed inset-0 bg-black/40 flex items-center justify-center p-4 z-50" onClick={onClose}>
      <div className="bg-white rounded-2xl max-w-lg w-full p-5 max-h-[85vh] overflow-y-auto" onClick={(e) => e.stopPropagation()}>
        <div className="flex justify-between items-start mb-3">
          <h3 className="text-lg font-bold">{desvio.protocolo}</h3>
          <button onClick={onClose}><X size={20} /></button>
        </div>
        <StatusBadge tratado={desvio.tratado} />
        <div className="mt-3 space-y-1.5 text-sm">
          <div><span className="text-gray-400">Data/Hora:</span> {formatDateTime(desvio.dataHora)}</div>
          <div><span className="text-gray-400">Colaborador:</span> {desvio.nomeColaborador} ({desvio.matricula})</div>
          <div><span className="text-gray-400">Empresa:</span> {desvio.empresaNome}</div>
          <div><span className="text-gray-400">Área:</span> {desvio.areaNome}</div>
          <div><span className="text-gray-400">Cargo:</span> {desvio.cargo}</div>
          <div><span className="text-gray-400">Local do evento:</span> {desvio.local}</div>
        </div>
        <div className="mt-3">
          <div className="text-xs font-semibold text-gray-400 uppercase mb-1">Subgrupo(s) de Segurança (auto)</div>
          <div className="flex flex-wrap gap-1.5">
            {subgrupos.map((sg) => (
              <span key={sg.chave} className="text-xs font-semibold px-2 py-1 rounded-full text-white" style={{ backgroundColor: sg.cor }}>
                {sg.nome}
              </span>
            ))}
          </div>
        </div>
        <div className="mt-3">
          <div className="text-xs font-semibold text-gray-400 uppercase mb-1">Descrição</div>
          <p className="text-sm whitespace-pre-wrap">{desvio.descricao}</p>
        </div>
        {fotoDataUrl && (
          <div className="mt-3">
            <div className="text-xs font-semibold text-gray-400 uppercase mb-1">Foto</div>
            <img src={fotoDataUrl} alt="Foto do desvio" className="rounded-xl max-h-64 object-contain" />
          </div>
        )}
        {desvio.lat && (
          <div className="mt-3">
            <a
              href={`https://www.google.com/maps?q=${desvio.lat},${desvio.lng}`}
              target="_blank" rel="noreferrer"
              className="inline-flex items-center gap-1.5 text-sm font-semibold"
              style={{ color: C.primary }}
            >
              <MapPinned size={16} /> Ver localização no mapa
            </a>
          </div>
        )}
        {podeTratar && !desvio.tratado && (
          <div className="mt-4 border-t pt-3">
            <FieldLabel>Observação de tratamento</FieldLabel>
            <textarea
              value={obs}
              onChange={(e) => setObs(e.target.value)}
              rows={2}
              className="w-full rounded-xl border border-gray-300 p-2 text-sm mb-2"
              placeholder="Descreva a ação tomada..."
            />
            <button
              onClick={() => onTratar(true, obs)}
              className="w-full rounded-xl py-2.5 font-semibold text-white"
              style={{ backgroundColor: C.success }}
            >
              Marcar como tratado
            </button>
          </div>
        )}
      </div>
    </div>
  );
}

/* ============================================================
   CLASSIFICAÇÃO DE SEGURANÇA DO TRABALHO
   ------------------------------------------------------------
   Como o formulário de registro não pede uma categoria de risco
   (para manter o registro rápido, com poucos campos), o dashboard
   infere "subgrupos" de SSO a partir de palavras-chave encontradas
   na descrição do desvio. É uma classificação automática e
   aproximada (não substitui análise humana), pensada para dar uma
   visão inicial de QUE TIPO de desvio predomina em cada local do
   evento (Escritório / Deslocamento / Execução).
   ============================================================ */
const SUBGRUPOS_SSO = [
  {
    chave: "EPI",
    nome: "Uso de EPI",
    cor: C.danger,
    termos: ["epi", "equipamento de proteção", "luva", "luvas", "capacete", "óculos de proteção",
      "protetor auricular", "cinto de segurança", "trava-quedas", "máscara", "bota", "botina"],
  },
  {
    chave: "ELETRICO",
    nome: "Risco Elétrico",
    cor: "#8E24AA",
    termos: ["energizad", "choque", "tensão", "rede elétrica", "linha viva", "curto-circuito",
      "desenergizad", "aterramento", "subestação", "alta tensão", "baixa tensão"],
  },
  {
    chave: "QUEDA_ALTURA",
    nome: "Trabalho em Altura / Queda",
    cor: "#F2A900",
    termos: ["altura", "queda", "andaime", "escada", "poste", "torre", "telhado", "ancoragem"],
  },
  {
    chave: "VEICULAR",
    nome: "Trânsito / Veicular",
    cor: "#0B5FA5",
    termos: ["veículo", "carro", "caminhão", "trânsito", "colisão", "ultrapassagem", "velocidade",
      "direção", "motorista", "via", "estrada", "rodovia"],
  },
  {
    chave: "ERGONOMIA",
    nome: "Ergonomia / Postura",
    cor: "#1E8E3E",
    termos: ["postura", "ergonomi", "peso", "levantamento de carga", "esforço repetitivo", "mobiliário",
      "cadeira", "monitor", "repetitivo"],
  },
  {
    chave: "SINALIZACAO",
    nome: "Sinalização / Isolamento",
    cor: "#5F6368",
    termos: ["sinalização", "isolamento", "cone", "fita zebrada", "bloqueio", "placa de aviso", "barreira"],
  },
  {
    chave: "FERRAMENTAS",
    nome: "Ferramentas / Equipamentos",
    cor: "#8AB6D6",
    termos: ["ferramenta", "equipamento danificado", "máquina", "manutenção de equipamento", "guincho",
      "talha", "escavadeira", "munck"],
  },
  {
    chave: "ORGANIZACAO",
    nome: "Organização / Limpeza (5S)",
    cor: "#F2C94C",
    termos: ["desorganiz", "limpeza", "obstrução", "piso escorregadio", "vazamento", "objeto no caminho",
      "armazenamento", "5s"],
  },
  {
    chave: "PROCEDIMENTO",
    nome: "Procedimento / Comportamento",
    cor: "#D93025",
    termos: ["procedimento", "atalho", "pressa", "não seguiu", "improviso", "treinamento",
      "comportamento", "distração", "celular"],
  },
];

const SUBGRUPO_OUTROS = { chave: "OUTROS", nome: "Outros / Não classificado", cor: "#9AA0A6" };

// Classifica uma descrição em um (ou mais) subgrupos, com base em
// palavras-chave encontradas no texto.
function classificarSubgrupos(descricao) {
  if (!descricao) return [SUBGRUPO_OUTROS];
  const texto = descricao.toLowerCase();
  const encontrados = SUBGRUPOS_SSO.filter((sg) => sg.termos.some((t) => texto.includes(t)));
  return encontrados.length > 0 ? encontrados : [SUBGRUPO_OUTROS];
}

/* ============================================================
   ABA: DASHBOARD GERENCIAL  (RF-040 a RF-049, simplificado)
   ============================================================ */
const PIE_COLORS = [C.success, C.danger];
const BAR_COLORS = [C.primary, C.accent, "#5F6368", "#8AB6D6", "#F2C94C"];

function DashboardTab({ currentUser, empresas, areas, desvios }) {
  const escopo = useMemo(() => {
    if (currentUser.perfil === "admin") return desvios;
    return desvios.filter((d) => d.empresaNome === empresaNomeDoUsuario(currentUser));
  }, [desvios, currentUser]);

  const [filtroArea, setFiltroArea] = useState("Todas");

  const filtrados = useMemo(() => {
    if (filtroArea === "Todas") return escopo;
    return escopo.filter((d) => d.areaNome === filtroArea);
  }, [escopo, filtroArea]);

  const areasDisponiveis = useMemo(() => {
    const set = new Set(escopo.map((d) => d.areaNome));
    return ["Todas", ...Array.from(set)];
  }, [escopo]);

  const total = filtrados.length;
  const tratados = filtrados.filter((d) => d.tratado).length;
  const naoTratados = total - tratados;

  const pieData = [
    { name: "Tratados", value: tratados },
    { name: "Não tratados", value: naoTratados },
  ];

  const tendencia = useMemo(() => {
    const map = {};
    filtrados.forEach((d) => {
      const k = dateKey(d.dataHora);
      map[k] = (map[k] || 0) + 1;
    });
    return Object.entries(map)
      .sort((a, b) => (a[0] > b[0] ? 1 : -1))
      .map(([data, total]) => ({ data: data.slice(5), total }));
  }, [filtrados]);

  const rankingPor = (campo) => {
    const map = {};
    filtrados.forEach((d) => {
      map[d[campo]] = (map[d[campo]] || 0) + 1;
    });
    return Object.entries(map)
      .map(([nome, total]) => ({ nome, total }))
      .sort((a, b) => b.total - a.total)
      .slice(0, 6);
  };

  // ---- Visão de Segurança do Trabalho: Local do Evento x Subgrupos ----
  // Cada desvio é classificado em 1+ subgrupos a partir de palavras-chave
  // na descrição (ver classificarSubgrupos). Um mesmo desvio pode contar
  // em mais de um subgrupo (ex.: descreve risco elétrico E falta de EPI).
  const desviosClassificados = useMemo(() => {
    return filtrados.map((d) => ({ ...d, _subgrupos: classificarSubgrupos(d.descricao) }));
  }, [filtrados]);

  const subgruposPorLocal = useMemo(() => {
    const porLocal = {};
    LOCAIS.forEach((l) => { porLocal[l] = {}; });
    desviosClassificados.forEach((d) => {
      if (!porLocal[d.local]) porLocal[d.local] = {};
      d._subgrupos.forEach((sg) => {
        porLocal[d.local][sg.nome] = (porLocal[d.local][sg.nome] || 0) + 1;
      });
    });
    return porLocal;
  }, [desviosClassificados]);

  const rankingSubgruposGeral = useMemo(() => {
    const map = {};
    desviosClassificados.forEach((d) => {
      d._subgrupos.forEach((sg) => {
        map[sg.nome] = map[sg.nome] || { nome: sg.nome, cor: sg.cor, total: 0 };
        map[sg.nome].total += 1;
      });
    });
    return Object.values(map).sort((a, b) => b.total - a.total);
  }, [desviosClassificados]);

  const corDoSubgrupo = (nome) => {
    const sg = SUBGRUPOS_SSO.find((s) => s.nome === nome);
    return sg ? sg.cor : SUBGRUPO_OUTROS.cor;
  };

  const exportarRelatorio = () => {
    const ws = XLSX.utils.json_to_sheet(
      desviosClassificados.map((d) => ({
        Protocolo: d.protocolo, Data: formatDateTime(d.dataHora), Empresa: d.empresaNome,
        Area: d.areaNome, Cargo: d.cargo, Local: d.local, Tratado: d.tratado ? "Sim" : "Não",
        "Subgrupos SSO": d._subgrupos.map((s) => s.nome).join("; "),
        Descricao: d.descricao,
      }))
    );
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Relatorio");
    XLSX.writeFile(wb, "relatorio_desvios.xlsx");
  };

  return (
    <div className="max-w-5xl mx-auto space-y-4">
      <div className="flex flex-wrap items-center justify-between gap-2">
        <h2 className="text-lg font-bold">Dashboard Gerencial</h2>
        <div className="flex items-center gap-2">
          <select value={filtroArea} onChange={(e) => setFiltroArea(e.target.value)} className="rounded-xl border border-gray-300 text-sm px-3 py-2">
            {areasDisponiveis.map((a) => <option key={a} value={a}>{a}</option>)}
          </select>
          <button onClick={exportarRelatorio} className="inline-flex items-center gap-2 text-sm font-semibold px-3 py-2 rounded-xl border border-gray-300 hover:border-[var(--primary)]">
            <FileSpreadsheet size={16} /> Exportar Excel
          </button>
        </div>
      </div>

      <div className="grid grid-cols-2 md:grid-cols-4 gap-3">
        <Card><div className="text-xs text-gray-400 mb-1">Total de desvios</div><div className="text-2xl font-extrabold" style={{ color: C.primary }}>{total}</div></Card>
        <Card><div className="text-xs text-gray-400 mb-1">Tratados</div><div className="text-2xl font-extrabold" style={{ color: C.success }}>{tratados}</div></Card>
        <Card><div className="text-xs text-gray-400 mb-1">Não tratados</div><div className="text-2xl font-extrabold" style={{ color: C.danger }}>{naoTratados}</div></Card>
        <Card><div className="text-xs text-gray-400 mb-1">% Tratados</div><div className="text-2xl font-extrabold">{total ? Math.round((tratados / total) * 100) : 0}%</div></Card>
      </div>

      <div className="grid md:grid-cols-2 gap-4">
        <Card>
          <div className="text-sm font-semibold mb-2">Tratados x Não tratados</div>
          {total === 0 ? <EmptyChart /> : (
            <ResponsiveContainer width="100%" height={220}>
              <PieChart>
                <Pie data={pieData} dataKey="value" nameKey="name" innerRadius={50} outerRadius={80} paddingAngle={3}>
                  {pieData.map((_, i) => <Cell key={i} fill={PIE_COLORS[i]} />)}
                </Pie>
                <Tooltip /><Legend />
              </PieChart>
            </ResponsiveContainer>
          )}
        </Card>

        <Card>
          <div className="text-sm font-semibold mb-2">Tendência diária</div>
          {tendencia.length === 0 ? <EmptyChart /> : (
            <ResponsiveContainer width="100%" height={220}>
              <LineChart data={tendencia}>
                <CartesianGrid strokeDasharray="3 3" />
                <XAxis dataKey="data" fontSize={11} />
                <YAxis allowDecimals={false} fontSize={11} />
                <Tooltip />
                <Line type="monotone" dataKey="total" stroke={C.primary} strokeWidth={2} dot={{ r: 3 }} />
              </LineChart>
            </ResponsiveContainer>
          )}
        </Card>

        <Card>
          <div className="text-sm font-semibold mb-2">Ranking por Área</div>
          {total === 0 ? <EmptyChart /> : (
            <ResponsiveContainer width="100%" height={220}>
              <BarChart data={rankingPor("areaNome")} layout="vertical" margin={{ left: 20 }}>
                <XAxis type="number" allowDecimals={false} fontSize={11} />
                <YAxis type="category" dataKey="nome" width={120} fontSize={11} />
                <Tooltip />
                <Bar dataKey="total" radius={[0, 6, 6, 0]}>
                  {rankingPor("areaNome").map((_, i) => <Cell key={i} fill={BAR_COLORS[i % BAR_COLORS.length]} />)}
                </Bar>
              </BarChart>
            </ResponsiveContainer>
          )}
        </Card>

        <Card>
          <div className="text-sm font-semibold mb-2">Ranking por Cargo</div>
          {total === 0 ? <EmptyChart /> : (
            <ResponsiveContainer width="100%" height={220}>
              <BarChart data={rankingPor("cargo")} layout="vertical" margin={{ left: 20 }}>
                <XAxis type="number" allowDecimals={false} fontSize={11} />
                <YAxis type="category" dataKey="nome" width={120} fontSize={11} />
                <Tooltip />
                <Bar dataKey="total" radius={[0, 6, 6, 0]}>
                  {rankingPor("cargo").map((_, i) => <Cell key={i} fill={BAR_COLORS[i % BAR_COLORS.length]} />)}
                </Bar>
              </BarChart>
            </ResponsiveContainer>
          )}
        </Card>
      </div>

      {currentUser.perfil === "admin" && (
        <Card>
          <div className="text-sm font-semibold mb-2">Ranking por Empresa (visão corporativa)</div>
          {desvios.length === 0 ? <EmptyChart /> : (
            <ResponsiveContainer width="100%" height={200}>
              <BarChart data={Object.entries(desvios.reduce((acc, d) => ({ ...acc, [d.empresaNome]: (acc[d.empresaNome] || 0) + 1 }), {})).map(([nome, total]) => ({ nome, total }))} layout="vertical" margin={{ left: 20 }}>
                <XAxis type="number" allowDecimals={false} fontSize={11} />
                <YAxis type="category" dataKey="nome" width={160} fontSize={11} />
                <Tooltip />
                <Bar dataKey="total" radius={[0, 6, 6, 0]} fill={C.primary} />
              </BarChart>
            </ResponsiveContainer>
          )}
        </Card>
      )}

      {/* ============================================================
          SEÇÃO: SEGURANÇA DO TRABALHO
          Subgrupos inferidos automaticamente a partir da descrição,
          separados por Local do Evento (Escritório / Deslocamento /
          Execução), para apoiar a análise do SESMT/SSO.
          ============================================================ */}
      <div className="pt-2">
        <h3 className="text-base font-bold mb-1">Visão de Segurança do Trabalho</h3>
        <p className="text-xs text-gray-400 mb-3">
          Subgrupos identificados automaticamente a partir de palavras-chave na descrição do desvio.
          Classificação aproximada — um mesmo desvio pode pertencer a mais de um subgrupo.
        </p>
      </div>

      <Card>
        <div className="text-sm font-semibold mb-2">Ranking geral de subgrupos de risco</div>
        {rankingSubgruposGeral.length === 0 ? <EmptyChart /> : (
          <ResponsiveContainer width="100%" height={260}>
            <BarChart data={rankingSubgruposGeral} layout="vertical" margin={{ left: 20 }}>
              <XAxis type="number" allowDecimals={false} fontSize={11} />
              <YAxis type="category" dataKey="nome" width={170} fontSize={11} />
              <Tooltip />
              <Bar dataKey="total" radius={[0, 6, 6, 0]}>
                {rankingSubgruposGeral.map((entry, i) => <Cell key={i} fill={entry.cor} />)}
              </Bar>
            </BarChart>
          </ResponsiveContainer>
        )}
      </Card>

      <div className="grid md:grid-cols-3 gap-4">
        {LOCAIS.map((local) => {
          const dadosLocal = Object.entries(subgruposPorLocal[local] || {})
            .map(([nome, total]) => ({ nome, total }))
            .sort((a, b) => b.total - a.total);
          const totalLocal = dadosLocal.reduce((s, d) => s + d.total, 0);
          return (
            <Card key={local}>
              <div className="flex items-center justify-between mb-2">
                <div className="text-sm font-semibold">{local}</div>
                <span className="text-xs font-bold px-2 py-0.5 rounded-full" style={{ backgroundColor: C.bg, color: C.primary }}>
                  {totalLocal} {totalLocal === 1 ? "desvio" : "desvios"}
                </span>
              </div>
              {dadosLocal.length === 0 ? (
                <div className="h-[160px] flex items-center justify-center text-xs text-gray-400">Sem dados para exibir</div>
              ) : (
                <ResponsiveContainer width="100%" height={Math.max(160, dadosLocal.length * 34)}>
                  <BarChart data={dadosLocal} layout="vertical" margin={{ left: 8, right: 8 }}>
                    <XAxis type="number" allowDecimals={false} fontSize={10} />
                    <YAxis type="category" dataKey="nome" width={110} fontSize={10} />
                    <Tooltip />
                    <Bar dataKey="total" radius={[0, 6, 6, 0]}>
                      {dadosLocal.map((entry, i) => <Cell key={i} fill={corDoSubgrupo(entry.nome)} />)}
                    </Bar>
                  </BarChart>
                </ResponsiveContainer>
              )}
            </Card>
          );
        })}
      </div>
    </div>
  );
}

function EmptyChart() {
  return <div className="h-[220px] flex items-center justify-center text-sm text-gray-400">Sem dados para exibir</div>;
}

/* ============================================================
   ABA: ADMINISTRAÇÃO (Usuários, Empresas, Áreas + Excel)
   ============================================================ */
function AdminTab({ empresas, areas, usuarios, desvios, onUpdate }) {
  const [sub, setSub] = useState("usuarios");

  const exportarCadastros = () => {
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(empresas.map(({ id, nome }) => ({ id, nome }))), "Empresas");
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(areas.map(({ id, empresaId, nome }) => ({ id, empresaId, nome }))), "Areas");
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(usuarios.map(({ id, nome, empresaId, areaId, cargo, matricula, perfil }) => ({ id, nome, empresaId, areaId, cargo, matricula, perfil }))), "Usuarios");
    XLSX.writeFile(wb, "cadastros.xlsx");
  };

  const importarCadastros = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const buf = await file.arrayBuffer();
    const wb = XLSX.read(buf, { type: "array" });
    const get = (sheet) => (wb.Sheets[sheet] ? XLSX.utils.sheet_to_json(wb.Sheets[sheet]) : null);
    const novasEmpresas = get("Empresas");
    const novasAreas = get("Areas");
    const novosUsuarios = get("Usuarios");
    await onUpdate({
      empresas: novasEmpresas ? novasEmpresas.map((r) => ({ id: String(r.id || uid()), nome: r.nome })) : undefined,
      areas: novasAreas ? novasAreas.map((r) => ({ id: String(r.id || uid()), empresaId: String(r.empresaId), nome: r.nome })) : undefined,
      usuarios: novosUsuarios ? novosUsuarios.map((r) => ({
        id: String(r.id || uid()), nome: r.nome, empresaId: String(r.empresaId), areaId: String(r.areaId),
        cargo: r.cargo, matricula: String(r.matricula), perfil: r.perfil || "colaborador",
      })) : undefined,
    });
    e.target.value = "";
  };

  return (
    <div className="max-w-4xl mx-auto space-y-4">
      <div className="flex flex-wrap items-center justify-between gap-2">
        <div className="flex gap-2">
          {[
            { k: "usuarios", l: "Usuários", icon: Users },
            { k: "empresas", l: "Empresas", icon: Building2 },
            { k: "areas", l: "Áreas", icon: ListChecks },
          ].map(({ k, l, icon: Icon }) => (
            <button key={k} onClick={() => setSub(k)}
              className={`inline-flex items-center gap-1.5 px-3 py-2 rounded-xl text-sm font-semibold ${sub === k ? "text-white" : "text-gray-500 border border-gray-300"}`}
              style={sub === k ? { backgroundColor: C.primary } : {}}>
              <Icon size={15} /> {l}
            </button>
          ))}
        </div>
        <div className="flex gap-2">
          <button onClick={exportarCadastros} className="inline-flex items-center gap-2 text-sm font-semibold px-3 py-2 rounded-xl border border-gray-300 hover:border-[var(--primary)]">
            <Download size={16} /> Exportar cadastros (Excel)
          </button>
          <label className="inline-flex items-center gap-2 text-sm font-semibold px-3 py-2 rounded-xl border border-gray-300 cursor-pointer hover:border-[var(--primary)]">
            <Upload size={16} /> Importar (Excel)
            <input type="file" accept=".xlsx,.xls" className="hidden" onChange={importarCadastros} />
          </label>
        </div>
      </div>

      {sub === "empresas" && <EmpresasAdmin empresas={empresas} areas={areas} usuarios={usuarios} desvios={desvios} onUpdate={onUpdate} />}
      {sub === "areas" && <AreasAdmin empresas={empresas} areas={areas} usuarios={usuarios} desvios={desvios} onUpdate={onUpdate} />}
      {sub === "usuarios" && <UsuariosAdmin empresas={empresas} areas={areas} usuarios={usuarios} onUpdate={onUpdate} />}
    </div>
  );
}

function EmpresasAdmin({ empresas, areas, usuarios, desvios, onUpdate }) {
  const [novo, setNovo] = useState("");
  const adicionar = async () => {
    if (!novo.trim()) return;
    await onUpdate({ empresas: [...empresas, { id: uid(), nome: novo.trim() }] });
    setNovo("");
  };
  const remover = async (id) => {
    const emUso = areas.some((a) => a.empresaId === id) || usuarios.some((u) => u.empresaId === id);
    if (emUso) { alert("Não é possível excluir: existem áreas ou usuários vinculados a esta empresa."); return; }
    await onUpdate({ empresas: empresas.filter((e) => e.id !== id) });
  };
  return (
    <Card>
      <div className="flex gap-2 mb-3">
        <input value={novo} onChange={(e) => setNovo(e.target.value)} placeholder="Nome da nova empresa" className="flex-1 rounded-xl border border-gray-300 px-3 py-2 text-sm" />
        <button onClick={adicionar} className="px-4 rounded-xl text-white font-semibold flex items-center gap-1" style={{ backgroundColor: C.primary }}><Plus size={16} /> Adicionar</button>
      </div>
      <div className="space-y-1.5">
        {empresas.map((e) => (
          <div key={e.id} className="flex items-center justify-between border rounded-xl px-3 py-2 text-sm">
            <span>{e.nome}</span>
            <button onClick={() => remover(e.id)}><Trash2 size={16} className="text-gray-400 hover:text-red-500" /></button>
          </div>
        ))}
      </div>
    </Card>
  );
}

function AreasAdmin({ empresas, areas, usuarios, desvios, onUpdate }) {
  const [nome, setNome] = useState("");
  const [empresaId, setEmpresaId] = useState(empresas[0]?.id || "");
  const adicionar = async () => {
    if (!nome.trim() || !empresaId) return;
    await onUpdate({ areas: [...areas, { id: uid(), empresaId, nome: nome.trim() }] });
    setNome("");
  };
  const remover = async (id) => {
    const emUso = usuarios.some((u) => u.areaId === id);
    if (emUso) { alert("Não é possível excluir: existem usuários vinculados a esta área."); return; }
    await onUpdate({ areas: areas.filter((a) => a.id !== id) });
  };
  return (
    <Card>
      <div className="flex flex-wrap gap-2 mb-3">
        <select value={empresaId} onChange={(e) => setEmpresaId(e.target.value)} className="rounded-xl border border-gray-300 px-3 py-2 text-sm">
          {empresas.map((e) => <option key={e.id} value={e.id}>{e.nome}</option>)}
        </select>
        <input value={nome} onChange={(e) => setNome(e.target.value)} placeholder="Nome da nova área" className="flex-1 rounded-xl border border-gray-300 px-3 py-2 text-sm min-w-[160px]" />
        <button onClick={adicionar} className="px-4 rounded-xl text-white font-semibold flex items-center gap-1" style={{ backgroundColor: C.primary }}><Plus size={16} /> Adicionar</button>
      </div>
      <div className="space-y-1.5">
        {areas.map((a) => (
          <div key={a.id} className="flex items-center justify-between border rounded-xl px-3 py-2 text-sm">
            <span>{a.nome} <span className="text-gray-400">— {empresas.find((e) => e.id === a.empresaId)?.nome}</span></span>
            <button onClick={() => remover(a.id)}><Trash2 size={16} className="text-gray-400 hover:text-red-500" /></button>
          </div>
        ))}
      </div>
    </Card>
  );
}

function UsuariosAdmin({ empresas, areas, usuarios, onUpdate }) {
  const vazio = { nome: "", matricula: "", cargo: "", empresaId: empresas[0]?.id || "", areaId: "", perfil: "colaborador" };
  const [form, setForm] = useState(vazio);
  const [editandoId, setEditandoId] = useState(null);

  const areasDaEmpresa = areas.filter((a) => a.empresaId === form.empresaId);

  const salvar = async () => {
    if (!form.nome || !form.matricula || !form.areaId) return;
    if (editandoId) {
      await onUpdate({ usuarios: usuarios.map((u) => (u.id === editandoId ? { ...form, id: editandoId } : u)) });
    } else {
      await onUpdate({ usuarios: [...usuarios, { ...form, id: uid() }] });
    }
    setForm(vazio);
    setEditandoId(null);
  };

  const editar = (u) => { setForm({ ...u }); setEditandoId(u.id); };
  const remover = async (id) => {
    await onUpdate({ usuarios: usuarios.filter((u) => u.id !== id) });
    if (editandoId === id) { setForm(vazio); setEditandoId(null); }
  };

  return (
    <div className="space-y-3">
      <Card>
        <p className="text-xs font-semibold uppercase text-gray-400 mb-2">{editandoId ? "Editar usuário" : "Novo usuário"}</p>
        <div className="grid md:grid-cols-3 gap-2">
          <input placeholder="Nome" value={form.nome} onChange={(e) => setForm({ ...form, nome: e.target.value })} className="rounded-xl border border-gray-300 px-3 py-2 text-sm" />
          <input placeholder="Matrícula" value={form.matricula} onChange={(e) => setForm({ ...form, matricula: e.target.value })} className="rounded-xl border border-gray-300 px-3 py-2 text-sm" />
          <input placeholder="Cargo" value={form.cargo} onChange={(e) => setForm({ ...form, cargo: e.target.value })} className="rounded-xl border border-gray-300 px-3 py-2 text-sm" />
          <select value={form.empresaId} onChange={(e) => setForm({ ...form, empresaId: e.target.value, areaId: "" })} className="rounded-xl border border-gray-300 px-3 py-2 text-sm">
            {empresas.map((e) => <option key={e.id} value={e.id}>{e.nome}</option>)}
          </select>
          <select value={form.areaId} onChange={(e) => setForm({ ...form, areaId: e.target.value })} className="rounded-xl border border-gray-300 px-3 py-2 text-sm">
            <option value="">Selecione a área...</option>
            {areasDaEmpresa.map((a) => <option key={a.id} value={a.id}>{a.nome}</option>)}
          </select>
          <select value={form.perfil} onChange={(e) => setForm({ ...form, perfil: e.target.value })} className="rounded-xl border border-gray-300 px-3 py-2 text-sm">
            <option value="colaborador">Colaborador</option>
            <option value="gestor">Gestor (vê dashboard da empresa)</option>
            <option value="admin">Administrador</option>
          </select>
        </div>
        <div className="flex gap-2 mt-2">
          <button onClick={salvar} className="px-4 py-2 rounded-xl text-white font-semibold text-sm" style={{ backgroundColor: C.primary }}>
            {editandoId ? "Salvar alterações" : "Adicionar usuário"}
          </button>
          {editandoId && <button onClick={() => { setForm(vazio); setEditandoId(null); }} className="px-4 py-2 rounded-xl border text-sm">Cancelar</button>}
        </div>
      </Card>

      <Card>
        <div className="space-y-1.5">
          {usuarios.map((u) => (
            <div key={u.id} className="flex items-center justify-between border rounded-xl px-3 py-2 text-sm">
              <div>
                <div className="font-medium">{u.nome} <span className="text-gray-400">· {u.matricula}</span></div>
                <div className="text-xs text-gray-400">
                  {empresas.find((e) => e.id === u.empresaId)?.nome} · {areas.find((a) => a.id === u.areaId)?.nome} · {u.cargo} · {u.perfil}
                </div>
              </div>
              <div className="flex gap-2">
                <button onClick={() => editar(u)}><Pencil size={16} className="text-gray-400 hover:text-[var(--primary)]" /></button>
                <button onClick={() => remover(u.id)}><Trash2 size={16} className="text-gray-400 hover:text-red-500" /></button>
              </div>
            </div>
          ))}
        </div>
      </Card>
    </div>
  );
}

/* ============================================================
   TELA DE LOGIN POR MATRÍCULA
   ============================================================ */
function LoginScreen({ onEntrar }) {
  const [matricula, setMatricula] = useState("");
  const [erro, setErro] = useState("");

  const handleEntrar = () => {
    if (!matricula.trim()) return;
    const ok = onEntrar(matricula.trim());
    if (!ok) setErro("Matrícula não cadastrada - Solicitar cadastro ao SESMT da ESE.");
  };

  return (
    <div className="min-h-screen flex items-center justify-center p-4" style={{ backgroundColor: C.bg }}>
      <Card className="max-w-sm w-full text-center py-8">
        <User size={40} className="mx-auto mb-2" style={{ color: C.primary }} />
        <div className="font-extrabold text-lg mb-1" style={{ color: C.primaryDark }}>Registro de Desvios</div>
        <p className="text-sm text-gray-500 mb-6">Informe sua matrícula para continuar</p>
        <div className="space-y-3">
          <input
            autoFocus
            inputMode="numeric"
            value={matricula}
            onChange={(e) => { setMatricula(e.target.value); setErro(""); }}
            onKeyDown={(e) => { if (e.key === "Enter") handleEntrar(); }}
            placeholder="Número de matrícula"
            className="w-full rounded-xl border border-gray-300 px-4 py-3 text-center text-lg font-semibold tracking-widest focus:outline-none focus:ring-2"
            style={{ "--tw-ring-color": C.primary }}
          />
          {erro && (
            <p className="text-sm flex items-center justify-center gap-1.5" style={{ color: C.danger }}>
              <AlertTriangle size={14} /> {erro}
            </p>
          )}
          <button type="button" onClick={handleEntrar} className="w-full rounded-xl py-3 font-bold text-white" style={{ backgroundColor: C.primary }}>
            Entrar
          </button>
        </div>
      </Card>
    </div>
  );
}

/* ============================================================
   APP PRINCIPAL
   ============================================================ */
export default function App() {
  const [loading, setLoading] = useState(true);
  const [empresas, setEmpresas] = useState([]);
  const [areas, setAreas] = useState([]);
  const [usuarios, setUsuarios] = useState([]);
  const [desvios, setDesvios] = useState([]);
  const [fotos, setFotos] = useState({});
  const [currentUserId, setCurrentUserId] = useState(null);
  const [tab, setTab] = useState("registro");

  useEffect(() => {
    (async () => {
      let emp, ar, us, dv;

      if (SHEET_API_URL) {
        // ---- Modo Planilha (Google Sheets via Apps Script) ----
        const [sEmp, sAr, sUs, sDv] = await Promise.all([
          sheetGet("Empresas"), sheetGet("Areas"), sheetGet("Usuarios"), sheetGet("Desvios"),
        ]);
        emp = (sEmp || SEED_EMPRESAS).map(normalizeCadastroRow);
        ar = (sAr || SEED_AREAS).map(normalizeCadastroRow);
        us = (sUs || SEED_USUARIOS).map(normalizeCadastroRow);
        dv = (sDv || []).map(normalizeDesvioRow);
      } else {
        // ---- Modo demonstração (armazenamento interno do artefato) ----
        emp = await storageGet("cadastro_empresas");
        ar = await storageGet("cadastro_areas");
        us = await storageGet("cadastro_usuarios");
        dv = await storageGet("desvios_lista");
        if (!emp) { emp = SEED_EMPRESAS; await storageSet("cadastro_empresas", emp); }
        if (!ar) { ar = SEED_AREAS; await storageSet("cadastro_areas", ar); }
        if (!us) { us = SEED_USUARIOS; await storageSet("cadastro_usuarios", us); }
        if (!dv) { dv = []; await storageSet("desvios_lista", dv); }
      }

      setEmpresas(emp); setAreas(ar); setUsuarios(us); setDesvios(dv);

      const savedUser = await storageGet("current_user_id", false);
      setCurrentUserId(savedUser && us.find((u) => u.id === savedUser) ? savedUser : null);
      setLoading(false);
    })();
  }, []);

  const currentUser = useMemo(() => {
    const u = usuarios.find((x) => x.id === currentUserId);
    if (!u) return null;
    return { ...u, _empresaNomeCache: empresas.find((e) => e.id === u.empresaId)?.nome };
  }, [usuarios, empresas, currentUserId]);

  const entrarComMatricula = (matricula) => {
    const u = usuarios.find((x) => String(x.matricula).trim() === matricula.trim());
    if (!u) return false;
    setCurrentUserId(u.id);
    storageSet("current_user_id", u.id, false);
    if (u.perfil === "admin") setTab("admin");
    else if (u.perfil === "gestor") setTab("dashboard");
    else setTab("registro");
    return true;
  };

  const sair = () => {
    setCurrentUserId(null);
    storageSet("current_user_id", null, false);
  };

  const salvarDesvio = async (novo, fotoDataUrl) => {
    const novaLista = [...desvios, novo];
    setDesvios(novaLista);
    if (SHEET_API_URL) {
      await sheetPost("Desvios", "append", novo);
    } else {
      await storageSet("desvios_lista", novaLista);
    }
    // Fotos sempre ficam no armazenamento interno do artefato (a planilha
    // não é um bom lugar para imagens em base64).
    if (fotoDataUrl) {
      setFotos((f) => ({ ...f, [novo.id]: fotoDataUrl }));
      await storageSet(`foto_${novo.id}`, fotoDataUrl);
    }
  };

  const tratarDesvio = async (id, novoStatus, obs) => {
    const tratadoEm = new Date().toISOString();
    const novaLista = desvios.map((d) => d.id === id ? { ...d, tratado: novoStatus, observacaoTratamento: obs, tratadoEm } : d);
    setDesvios(novaLista);
    if (SHEET_API_URL) {
      await sheetPost("Desvios", "update", { tratado: novoStatus, observacaoTratamento: obs, tratadoEm }, id);
    } else {
      await storageSet("desvios_lista", novaLista);
    }
  };

  const carregarFoto = async (id) => {
    if (fotos[id]) return;
    const f = await storageGet(`foto_${id}`);
    if (f) setFotos((prev) => ({ ...prev, [id]: f }));
  };

  const atualizarCadastros = async ({ empresas: e, areas: a, usuarios: u }) => {
    if (e) {
      setEmpresas(e);
      if (SHEET_API_URL) await sheetPost("Empresas", "replaceAll", e);
      else await storageSet("cadastro_empresas", e);
    }
    if (a) {
      setAreas(a);
      if (SHEET_API_URL) await sheetPost("Areas", "replaceAll", a);
      else await storageSet("cadastro_areas", a);
    }
    if (u) {
      setUsuarios(u);
      if (SHEET_API_URL) await sheetPost("Usuarios", "replaceAll", u);
      else await storageSet("cadastro_usuarios", u);
    }
  };

  // carrega fotos visíveis ao abrir histórico (best-effort)
  useEffect(() => {
    if (tab === "historico") {
      desvios.forEach((d) => { if (d.temFoto) carregarFoto(d.id); });
    }
  }, [tab, desvios]);

  if (loading) {
    return <div className="min-h-screen flex items-center justify-center" style={{ backgroundColor: C.bg }}><Loader2 className="animate-spin" /></div>;
  }

  if (!currentUser) {
    return <LoginScreen onEntrar={entrarComMatricula} />;
  }

  const tabs = [
    { k: "registro", l: "Registrar Desvio", icon: ClipboardList, perfis: ["colaborador", "gestor", "admin"] },
    { k: "historico", l: currentUser.perfil === "colaborador" ? "Meus Desvios" : "Desvios", icon: ListChecks, perfis: ["colaborador", "gestor", "admin"] },
    { k: "dashboard", l: "Dashboard", icon: LayoutDashboard, perfis: ["gestor", "admin"] },
    { k: "admin", l: "Administração", icon: Users, perfis: ["admin"] },
  ].filter((t) => t.perfis.includes(currentUser.perfil));

  return (
    <div className="min-h-screen" style={{ backgroundColor: C.bg, "--primary": C.primary, "--text-muted": C.textMuted }}>
      <header className="text-white px-4 py-3 sticky top-0 z-10" style={{ backgroundColor: C.primaryDark }}>
        <div className="max-w-5xl mx-auto flex items-center justify-between gap-3">
          <div>
            <div className="font-extrabold text-base leading-tight">Registro de Desvios</div>
            <div className="text-xs opacity-75">
              {SHEET_API_URL ? "Conectado à planilha Google Sheets" : "Modo demonstração · dados internos do artefato"}
            </div>
          </div>
          <div className="flex items-center gap-3 text-sm">
            <div className="text-right leading-tight">
              <div className="font-semibold">{currentUser.nome}</div>
              <div className="text-xs opacity-75">Matrícula {currentUser.matricula}</div>
            </div>
            <button
              onClick={sair}
              title="Sair"
              className="inline-flex items-center gap-1.5 bg-white/10 hover:bg-white/20 border border-white/20 rounded-lg px-2.5 py-1.5 text-xs sm:text-sm font-semibold"
            >
              <LogOut size={15} /> Sair
            </button>
          </div>
        </div>
        <nav className="max-w-5xl mx-auto flex gap-1 mt-2 overflow-x-auto">
          {tabs.map(({ k, l, icon: Icon }) => (
            <button
              key={k}
              onClick={() => setTab(k)}
              className={`inline-flex items-center gap-1.5 px-3 py-2 rounded-lg text-xs sm:text-sm font-semibold whitespace-nowrap ${tab === k ? "bg-white" : "text-white/80 hover:bg-white/10"}`}
              style={tab === k ? { color: C.primaryDark } : {}}
            >
              <Icon size={15} /> {l}
            </button>
          ))}
        </nav>
      </header>

      <main className="p-4">
        {tab === "registro" && <RegistroTab currentUser={currentUser} empresas={empresas} areas={areas} desvios={desvios} onSalvar={salvarDesvio} />}
        {tab === "historico" && <HistoricoTab currentUser={currentUser} desvios={desvios} fotos={fotos} onTratar={tratarDesvio} />}
        {tab === "dashboard" && <DashboardTab currentUser={currentUser} empresas={empresas} areas={areas} desvios={desvios} />}
        {tab === "admin" && <AdminTab empresas={empresas} areas={areas} usuarios={usuarios} desvios={desvios} onUpdate={atualizarCadastros} />}
      </main>
    </div>
  );
}
