import { useState, useEffect, useCallback } from "react";
import * as XLSX from "xlsx";
import { initializeApp } from "firebase/app";
import { getDatabase, ref, set, onValue } from "firebase/database";

// ─── FIREBASE CONFIG ──────────────────────────────────────────────────────────
const firebaseConfig = {
  apiKey: "AIzaSyDc7zrXOP063EFwZ4xhG8G-TKe56yBgDmY",
  authDomain: "residencial-recanto-social.firebaseapp.com",
  databaseURL: "https://residencial-recanto-social-default-rtdb.firebaseio.com",
  projectId: "residencial-recanto-social",
  storageBucket: "residencial-recanto-social.firebasestorage.app",
  messagingSenderId: "70874910948",
  appId: "1:70874910948:web:ee489f3e902437c0239cf1",
  measurementId: "G-C0XF9R8G61"
};
const firebaseApp = initializeApp(firebaseConfig);
const db = getDatabase(firebaseApp);

// ─── PALETA E ESTILOS GLOBAIS ────────────────────────────────────────────────
const THEME = {
  bg: "#0D1B2A",
  surface: "#112233",
  surface2: "#162840",
  border: "#1E3A5F",
  accent: "#00C896",
  accentDim: "#00C89620",
  gold: "#F5A623",
  goldDim: "#F5A62320",
  red: "#FF4757",
  redDim: "#FF475720",
  blue: "#2E86DE",
  blueDim: "#2E86DE20",
  text: "#E8F4FD",
  textMuted: "#7A9BB5",
  textDim: "#4A6B85",
};

// ─── DADOS INICIAIS DOS 134 LOTES ────────────────────────────────────────────
const LOTES_INICIAIS = [
  ...["L1","L2","L3","L4","L5","L6","L7","L8","L9","L10"].map((l,i)=>({
    id:`Q3-${l}`,quadra:"Q3",lote:l,
    area:[337.55,325,325,325,398,325,325,325,325,422.75][i],
    tipo:["Esquina","Padrão","Padrão","Padrão","Esquina","Sol Nascente","Sol Nascente","Sol Nascente","Sol Nascente","Sol Nascente"][i],
    status:"DISPONÍVEL",comprador:"",contrato:"",valor:0,dataReserva:""
  })),
  ...["L1","L2","L3","L4","L5","L6","L7","L8","L9","L10","L11","L12","L13","L14"].map((l,i)=>({
    id:`Q4-${l}`,quadra:"Q4",lote:l,
    area:[337.55,325,375,375,325,325,325,450,325,325,325,325,325,325][i],
    tipo:["Esquina","Padrão","Frente 25m","Frente 25m","Padrão","Padrão","Padrão","Esquina","Padrão","Padrão","Padrão","Padrão","Padrão","Padrão"][i],
    status:"DISPONÍVEL",comprador:"",contrato:"",valor:0,dataReserva:""
  })),
  ...Array.from({length:26},(_,i)=>({
    id:`Q5-L${i+1}`,quadra:"Q5",lote:`L${i+1}`,
    area:i<4?366.23:317,
    tipo:i<4?"Padrão":i<15?"Sol Nascente":"Padrão",
    status:"DISPONÍVEL",comprador:"",contrato:"",valor:0,dataReserva:""
  })),
  ...Array.from({length:24},(_,i)=>({
    id:`Q6-L${i+1}`,quadra:"Q6",lote:`L${i+1}`,
    area:i<4?366.23:i===5||i===22?549:i===23?366.23:317,
    tipo:i<4?"Padrão":i===4?"Sol Nascente":i===5||i===22?"Lote Duplo":i>=6&&i<=13?"Sol Nascente":i===23?"Padrão":"Padrão",
    status:"DISPONÍVEL",comprador:"",contrato:"",valor:0,dataReserva:""
  })),
  ...Array.from({length:26},(_,i)=>({
    id:`Q7-L${i+1}`,quadra:"Q7",lote:`L${i+1}`,
    area:i===0||i===25?316:278,
    tipo:i>=2&&i<=12?"Sol Nascente":"Padrão",
    status:"DISPONÍVEL",comprador:"",contrato:"",valor:0,dataReserva:""
  })),
  ...Array.from({length:12},(_,i)=>({
    id:`Q8-L${i+1}`,quadra:"Q8",lote:`L${i+1}`,
    area:i===0||i===5?343:332,
    tipo:i===0||i===5?"Esquina":"Padrão",
    status:"DISPONÍVEL",comprador:"",contrato:"",valor:0,dataReserva:""
  })),
  ...Array.from({length:12},(_,i)=>({
    id:`Q9-L${i+1}`,quadra:"Q9",lote:`L${i+1}`,
    area:i===0||i===5?343:332,
    tipo:i===0||i===5?"Esquina":"Padrão",
    status:"DISPONÍVEL",comprador:"",contrato:"",valor:0,dataReserva:""
  })),
  ...Array.from({length:8},(_,i)=>({
    id:`Q10-L${i+1}`,quadra:"Q10",lote:`L${i+1}`,
    area:i>=6?1007:332,
    tipo:i>=6?"Lote Grande":"Padrão",
    status:"DISPONÍVEL",comprador:"",contrato:"",valor:0,dataReserva:""
  })),
];

const CHECKLIST_INICIAL = [
  {id:1,fase:"FASE 1",setor:"Produto",acao:"Classificar 134 lotes por tipo",semana:"S1",prioridade:"CRÍTICA",status:"A FAZER",resp:"",data:""},
  {id:2,fase:"FASE 1",setor:"Produto",acao:"Definir preço base por m² e ágios",semana:"S1",prioridade:"CRÍTICA",status:"A FAZER",resp:"",data:""},
  {id:3,fase:"FASE 1",setor:"Produto",acao:"Aprovar tabela de preços (3 faixas)",semana:"S1-S2",prioridade:"CRÍTICA",status:"A FAZER",resp:"",data:""},
  {id:4,fase:"FASE 1",setor:"Jurídico",acao:"Revisar contrato — Decreto 66.318/2026",semana:"S1",prioridade:"CRÍTICA",status:"A FAZER",resp:"",data:""},
  {id:5,fase:"FASE 1",setor:"Jurídico",acao:"Confirmar matrículas no Cartório de Vilhena",semana:"S1",prioridade:"CRÍTICA",status:"A FAZER",resp:"",data:""},
  {id:6,fase:"FASE 1",setor:"Financeiro",acao:"Elaborar fluxo de caixa 24 meses",semana:"S1-S2",prioridade:"CRÍTICA",status:"A FAZER",resp:"",data:""},
  {id:7,fase:"FASE 1",setor:"Comercial",acao:"Credenciar mínimo 5 corretores (CRECI)",semana:"S1-S2",prioridade:"ALTA",status:"A FAZER",resp:"",data:""},
  {id:8,fase:"FASE 1",setor:"Comercial",acao:"Montar kit do corretor",semana:"S2",prioridade:"ALTA",status:"A FAZER",resp:"",data:""},
  {id:9,fase:"FASE 1",setor:"Marketing",acao:"Criar identidade visual do lançamento",semana:"S1-S2",prioridade:"ALTA",status:"A FAZER",resp:"",data:""},
  {id:10,fase:"FASE 1",setor:"Infraestrutura",acao:"Definir cronograma físico de obras",semana:"S2",prioridade:"CRÍTICA",status:"A FAZER",resp:"",data:""},
  {id:11,fase:"FASE 2",setor:"Comercial",acao:"Criar simulador de parcelas (60x, 120x, 180x)",semana:"S3",prioridade:"CRÍTICA",status:"A FAZER",resp:"",data:""},
  {id:12,fase:"FASE 2",setor:"Comercial",acao:"Definir política de sinal mínimo (5%)",semana:"S3",prioridade:"CRÍTICA",status:"A FAZER",resp:"",data:""},
  {id:13,fase:"FASE 2",setor:"Marketing",acao:"Produzir vídeo de lançamento 60-90 seg",semana:"S3",prioridade:"ALTA",status:"A FAZER",resp:"",data:""},
  {id:14,fase:"FASE 2",setor:"Marketing",acao:"Criar 5 peças para redes sociais",semana:"S3-S4",prioridade:"ALTA",status:"A FAZER",resp:"",data:""},
  {id:15,fase:"FASE 2",setor:"Marketing",acao:"Lançar landing page / WhatsApp Business",semana:"S3-S4",prioridade:"ALTA",status:"A FAZER",resp:"",data:""},
  {id:16,fase:"FASE 2",setor:"Comercial",acao:"Treinamento de corretores",semana:"S3",prioridade:"CRÍTICA",status:"A FAZER",resp:"",data:""},
  {id:17,fase:"FASE 2",setor:"Comercial",acao:"Configurar CRM com funil de leads",semana:"S3",prioridade:"ALTA",status:"A FAZER",resp:"",data:""},
  {id:18,fase:"FASE 2",setor:"Mercado",acao:"Mapear concorrentes em Vilhena-RO",semana:"S3",prioridade:"ALTA",status:"A FAZER",resp:"",data:""},
  {id:19,fase:"FASE 2",setor:"Jurídico",acao:"Imprimir contratos pré-numerados",semana:"S4",prioridade:"ALTA",status:"A FAZER",resp:"",data:""},
  {id:20,fase:"FASE 2",setor:"Financeiro",acao:"Abrir conta bancária SPE",semana:"S3",prioridade:"CRÍTICA",status:"A FAZER",resp:"",data:""},
  {id:21,fase:"FASE 3",setor:"Marketing",acao:"Realizar evento de lançamento presencial",semana:"S5",prioridade:"CRÍTICA",status:"A FAZER",resp:"",data:""},
  {id:22,fase:"FASE 3",setor:"Marketing",acao:"Ativar campanha Google Ads + Meta Ads",semana:"S5",prioridade:"ALTA",status:"A FAZER",resp:"",data:""},
  {id:23,fase:"FASE 3",setor:"Comercial",acao:"Aplicar desconto pré-lançamento (–10%)",semana:"S5-S7",prioridade:"CRÍTICA",status:"A FAZER",resp:"",data:""},
  {id:24,fase:"FASE 3",setor:"Produto",acao:"Abordar construtoras para Q10 L7 e L8",semana:"S5",prioridade:"ALTA",status:"A FAZER",resp:"",data:""},
  {id:25,fase:"FASE 3",setor:"Cobrança",acao:"Implantar régua de cobrança",semana:"S5",prioridade:"CRÍTICA",status:"A FAZER",resp:"",data:""},
  {id:26,fase:"FASE 3",setor:"Comercial",acao:"Reunião semanal de pipeline (S5, S6, S7)",semana:"S5-S7",prioridade:"ALTA",status:"A FAZER",resp:"",data:""},
  {id:27,fase:"FASE 3",setor:"Marketing",acao:"Publicar 3x/semana nas redes sociais",semana:"S5-S8",prioridade:"ALTA",status:"A FAZER",resp:"",data:""},
  {id:28,fase:"FASE 3",setor:"Infraestrutura",acao:"Contratar topografia — demarcação dos lotes",semana:"S6",prioridade:"ALTA",status:"A FAZER",resp:"",data:""},
  {id:29,fase:"FASE 3",setor:"Jurídico",acao:"Revisar primeiros contratos assinados",semana:"S5-S7",prioridade:"CRÍTICA",status:"A FAZER",resp:"",data:""},
  {id:30,fase:"FASE 3",setor:"Financeiro",acao:"Emitir relatório parcial de VGV + caixa",semana:"S7",prioridade:"CRÍTICA",status:"A FAZER",resp:"",data:""},
  {id:31,fase:"FASE 4",setor:"Governança",acao:"Balanço geral do lançamento (60 dias)",semana:"S8",prioridade:"CRÍTICA",status:"A FAZER",resp:"",data:""},
  {id:32,fase:"FASE 4",setor:"Produto",acao:"Encerrar tabela pré-lançamento",semana:"S8",prioridade:"ALTA",status:"A FAZER",resp:"",data:""},
  {id:33,fase:"FASE 4",setor:"Cobrança",acao:"Emitir 1º lote de carnês/boletos",semana:"S8",prioridade:"CRÍTICA",status:"A FAZER",resp:"",data:""},
  {id:34,fase:"FASE 4",setor:"Comercial",acao:"Avaliar desempenho dos corretores",semana:"S8",prioridade:"ALTA",status:"A FAZER",resp:"",data:""},
  {id:35,fase:"FASE 4",setor:"Infraestrutura",acao:"Iniciar terraplanagem — sinal visível ao comprador",semana:"S8",prioridade:"CRÍTICA",status:"A FAZER",resp:"",data:""},
];

const OBRA_INICIAL = [
  {id:1,etapa:"Contratação de empresa de terraplanagem",inicioPrev:"",fimPrev:"",fimReal:"",pct:0,status:"A FAZER",resp:"Engenheiro",obs:""},
  {id:2,etapa:"Demarcação topográfica — todos os lotes",inicioPrev:"",fimPrev:"",fimReal:"",pct:0,status:"A FAZER",resp:"Engenheiro",obs:""},
  {id:3,etapa:"Terraplanagem e nivelamento",inicioPrev:"",fimPrev:"",fimReal:"",pct:0,status:"A FAZER",resp:"Engenheiro",obs:""},
  {id:4,etapa:"Abertura das ruas (eixo e caixas)",inicioPrev:"",fimPrev:"",fimReal:"",pct:0,status:"A FAZER",resp:"Engenheiro",obs:""},
  {id:5,etapa:"Tubulação de drenagem pluvial",inicioPrev:"",fimPrev:"",fimReal:"",pct:0,status:"A FAZER",resp:"Engenheiro",obs:""},
  {id:6,etapa:"Rede de esgoto (coletor principal)",inicioPrev:"",fimPrev:"",fimReal:"",pct:0,status:"A FAZER",resp:"Engenheiro",obs:""},
  {id:7,etapa:"Construção da ETE",inicioPrev:"",fimPrev:"",fimReal:"",pct:0,status:"A FAZER",resp:"Engenheiro",obs:""},
  {id:8,etapa:"Rede de água potável",inicioPrev:"",fimPrev:"",fimReal:"",pct:0,status:"A FAZER",resp:"Engenheiro",obs:""},
  {id:9,etapa:"Rede elétrica e iluminação pública",inicioPrev:"",fimPrev:"",fimReal:"",pct:0,status:"A FAZER",resp:"Engenheiro",obs:""},
  {id:10,etapa:"Pavimentação com meio-fio",inicioPrev:"",fimPrev:"",fimReal:"",pct:0,status:"A FAZER",resp:"Engenheiro",obs:""},
  {id:11,etapa:"Sinalização viária e nomenclatura",inicioPrev:"",fimPrev:"",fimReal:"",pct:0,status:"A FAZER",resp:"Engenheiro",obs:""},
  {id:12,etapa:"Entrega dos lotes — vistoria e demarcação",inicioPrev:"",fimPrev:"",fimReal:"",pct:0,status:"A FAZER",resp:"Engenheiro",obs:""},
];

// ─── UTILS ───────────────────────────────────────────────────────────────────
const fmt = (n) => n?.toLocaleString("pt-BR", {style:"currency",currency:"BRL",minimumFractionDigits:0}) ?? "R$ 0";
const pct = (a,b) => b > 0 ? Math.round((a/b)*100) : 0;

function calcPreco(area, tipo) {
  const base = 430;
  const agios = {Esquina:1.12,"Sol Nascente":1.06,"Lote Duplo":1.15,"Lote Grande":1.20,"Frente 25m":1.08,"Padrão":1.0};
  return Math.round(area * base * (agios[tipo]||1) / 1000) * 1000;
}

const STATUS_CORES = {
  "A FAZER":      {bg:"#F5A62318",border:"#F5A623",text:"#F5A623"},
  "AGENDADO":     {bg:"#A78BFA18",border:"#A78BFA",text:"#A78BFA"},
  "EM ANDAMENTO": {bg:"#2E86DE18",border:"#2E86DE",text:"#2E86DE"},
  "CONCLUÍDO":    {bg:"#00C89618",border:"#00C896",text:"#00C896"},
  "BLOQUEADO":    {bg:"#FF475718",border:"#FF4757",text:"#FF4757"},
};

const LOTE_CORES = {
  "DISPONÍVEL": "#00C896",
  "RESERVADO": "#F5A623",
  "VENDIDO": "#FF4757",
  "BLOQUEADO": "#7A9BB5",
};

const PRIOR_CORES = {
  "CRÍTICA": "#FF4757",
  "ALTA": "#F5A623",
  "MÉDIA": "#00C896",
};

// ─── COMPONENTES BASE ────────────────────────────────────────────────────────
function Badge({children, color="#00C896"}) {
  return (
    <span style={{
      display:"inline-block",padding:"2px 8px",borderRadius:4,
      fontSize:10,fontWeight:700,letterSpacing:1,
      background:`${color}20`,color,border:`1px solid ${color}40`
    }}>{children}</span>
  );
}

function KpiCard({label, value, sub, color=THEME.accent, icon}) {
  return (
    <div style={{
      background:THEME.surface,border:`1px solid ${THEME.border}`,
      borderRadius:10,padding:"16px 20px",
      borderLeft:`3px solid ${color}`,flex:1,minWidth:140
    }}>
      <div style={{fontSize:11,color:THEME.textMuted,letterSpacing:1,marginBottom:4}}>{icon} {label}</div>
      <div style={{fontSize:26,fontWeight:800,color,fontFamily:"monospace"}}>{value}</div>
      {sub && <div style={{fontSize:10,color:THEME.textDim,marginTop:2}}>{sub}</div>}
    </div>
  );
}

function Modal({title, onClose, children}) {
  return (
    <div style={{
      position:"fixed",inset:0,background:"#00000090",zIndex:1000,
      display:"flex",alignItems:"center",justifyContent:"center",padding:16
    }} onClick={e=>{if(e.target===e.currentTarget)onClose()}}>
      <div style={{
        background:THEME.surface2,border:`1px solid ${THEME.border}`,
        borderRadius:12,width:"100%",maxWidth:500,maxHeight:"85vh",overflow:"auto"
      }}>
        <div style={{
          display:"flex",justifyContent:"space-between",alignItems:"center",
          padding:"16px 20px",borderBottom:`1px solid ${THEME.border}`
        }}>
          <span style={{fontWeight:700,color:THEME.text,fontSize:14}}>{title}</span>
          <button onClick={onClose} style={{
            background:"none",border:"none",color:THEME.textMuted,
            fontSize:20,cursor:"pointer",lineHeight:1
          }}>×</button>
        </div>
        <div style={{padding:20}}>{children}</div>
      </div>
    </div>
  );
}

function Input({label, value, onChange, type="text", options=null, placeholder=""}) {
  return (
    <div style={{marginBottom:12}}>
      <label style={{display:"block",fontSize:11,color:THEME.textMuted,marginBottom:4,letterSpacing:1}}>{label}</label>
      {options ? (
        <select value={value} onChange={e=>onChange(e.target.value)} style={{
          width:"100%",padding:"8px 10px",background:THEME.surface,
          border:`1px solid ${THEME.border}`,borderRadius:6,color:THEME.text,fontSize:13
        }}>
          {options.map(o=><option key={o}>{o}</option>)}
        </select>
      ) : (
        <input type={type} value={value} onChange={e=>onChange(e.target.value)}
          placeholder={placeholder} style={{
            width:"100%",padding:"8px 10px",background:THEME.surface,
            border:`1px solid ${THEME.border}`,borderRadius:6,color:THEME.text,
            fontSize:13,boxSizing:"border-box"
          }}/>
      )}
    </div>
  );
}

function Btn({children, onClick, color=THEME.accent, outline=false, small=false}) {
  return (
    <button onClick={onClick} style={{
      padding: small ? "5px 12px" : "8px 18px",
      background: outline ? "transparent" : color,
      color: outline ? color : "#000",
      border:`1px solid ${color}`,borderRadius:6,
      fontWeight:700,fontSize: small ? 11 : 12,cursor:"pointer",
      letterSpacing:0.5
    }}>{children}</button>
  );
}

// ─── APP PRINCIPAL ────────────────────────────────────────────────────────────
export default function App() {
  const [aba, setAba] = useState("painel");
  const [lotes, setLotes] = useState(LOTES_INICIAIS);
  const [checklist, setChecklist] = useState(CHECKLIST_INICIAL);
  const [contratos, setContratos] = useState([]);
  const [financeiro, setFinanceiro] = useState([]);
  const [obra, setObra] = useState(OBRA_INICIAL);
  const [leads, setLeads] = useState([]);
  const [loading, setLoading] = useState(true);
  const [lastSync, setLastSync] = useState(null);
  const [saveStatus, setSaveStatus] = useState("idle"); // idle | saving | saved

  // ── Carregar e sincronizar dados do Firebase ────────────────────────────
  useEffect(() => {
    const keys = ["bim_lotes","bim_checklist","bim_contratos","bim_financeiro","bim_obra","bim_leads"];
    const setters = [setLotes,setChecklist,setContratos,setFinanceiro,setObra,setLeads];
    const defaults = [LOTES_INICIAIS,CHECKLIST_INICIAL,[],[],OBRA_INICIAL,[]];
    let loadCount = 0;
    const unsubs = keys.map((key, i) => {
      const dbRef = ref(db, key);
      return onValue(dbRef, (snapshot) => {
        const val = snapshot.val();
        if (val !== null && val !== undefined) {
          const arr = Array.isArray(val) ? val : Object.values(val);
          setters[i](arr);
        } else {
          setters[i](defaults[i]);
        }
        loadCount++;
        if (loadCount >= keys.length) {
          setLoading(false);
          setLastSync(new Date());
        }
      }, (err) => {
        console.error("Firebase error:", err);
        setters[i](defaults[i]);
        loadCount++;
        if (loadCount >= keys.length) setLoading(false);
      });
    });
    return () => unsubs.forEach(u => u && u());
  }, []);

  // ── Salvar no Firebase ─────────────────────────────────────────────────
  const save = useCallback(async (key, data) => {
    setSaveStatus("saving");
    try {
      await set(ref(db, key), data);
      setLastSync(new Date());
      setSaveStatus("saved");
      setTimeout(()=>setSaveStatus("idle"), 2000);
    } catch(e) {
      console.error("Save error:", e);
      setSaveStatus("idle");
    }
  }, []);

  const updateLotes = (d) => { setLotes(d); save("bim_lotes", d); };
  const updateChecklist = (d) => { setChecklist(d); save("bim_checklist", d); };
  const updateContratos = (d) => { setContratos(d); save("bim_contratos", d); };
  const updateFinanceiro = (d) => { setFinanceiro(d); save("bim_financeiro", d); };
  const updateObra = (d) => { setObra(d); save("bim_obra", d); };
  const updateLeads = (d) => { setLeads(d); save("bim_leads", d); };

  // ── Exportar Excel completo ─────────────────────────────────────────────
  const exportExcel = () => {
    const wb = XLSX.utils.book_new();

    // ABA 1 — ESTOQUE
    const estoqueData = [
      ["QUADRA","LOTE","ÁREA (m²)","TIPO","STATUS","COMPRADOR","CONTRATO","VALOR (R$)","DATA RESERVA"],
      ...lotes.map(l=>[l.quadra,l.lote,l.area,l.tipo,l.status,l.comprador||"",l.contrato||"",+l.valor||0,l.dataReserva||""])
    ];
    const wsEstoque = XLSX.utils.aoa_to_sheet(estoqueData);
    wsEstoque["!cols"] = [{wch:8},{wch:6},{wch:10},{wch:14},{wch:12},{wch:24},{wch:14},{wch:14},{wch:14}];
    XLSX.utils.book_append_sheet(wb, wsEstoque, "ESTOQUE");

    // ABA 2 — CONTRATOS
    const contratosData = [
      ["Nº CONTRATO","LOTE","COMPRADOR","CPF/CNPJ","CORRETOR","VALOR TOTAL (R$)","SINAL (R$)","PARCELAS","PARCELA (R$)","STATUS PGTO","DATA","OBSERVAÇÃO"],
      ...contratos.map(c=>[
        c.num||"",c.quadraLote||"",c.comprador||"",c.cpf||"",c.corretor||"",
        +c.valor||0,+c.sinal||0,+c.parcelas||0,
        c.parcelas>0?(+c.valor-(+c.sinal||0))/(+c.parcelas):0,
        c.statusPgto||"",c.data||"",c.obs||""
      ])
    ];
    const wsContratos = XLSX.utils.aoa_to_sheet(contratosData);
    wsContratos["!cols"] = [{wch:14},{wch:10},{wch:24},{wch:16},{wch:18},{wch:16},{wch:14},{wch:10},{wch:14},{wch:14},{wch:12},{wch:20}];
    XLSX.utils.book_append_sheet(wb, wsContratos, "CONTRATOS");

    // ABA 3 — CRM LEADS
    const leadsData = [
      ["NOME","TELEFONE","E-MAIL","ORIGEM","LOTE INTERESSE","TEMPERATURA","ETAPA","CORRETOR","DATA CADASTRO","OBSERVAÇÃO"],
      ...leads.map(l=>[
        l.nome||"",l.telefone||"",l.email||"",l.origem||"",
        l.loteInteresse||"",l.temperatura||"",l.etapa||"",
        l.corretor||"",l.dataCadastro||"",l.obs||""
      ])
    ];
    const wsLeads = XLSX.utils.aoa_to_sheet(leadsData);
    wsLeads["!cols"] = [{wch:24},{wch:16},{wch:24},{wch:14},{wch:14},{wch:12},{wch:18},{wch:18},{wch:14},{wch:30}];
    XLSX.utils.book_append_sheet(wb, wsLeads, "CRM - LEADS");

    // ABA 4 — FINANCEIRO
    const finData = [
      ["DATA","DESCRIÇÃO","TIPO","CATEGORIA","VALOR (R$)","OBSERVAÇÃO"],
      ...financeiro.map(f=>[f.data||"",f.descricao||"",f.tipo||"",f.categoria||"",+f.valor||0,f.obs||""])
    ];
    const wsFinanceiro = XLSX.utils.aoa_to_sheet(finData);
    wsFinanceiro["!cols"] = [{wch:12},{wch:32},{wch:10},{wch:14},{wch:14},{wch:24}];
    XLSX.utils.book_append_sheet(wb, wsFinanceiro, "FINANCEIRO");

    // ABA 5 — CHECKLIST
    const checkData = [
      ["#","FASE","SETOR","AÇÃO","SEMANA","PRIORIDADE","STATUS","RESPONSÁVEL","DATA CONCLUSÃO"],
      ...checklist.map(c=>[c.id,c.fase,c.setor,c.acao,c.semana,c.prioridade,c.status,c.resp||"",c.data||""])
    ];
    const wsCheck = XLSX.utils.aoa_to_sheet(checkData);
    wsCheck["!cols"] = [{wch:4},{wch:10},{wch:16},{wch:40},{wch:8},{wch:10},{wch:16},{wch:20},{wch:14}];
    XLSX.utils.book_append_sheet(wb, wsCheck, "CHECKLIST");

    // ABA 6 — OBRA
    const obraData = [
      ["#","ETAPA","INÍCIO PREV.","FIM PREV.","FIM REAL","% CONCLUÍDO","STATUS","RESPONSÁVEL","OBSERVAÇÃO"],
      ...obra.map(o=>[o.id,o.etapa,o.inicioPrev||"",o.fimPrev||"",o.fimReal||"",o.pct/100,o.status,o.resp||"",o.obs||""])
    ];
    const wsObra = XLSX.utils.aoa_to_sheet(obraData);
    wsObra["!cols"] = [{wch:4},{wch:36},{wch:12},{wch:12},{wch:12},{wch:12},{wch:14},{wch:16},{wch:24}];
    XLSX.utils.book_append_sheet(wb, wsObra, "OBRA");

    // ABA 7 — PAINEL RESUMO
    const vendidos = lotes.filter(l=>l.status==="VENDIDO").length;
    const disponiveis = lotes.filter(l=>l.status==="DISPONÍVEL").length;
    const reservados = lotes.filter(l=>l.status==="RESERVADO").length;
    const vgv = contratos.reduce((s,c)=>s+(+c.valor||0),0);
    const sinais = contratos.reduce((s,c)=>s+(+c.sinal||0),0);
    const entradas = financeiro.filter(f=>f.tipo==="ENTRADA").reduce((s,f)=>s+(+f.valor||0),0);
    const saidas = financeiro.filter(f=>f.tipo==="SAÍDA").reduce((s,f)=>s+(+f.valor||0),0);
    const exportDate = new Date().toLocaleString("pt-BR");

    const painelData = [
      ["PAINEL RESUMO — RESIDENCIAL RECANTO SOCIAL",""],
      [`Exportado em: ${exportDate}`,""],
      ["",""],
      ["INDICADOR","VALOR"],
      ["Lotes disponíveis", disponiveis],
      ["Lotes reservados", reservados],
      ["Lotes vendidos", vendidos],
      ["Total lotes", 134],
      ["% vendido + reservado", `${Math.round(((vendidos+reservados)/134)*100)}%`],
      ["",""],
      ["VGV comprometido (R$)", vgv],
      ["Sinais recebidos (R$)", sinais],
      ["Total entradas (R$)", entradas],
      ["Total saídas (R$)", saidas],
      ["Saldo de caixa (R$)", entradas-saidas],
      ["",""],
      ["Total de leads", leads.length],
      ["Leads quentes", leads.filter(l=>l.temperatura==="🔥 Quente").length],
      ["Leads convertidos", leads.filter(l=>l.etapa==="CONVERTIDO").length],
      ["",""],
      ["Checklist concluído", checklist.filter(c=>c.status==="CONCLUÍDO").length],
      ["Checklist total", checklist.length],
      ["Itens críticos pendentes", checklist.filter(c=>c.prioridade==="CRÍTICA"&&(c.status==="A FAZER"||c.status==="AGENDADO")).length],
      ["",""],
      ["Marcos de obra concluídos", obra.filter(o=>o.status==="CONCLUÍDO").length],
      ["Marcos de obra total", obra.length],
    ];
    const wsPainel = XLSX.utils.aoa_to_sheet(painelData);
    wsPainel["!cols"] = [{wch:32},{wch:20}];
    XLSX.utils.book_append_sheet(wb, wsPainel, "📊 PAINEL RESUMO");

    // Download
    const date = new Date().toLocaleDateString("pt-BR").replace(/\//g,"-");
    XLSX.writeFile(wb, `BIM_RecantoSocial_${date}.xlsx`);
  };



  // ── KPIs calculados ─────────────────────────────────────────────────────
  const kpi = {
    disponiveis: lotes.filter(l=>l.status==="DISPONÍVEL").length,
    reservados: lotes.filter(l=>l.status==="RESERVADO").length,
    vendidos: lotes.filter(l=>l.status==="VENDIDO").length,
    vgv: contratos.reduce((s,c)=>s+(+c.valor||0), 0),
    sinais: contratos.reduce((s,c)=>s+(+c.sinal||0), 0),
    inadimplentes: contratos.filter(c=>c.statusPgto==="INADIMPLENTE").length,
    checkConcluidos: checklist.filter(c=>c.status==="CONCLUÍDO").length,
    checkCriticosPendentes: checklist.filter(c=>c.prioridade==="CRÍTICA"&&(c.status==="A FAZER"||c.status==="AGENDADO")).length,
    obraConcluidos: obra.filter(o=>o.status==="CONCLUÍDO").length,
    entradas: financeiro.filter(f=>f.tipo==="ENTRADA").reduce((s,f)=>s+(+f.valor||0),0),
    saidas: financeiro.filter(f=>f.tipo==="SAÍDA").reduce((s,f)=>s+(+f.valor||0),0),
    leadsTotal: leads.length,
    leadsQuentes: leads.filter(l=>l.temperatura==="🔥 Quente").length,
    leadsConvertidos: leads.filter(l=>l.etapa==="CONVERTIDO").length,
  };

  const ABAS = [
    {id:"painel",label:"📊 Painel"},
    {id:"crm",label:"👥 CRM / Leads"},
    {id:"estoque",label:"🏗️ Estoque"},
    {id:"checklist",label:"✅ Checklist"},
    {id:"contratos",label:"📋 Contratos"},
    {id:"financeiro",label:"💰 Financeiro"},
    {id:"obra",label:"🔨 Obra"},
  ];

  if (loading) return (
    <div style={{
      minHeight:"100vh",background:THEME.bg,display:"flex",
      alignItems:"center",justifyContent:"center",flexDirection:"column",gap:16
    }}>
      <div style={{
        width:48,height:48,border:`3px solid ${THEME.border}`,
        borderTop:`3px solid ${THEME.accent}`,borderRadius:"50%",
        animation:"spin 0.8s linear infinite"
      }}/>
      <style>{`@keyframes spin{to{transform:rotate(360deg)}}`}</style>
      <div style={{color:THEME.textMuted,fontSize:13}}>Carregando dados do projeto...</div>
    </div>
  );

  return (
    <div style={{
      minHeight:"100vh",background:THEME.bg,color:THEME.text,
      fontFamily:"'DM Sans', 'Segoe UI', sans-serif",fontSize:13
    }}>
      <style>{`
        * { box-sizing: border-box; margin: 0; padding: 0; }
        ::-webkit-scrollbar { width: 4px; height: 4px; }
        ::-webkit-scrollbar-track { background: ${THEME.bg}; }
        ::-webkit-scrollbar-thumb { background: ${THEME.border}; border-radius: 2px; }
        input, select { outline: none; }
        input:focus, select:focus { border-color: ${THEME.accent} !important; }
        @import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;700;800&display=swap');
      `}</style>

      {/* HEADER */}
      <div style={{
        background:THEME.surface,borderBottom:`1px solid ${THEME.border}`,
        padding:"12px 20px",display:"flex",alignItems:"center",
        justifyContent:"space-between",position:"sticky",top:0,zIndex:100
      }}>
        <div style={{display:"flex",alignItems:"center",gap:12}}>
          <div style={{
            width:36,height:36,borderRadius:8,
            background:`linear-gradient(135deg,${THEME.accent},#007A5E)`,
            display:"flex",alignItems:"center",justifyContent:"center",
            fontSize:18,fontWeight:800,color:"#000"
          }}>R</div>
          <div>
            <div style={{fontWeight:800,fontSize:14,letterSpacing:0.5}}>RECANTO SOCIAL</div>
            <div style={{fontSize:10,color:THEME.textMuted,letterSpacing:1}}>BIM DO LOTEAMENTO · VILHENA-RO</div>
          </div>
        </div>
        <div style={{display:"flex",alignItems:"center",gap:8}}>
          {saveStatus==="saving" && <span style={{fontSize:10,color:THEME.gold}}>⏳ Salvando...</span>}
          {saveStatus==="saved" && <span style={{fontSize:10,color:THEME.accent}}>✓ Salvo</span>}
          {lastSync && saveStatus==="idle" && (
            <span style={{fontSize:10,color:THEME.textDim}}>
              Sync {lastSync.toLocaleTimeString("pt-BR",{hour:"2-digit",minute:"2-digit"})}
            </span>
          )}
          <button onClick={exportExcel} style={{
            padding:"6px 14px",background:"transparent",
            border:`1px solid ${THEME.accent}`,borderRadius:6,
            color:THEME.accent,fontWeight:700,fontSize:11,
            cursor:"pointer",letterSpacing:0.5,display:"flex",
            alignItems:"center",gap:5
          }}>⬇ Exportar Excel</button>
        </div>
      </div>

      {/* NAV */}
      <div style={{
        background:THEME.surface,borderBottom:`1px solid ${THEME.border}`,
        display:"flex",overflowX:"auto",padding:"0 16px"
      }}>
        {ABAS.map(a=>(
          <button key={a.id} onClick={()=>setAba(a.id)} style={{
            padding:"12px 16px",background:"none",border:"none",
            color: aba===a.id ? THEME.accent : THEME.textMuted,
            fontWeight: aba===a.id ? 700 : 400,
            fontSize:12,cursor:"pointer",whiteSpace:"nowrap",
            borderBottom: aba===a.id ? `2px solid ${THEME.accent}` : "2px solid transparent",
            transition:"all 0.15s"
          }}>{a.label}</button>
        ))}
      </div>

      {/* CONTEÚDO */}
      <div style={{padding:20,maxWidth:1200,margin:"0 auto"}}>
        {aba==="painel" && <PainelCentral kpi={kpi} checklist={checklist} lotes={lotes}/>}
        {aba==="crm" && <CRM leads={leads} setLeads={updateLeads} lotes={lotes}/>}
        {aba==="estoque" && <Estoque lotes={lotes} setLotes={updateLotes}/>}
        {aba==="checklist" && <Checklist checklist={checklist} setChecklist={updateChecklist}/>}
        {aba==="contratos" && <Contratos contratos={contratos} setContratos={updateContratos} lotes={lotes} setLotes={updateLotes}/>}
        {aba==="financeiro" && <Financeiro financeiro={financeiro} setFinanceiro={updateFinanceiro} kpi={kpi}/>}
        {aba==="obra" && <Obra obra={obra} setObra={updateObra}/>}
      </div>
    </div>
  );
}

// ═══════════════════════════════════════════════════════════════
// PAINEL CENTRAL
// ═══════════════════════════════════════════════════════════════
function PainelCentral({kpi, checklist, lotes}) {
  const metaContratos = 40;
  const metaVGV = 5600000;
  const pctVendidos = pct(kpi.vendidos, metaContratos);
  const pctVGV = pct(kpi.vgv, metaVGV);

  const semaforo = (v) => v>=100?"🟢":v>=70?"🟡":"🔴";

  return (
    <div>
      <div style={{marginBottom:20}}>
        <div style={{fontSize:18,fontWeight:800,marginBottom:4}}>📊 Painel Central</div>
        <div style={{fontSize:11,color:THEME.textMuted}}>Atualizado automaticamente — 134 lotes comercializáveis · Pré-lançamento</div>
      </div>

      {/* KPIs principais */}
      <div style={{display:"flex",flexWrap:"wrap",gap:12,marginBottom:20}}>
        <KpiCard label="VENDIDOS" value={kpi.vendidos} sub={`Meta: ${metaContratos} | ${semaforo(pctVendidos)} ${pctVendidos}%`} color={THEME.accent}/>
        <KpiCard label="DISPONÍVEIS" value={kpi.disponiveis} sub={`de 134 lotes`} color={THEME.blue}/>
        <KpiCard label="RESERVADOS" value={kpi.reservados} sub="aguardando contrato" color={THEME.gold}/>
        <KpiCard label="VGV (R$)" value={fmt(kpi.vgv)} sub={`${semaforo(pctVGV)} ${pctVGV}% da meta`} color="#A78BFA"/>
      </div>

      <div style={{display:"flex",flexWrap:"wrap",gap:12,marginBottom:20}}>
        <KpiCard label="LEADS TOTAL" value={kpi.leadsTotal} sub={`${kpi.leadsQuentes} quentes · ${kpi.leadsConvertidos} convertidos`} color="#A78BFA"/>
        <KpiCard label="SINAIS RECEBIDOS" value={fmt(kpi.sinais)} sub="entradas confirmadas" color={THEME.accent}/>
        <KpiCard label="SALDO DE CAIXA" value={fmt(kpi.entradas-kpi.saidas)} sub={`E: ${fmt(kpi.entradas)} / S: ${fmt(kpi.saidas)}`} color={kpi.entradas>=kpi.saidas?THEME.accent:THEME.red}/>
        <KpiCard label="CHECKLIST" value={`${kpi.checkConcluidos}/35`} sub={`${kpi.checkCriticosPendentes} críticos pendentes`} color={kpi.checkCriticosPendentes>0?THEME.red:THEME.accent}/>
        <KpiCard label="OBRA" value={`${kpi.obraConcluidos}/12`} sub="marcos concluídos" color={THEME.gold}/>
      </div>

      {/* Estoque por quadra */}
      <div style={{
        background:THEME.surface,border:`1px solid ${THEME.border}`,
        borderRadius:10,padding:16,marginBottom:16
      }}>
        <div style={{fontWeight:700,marginBottom:12,fontSize:13}}>🏗️ Estoque por Quadra</div>
        <div style={{display:"flex",flexWrap:"wrap",gap:8}}>
          {["Q3","Q4","Q5","Q6","Q7","Q8","Q9","Q10"].map(q=>{
            const tot = lotes.filter(l=>l.quadra===q).length;
            const vend = lotes.filter(l=>l.quadra===q&&l.status==="VENDIDO").length;
            const res = lotes.filter(l=>l.quadra===q&&l.status==="RESERVADO").length;
            const disp = tot-vend-res;
            const pctV = pct(vend+res, tot);
            return (
              <div key={q} style={{
                background:THEME.surface2,border:`1px solid ${THEME.border}`,
                borderRadius:8,padding:"10px 14px",minWidth:100,flex:1
              }}>
                <div style={{fontWeight:800,fontSize:12,color:THEME.text,marginBottom:6}}>{q}</div>
                <div style={{
                  height:4,background:THEME.border,borderRadius:2,marginBottom:6
                }}>
                  <div style={{
                    height:"100%",borderRadius:2,
                    width:`${pctV}%`,
                    background:`linear-gradient(90deg,${THEME.accent},${THEME.gold})`
                  }}/>
                </div>
                <div style={{fontSize:10,color:THEME.textMuted}}>
                  <span style={{color:THEME.accent}}>{disp}</span> disp · 
                  <span style={{color:THEME.gold}}> {res}</span> res · 
                  <span style={{color:THEME.red}}> {vend}</span> vend
                </div>
              </div>
            );
          })}
        </div>
      </div>

      {/* Próximas ações críticas */}
      <div style={{
        background:THEME.surface,border:`1px solid ${THEME.border}`,
        borderRadius:10,padding:16
      }}>
        <div style={{fontWeight:700,marginBottom:12,fontSize:13}}>🚨 Ações Críticas Pendentes</div>
        {checklist.filter(c=>c.prioridade==="CRÍTICA"&&(c.status==="A FAZER"||c.status==="AGENDADO")).slice(0,5).map(c=>(
          <div key={c.id} style={{
            display:"flex",alignItems:"center",gap:10,
            padding:"8px 0",borderBottom:`1px solid ${THEME.border}`
          }}>
            <div style={{
              width:6,height:6,borderRadius:"50%",
              background:THEME.red,flexShrink:0
            }}/>
            <div style={{flex:1,fontSize:12,color:THEME.text}}>{c.acao}</div>
            <Badge color={THEME.gold}>{c.semana}</Badge>
            <Badge color={THEME.textDim}>{c.setor}</Badge>
          </div>
        ))}
        {checklist.filter(c=>c.prioridade==="CRÍTICA"&&(c.status==="A FAZER"||c.status==="AGENDADO")).length===0&&(
          <div style={{color:THEME.accent,fontSize:12}}>✓ Nenhuma ação crítica pendente!</div>
        )}
      </div>
    </div>
  );
}

// ═══════════════════════════════════════════════════════════════
// ESTOQUE
// ═══════════════════════════════════════════════════════════════
function Estoque({lotes, setLotes}) {
  const [filtroQuadra, setFiltroQuadra] = useState("TODAS");
  const [filtroStatus, setFiltroStatus] = useState("TODOS");
  const [loteEdit, setLoteEdit] = useState(null);

  const quadras = ["TODAS","Q3","Q4","Q5","Q6","Q7","Q8","Q9","Q10"];
  const statuses = ["TODOS","DISPONÍVEL","RESERVADO","VENDIDO","BLOQUEADO"];

  const loteFiltrado = lotes.filter(l=>
    (filtroQuadra==="TODAS"||l.quadra===filtroQuadra) &&
    (filtroStatus==="TODOS"||l.status===filtroStatus)
  );

  const salvarLote = (loteAtualizado) => {
    setLotes(lotes.map(l=>l.id===loteAtualizado.id?loteAtualizado:l));
    setLoteEdit(null);
  };

  return (
    <div>
      <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",marginBottom:16,flexWrap:"wrap",gap:8}}>
        <div>
          <div style={{fontSize:18,fontWeight:800,marginBottom:2}}>🏗️ Estoque de Lotes</div>
          <div style={{fontSize:11,color:THEME.textMuted}}>134 lotes · Clique em um lote para editar</div>
        </div>
        <div style={{display:"flex",gap:8,flexWrap:"wrap"}}>
          {statuses.map(s=>(
            <button key={s} onClick={()=>setFiltroStatus(s)} style={{
              padding:"5px 12px",borderRadius:6,border:`1px solid ${filtroStatus===s?LOTE_CORES[s]||THEME.accent:THEME.border}`,
              background: filtroStatus===s?(LOTE_CORES[s]||THEME.accent)+"20":"transparent",
              color:filtroStatus===s?(LOTE_CORES[s]||THEME.accent):THEME.textMuted,
              fontSize:10,fontWeight:700,cursor:"pointer",letterSpacing:0.5
            }}>{s}</button>
          ))}
        </div>
      </div>

      {/* Filtro quadras */}
      <div style={{display:"flex",gap:6,marginBottom:14,flexWrap:"wrap"}}>
        {quadras.map(q=>(
          <button key={q} onClick={()=>setFiltroQuadra(q)} style={{
            padding:"4px 10px",borderRadius:6,
            border:`1px solid ${filtroQuadra===q?THEME.accent:THEME.border}`,
            background: filtroQuadra===q?THEME.accentDim:"transparent",
            color:filtroQuadra===q?THEME.accent:THEME.textMuted,
            fontSize:10,fontWeight:700,cursor:"pointer"
          }}>{q}</button>
        ))}
      </div>

      {/* Grid de lotes */}
      <div style={{
        display:"grid",
        gridTemplateColumns:"repeat(auto-fill, minmax(90px, 1fr))",gap:6
      }}>
        {loteFiltrado.map(l=>{
          const cor = LOTE_CORES[l.status]||THEME.textDim;
          return (
            <div key={l.id} onClick={()=>setLoteEdit({...l})} style={{
              background:THEME.surface,border:`1px solid ${cor}40`,
              borderRadius:7,padding:"8px 6px",cursor:"pointer",
              transition:"all 0.15s",textAlign:"center",
              ":hover":{borderColor:cor}
            }}
              onMouseEnter={e=>e.currentTarget.style.borderColor=cor}
              onMouseLeave={e=>e.currentTarget.style.borderColor=`${cor}40`}
            >
              <div style={{fontSize:9,color:THEME.textDim,letterSpacing:0.5}}>{l.quadra}</div>
              <div style={{fontWeight:800,fontSize:12,color:THEME.text,margin:"2px 0"}}>{l.lote}</div>
              <div style={{fontSize:8,color:THEME.textMuted,marginBottom:4}}>{l.area.toFixed(0)}m²</div>
              <div style={{
                fontSize:8,fontWeight:700,color:cor,
                background:`${cor}15`,borderRadius:3,padding:"1px 4px",
                letterSpacing:0.3
              }}>{l.status}</div>
              {l.tipo!=="Padrão"&&(
                <div style={{fontSize:7,color:THEME.gold,marginTop:2}}>{l.tipo}</div>
              )}
            </div>
          );
        })}
      </div>

      {/* Modal edição lote */}
      {loteEdit && (
        <Modal title={`Editar Lote ${loteEdit.quadra} · ${loteEdit.lote}`} onClose={()=>setLoteEdit(null)}>
          <div style={{
            display:"grid",gridTemplateColumns:"1fr 1fr",gap:8,
            background:THEME.surface,borderRadius:8,padding:12,marginBottom:14
          }}>
            <div><span style={{color:THEME.textMuted,fontSize:10}}>Área:</span> <strong>{loteEdit.area.toFixed(2)}m²</strong></div>
            <div><span style={{color:THEME.textMuted,fontSize:10}}>Tipo:</span> <strong style={{color:THEME.gold}}>{loteEdit.tipo}</strong></div>
            <div><span style={{color:THEME.textMuted,fontSize:10}}>Preço sugerido:</span> <strong style={{color:THEME.accent}}>{fmt(calcPreco(loteEdit.area,loteEdit.tipo))}</strong></div>
          </div>
          <Input label="STATUS" value={loteEdit.status} onChange={v=>setLoteEdit({...loteEdit,status:v})}
            options={["DISPONÍVEL","RESERVADO","VENDIDO","BLOQUEADO"]}/>
          <Input label="COMPRADOR" value={loteEdit.comprador} onChange={v=>setLoteEdit({...loteEdit,comprador:v})} placeholder="Nome completo"/>
          <Input label="Nº CONTRATO" value={loteEdit.contrato} onChange={v=>setLoteEdit({...loteEdit,contrato:v})} placeholder="Ex: LTXXQDXX"/>
          <Input label="VALOR FINAL (R$)" value={loteEdit.valor} onChange={v=>setLoteEdit({...loteEdit,valor:v})} type="number"/>
          <Input label="DATA RESERVA" value={loteEdit.dataReserva} onChange={v=>setLoteEdit({...loteEdit,dataReserva:v})} type="date"/>
          <div style={{display:"flex",gap:8,justifyContent:"flex-end"}}>
            <Btn onClick={()=>setLoteEdit(null)} outline color={THEME.textMuted}>Cancelar</Btn>
            <Btn onClick={()=>salvarLote(loteEdit)}>Salvar</Btn>
          </div>
        </Modal>
      )}
    </div>
  );
}

// ═══════════════════════════════════════════════════════════════
// CHECKLIST
// ═══════════════════════════════════════════════════════════════
function Checklist({checklist, setChecklist}) {
  const [filtroFase, setFiltroFase] = useState("TODAS");
  const [filtroSetores, setFiltroSetores] = useState([]);
  const [itemEdit, setItemEdit] = useState(null);

  const fases = ["TODAS","FASE 1","FASE 2","FASE 3","FASE 4"];
  const setoresDisponiveis = [...new Set(checklist.map(c=>c.setor))].sort();

  const toggleSetor = (setor) => {
    setFiltroSetores(prev =>
      prev.includes(setor) ? prev.filter(s=>s!==setor) : [...prev, setor]
    );
  };

  const filtrado = checklist.filter(c=>
    (filtroFase==="TODAS"||c.fase===filtroFase) &&
    (filtroSetores.length===0||filtroSetores.includes(c.setor))
  );

  const totalConcluidos = checklist.filter(c=>c.status==="CONCLUÍDO").length;
  const totalCriticos = checklist.filter(c=>c.prioridade==="CRÍTICA"&&c.status==="A FAZER").length;

  const SETOR_CORES = {
    "Produto":"#00C896","Jurídico":"#FF4757","Financeiro":"#F5A623",
    "Comercial":"#2E86DE","Marketing":"#A78BFA","Infraestrutura":"#FF9A3C",
    "Mercado":"#7A9BB5","Cobrança":"#FF6B6B","Governança":"#4ECDC4"
  };

  const salvar = (item) => {
    setChecklist(checklist.map(c=>c.id===item.id?item:c));
    setItemEdit(null);
  };

  const toggleStatus = (id) => {
    setChecklist(checklist.map(c=>{
      if(c.id!==id) return c;
      const next = {"A FAZER":"AGENDADO","AGENDADO":"EM ANDAMENTO","EM ANDAMENTO":"CONCLUÍDO","CONCLUÍDO":"A FAZER","BLOQUEADO":"A FAZER"};
      return {...c, status: next[c.status]||"A FAZER"};
    }));
  };

  return (
    <div>
      <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",marginBottom:16,flexWrap:"wrap",gap:8}}>
        <div>
          <div style={{fontSize:18,fontWeight:800,marginBottom:2}}>✅ Checklist Operacional</div>
          <div style={{fontSize:11,color:THEME.textMuted}}>
            <span style={{color:THEME.accent}}>{totalConcluidos}</span>/35 concluídos ·
            <span style={{color:THEME.red}}> {totalCriticos}</span> críticos pendentes ·
            <span style={{color:THEME.textMuted}}> {filtrado.length} exibidos</span>
          </div>
        </div>
        {filtroSetores.length>0&&(
          <button onClick={()=>setFiltroSetores([])} style={{
            padding:"4px 10px",borderRadius:6,fontSize:10,fontWeight:700,cursor:"pointer",
            border:`1px solid ${THEME.red}`,background:`${THEME.red}15`,color:THEME.red
          }}>✕ Limpar filtros ({filtroSetores.length})</button>
        )}
      </div>

      {/* Progresso geral */}
      <div style={{background:THEME.surface,border:`1px solid ${THEME.border}`,borderRadius:10,padding:14,marginBottom:14}}>
        <div style={{display:"flex",justifyContent:"space-between",marginBottom:6}}>
          <span style={{fontSize:11,color:THEME.textMuted}}>Progresso geral</span>
          <span style={{fontSize:11,fontWeight:700,color:THEME.accent}}>{pct(totalConcluidos,35)}%</span>
        </div>
        <div style={{height:6,background:THEME.border,borderRadius:3}}>
          <div style={{height:"100%",borderRadius:3,width:`${pct(totalConcluidos,35)}%`,background:`linear-gradient(90deg,${THEME.accent},${THEME.blue})`}}/>
        </div>
      </div>

      {/* Filtro por FASE */}
      <div style={{marginBottom:10}}>
        <div style={{fontSize:10,color:THEME.textMuted,fontWeight:700,letterSpacing:1,marginBottom:5}}>FASE</div>
        <div style={{display:"flex",gap:5,flexWrap:"wrap"}}>
          {fases.map(f=>(
            <button key={f} onClick={()=>setFiltroFase(f)} style={{
              padding:"4px 10px",borderRadius:6,
              border:`1px solid ${filtroFase===f?THEME.accent:THEME.border}`,
              background:filtroFase===f?THEME.accentDim:"transparent",
              color:filtroFase===f?THEME.accent:THEME.textMuted,
              fontSize:10,fontWeight:700,cursor:"pointer"
            }}>{f}</button>
          ))}
        </div>
      </div>

      {/* Filtro por SETOR — multi-seleção */}
      <div style={{
        background:THEME.surface,border:`1px solid ${THEME.border}`,
        borderRadius:10,padding:12,marginBottom:14
      }}>
        <div style={{fontSize:10,color:THEME.textMuted,fontWeight:700,letterSpacing:1,marginBottom:8}}>
          SETOR {filtroSetores.length>0&&<span style={{color:THEME.accent}}>· {filtroSetores.length} selecionado(s)</span>}
        </div>
        <div style={{display:"flex",gap:6,flexWrap:"wrap"}}>
          {setoresDisponiveis.map(s=>{
            const ativo = filtroSetores.includes(s);
            const cor = SETOR_CORES[s]||THEME.blue;
            const concS = checklist.filter(c=>c.setor===s&&c.status==="CONCLUÍDO").length;
            const totS = checklist.filter(c=>c.setor===s).length;
            return (
              <button key={s} onClick={()=>toggleSetor(s)} style={{
                padding:"5px 12px",borderRadius:20,cursor:"pointer",
                border:`1px solid ${ativo?cor:THEME.border}`,
                background:ativo?`${cor}25`:"transparent",
                color:ativo?cor:THEME.textMuted,
                fontSize:10,fontWeight:ativo?700:400,
                display:"flex",alignItems:"center",gap:5,
                transition:"all 0.15s"
              }}>
                <span>{s}</span>
                <span style={{
                  fontSize:9,background:ativo?`${cor}30`:`${THEME.border}`,
                  borderRadius:10,padding:"1px 5px",
                  color:ativo?cor:THEME.textDim
                }}>{concS}/{totS}</span>
              </button>
            );
          })}
        </div>
      </div>

      {/* Lista */}
      {filtrado.length===0 ? (
        <div style={{background:THEME.surface,border:`1px solid ${THEME.border}`,borderRadius:10,padding:32,textAlign:"center",color:THEME.textDim}}>
          <div style={{fontSize:24,marginBottom:8}}>🔍</div>
          <div>Nenhum item para os filtros selecionados.</div>
        </div>
      ) : (
        <div style={{display:"flex",flexDirection:"column",gap:4}}>
          {filtrado.map(item=>{
            const st = STATUS_CORES[item.status]||STATUS_CORES["A FAZER"];
            const pc = PRIOR_CORES[item.prioridade]||THEME.textMuted;
            const corSetor = SETOR_CORES[item.setor]||THEME.blue;
            return (
              <div key={item.id} style={{
                background:THEME.surface,border:`1px solid ${THEME.border}`,
                borderRadius:8,padding:"10px 14px",
                display:"flex",alignItems:"center",gap:10,
                borderLeft:`3px solid ${pc}`
              }}>
                <button onClick={()=>toggleStatus(item.id)} style={{
                  width:22,height:22,borderRadius:5,flexShrink:0,cursor:"pointer",
                  background:item.status==="CONCLUÍDO"?THEME.accent:THEME.surface2,
                  border:`2px solid ${st.border}`,
                  display:"flex",alignItems:"center",justifyContent:"center",
                  fontSize:12,color:"#000"
                }}>
                  {item.status==="CONCLUÍDO"?"✓":item.status==="EM ANDAMENTO"?"…":item.status==="AGENDADO"?"◷":""}
                </button>
                <div style={{flex:1,minWidth:0}}>
                  <div style={{
                    fontSize:12,fontWeight:500,
                    textDecoration:item.status==="CONCLUÍDO"?"line-through":"none",
                    color:item.status==="CONCLUÍDO"?THEME.textDim:THEME.text
                  }}>{item.acao}</div>
                  <div style={{display:"flex",gap:5,marginTop:3,flexWrap:"wrap"}}>
                    <Badge color={THEME.textDim}>{item.fase}</Badge>
                    <Badge color={corSetor}>{item.setor}</Badge>
                    <Badge color={THEME.gold}>{item.semana}</Badge>
                    {item.resp&&<Badge color={THEME.textMuted}>{item.resp}</Badge>}
                  </div>
                </div>
                <div style={{display:"flex",flexDirection:"column",alignItems:"flex-end",gap:4}}>
                  <Badge color={pc}>{item.prioridade}</Badge>
                  <Badge color={st.text}>{item.status}</Badge>
                </div>
                <button onClick={()=>setItemEdit({...item})} style={{
                  background:THEME.surface2,border:`1px solid ${THEME.border}`,
                  color:THEME.textMuted,borderRadius:5,padding:"3px 8px",
                  fontSize:10,cursor:"pointer"
                }}>✏️</button>
              </div>
            );
          })}
        </div>
      )}

      {/* Modal edição */}
      {itemEdit && (
        <Modal title={`Editar: Item ${itemEdit.id}`} onClose={()=>setItemEdit(null)}>
          <Input label="STATUS" value={itemEdit.status} onChange={v=>setItemEdit({...itemEdit,status:v})}
            options={["A FAZER","AGENDADO","EM ANDAMENTO","CONCLUÍDO","BLOQUEADO"]}/>
          <Input label="RESPONSÁVEL" value={itemEdit.resp} onChange={v=>setItemEdit({...itemEdit,resp:v})} placeholder="Nome do responsável"/>
          <Input label="DATA CONCLUSÃO" value={itemEdit.data} onChange={v=>setItemEdit({...itemEdit,data:v})} type="date"/>
          <div style={{background:THEME.surface,borderRadius:8,padding:10,marginBottom:12,fontSize:11,color:THEME.textMuted}}>
            <div><strong style={{color:THEME.text}}>{itemEdit.acao}</strong></div>
            <div style={{marginTop:4}}>{itemEdit.fase} · {itemEdit.setor} · Semana {itemEdit.semana}</div>
          </div>
          <div style={{display:"flex",gap:8,justifyContent:"flex-end"}}>
            <Btn onClick={()=>setItemEdit(null)} outline color={THEME.textMuted}>Cancelar</Btn>
            <Btn onClick={()=>salvar(itemEdit)}>Salvar</Btn>
          </div>
        </Modal>
      )}
    </div>
  );
}

// ═══════════════════════════════════════════════════════════════
// CONTRATOS
// ═══════════════════════════════════════════════════════════════
function Contratos({contratos, setContratos, lotes, setLotes}) {
  const [modal, setModal] = useState(false);
  const [form, setForm] = useState({
    num:"",quadraLote:"",comprador:"",cpf:"",corretor:"",
    valor:0,sinal:0,parcelas:120,statusPgto:"EM DIA",data:"",obs:""
  });

  const lotesDispRess = lotes.filter(l=>l.status==="DISPONÍVEL"||l.status==="RESERVADO");

  const salvar = () => {
    if(!form.comprador||!form.quadraLote) return;
    const novo = {...form, id: Date.now()};
    setContratos([...contratos, novo]);
    // Atualizar status do lote para VENDIDO
    setLotes(lotes.map(l=>
      `${l.quadra}-${l.lote}`===form.quadraLote
        ? {...l, status:"VENDIDO", comprador:form.comprador, contrato:form.num, valor:+form.valor}
        : l
    ));
    setModal(false);
    setForm({num:"",quadraLote:"",comprador:"",cpf:"",corretor:"",valor:0,sinal:0,parcelas:120,statusPgto:"EM DIA",data:"",obs:""});
  };

  const excluir = (id) => setContratos(contratos.filter(c=>c.id!==id));

  return (
    <div>
      <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:16}}>
        <div>
          <div style={{fontSize:18,fontWeight:800,marginBottom:2}}>📋 Contratos</div>
          <div style={{fontSize:11,color:THEME.textMuted}}>
            {contratos.length} contrato(s) · VGV: <strong style={{color:THEME.accent}}>{fmt(contratos.reduce((s,c)=>s+(+c.valor||0),0))}</strong>
          </div>
        </div>
        <Btn onClick={()=>setModal(true)}>+ Novo Contrato</Btn>
      </div>

      {contratos.length===0 ? (
        <div style={{
          background:THEME.surface,border:`1px solid ${THEME.border}`,
          borderRadius:10,padding:40,textAlign:"center",color:THEME.textDim
        }}>
          <div style={{fontSize:32,marginBottom:8}}>📋</div>
          <div>Nenhum contrato registrado ainda.</div>
          <div style={{fontSize:11,marginTop:4}}>Clique em "+ Novo Contrato" para registrar a primeira venda.</div>
        </div>
      ) : (
        <div style={{display:"flex",flexDirection:"column",gap:8}}>
          {contratos.map(c=>{
            const pgto_cor = c.statusPgto==="EM DIA"?THEME.accent:c.statusPgto==="INADIMPLENTE"?THEME.red:THEME.gold;
            const parcela = c.parcelas>0 ? (+c.valor-(+c.sinal||0))/c.parcelas : 0;
            return (
              <div key={c.id} style={{
                background:THEME.surface,border:`1px solid ${THEME.border}`,
                borderRadius:10,padding:14
              }}>
                <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",flexWrap:"wrap",gap:8}}>
                  <div>
                    <div style={{display:"flex",alignItems:"center",gap:8,marginBottom:4}}>
                      <span style={{fontWeight:800,fontSize:13}}>{c.comprador}</span>
                      {c.num&&<Badge color={THEME.blue}>{c.num}</Badge>}
                      <Badge color={pgto_cor}>{c.statusPgto}</Badge>
                    </div>
                    <div style={{fontSize:11,color:THEME.textMuted}}>
                      {c.quadraLote} · {c.data} {c.corretor&&`· Corretor: ${c.corretor}`}
                    </div>
                  </div>
                  <div style={{textAlign:"right"}}>
                    <div style={{fontWeight:800,color:THEME.accent,fontSize:15}}>{fmt(+c.valor)}</div>
                    <div style={{fontSize:10,color:THEME.textMuted}}>
                      Sinal: {fmt(+c.sinal)} · {c.parcelas}x {fmt(parcela)}
                    </div>
                  </div>
                </div>
                {c.obs&&<div style={{fontSize:10,color:THEME.textDim,marginTop:6,fontStyle:"italic"}}>{c.obs}</div>}
                <div style={{display:"flex",gap:6,marginTop:8}}>
                  <button onClick={()=>excluir(c.id)} style={{
                    background:"none",border:`1px solid ${THEME.red}30`,color:THEME.red,
                    borderRadius:5,padding:"3px 8px",fontSize:10,cursor:"pointer"
                  }}>Remover</button>
                </div>
              </div>
            );
          })}
        </div>
      )}

      {modal && (
        <Modal title="Novo Contrato" onClose={()=>setModal(false)}>
          <Input label="Nº CONTRATO" value={form.num} onChange={v=>setForm({...form,num:v})} placeholder="LTXXQDXX"/>
          <Input label="LOTE (Quadra-Lote)" value={form.quadraLote} onChange={v=>setForm({...form,quadraLote:v})}
            options={["", ...lotesDispRess.map(l=>`${l.quadra}-${l.lote}`)]}/>
          <Input label="COMPRADOR *" value={form.comprador} onChange={v=>setForm({...form,comprador:v})} placeholder="Nome completo"/>
          <Input label="CPF/CNPJ" value={form.cpf} onChange={v=>setForm({...form,cpf:v})} placeholder="000.000.000-00"/>
          <Input label="CORRETOR" value={form.corretor} onChange={v=>setForm({...form,corretor:v})} placeholder="Nome do corretor"/>
          <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:8}}>
            <Input label="VALOR TOTAL (R$)" value={form.valor} onChange={v=>setForm({...form,valor:v})} type="number"/>
            <Input label="SINAL (R$)" value={form.sinal} onChange={v=>setForm({...form,sinal:v})} type="number"/>
          </div>
          <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:8}}>
            <Input label="PARCELAS" value={form.parcelas} onChange={v=>setForm({...form,parcelas:v})} type="number"/>
            <Input label="STATUS PGTO" value={form.statusPgto} onChange={v=>setForm({...form,statusPgto:v})}
              options={["EM DIA","INADIMPLENTE","NEGOCIANDO","RESCINDIDO"]}/>
          </div>
          <Input label="DATA DO CONTRATO" value={form.data} onChange={v=>setForm({...form,data:v})} type="date"/>
          <Input label="OBSERVAÇÃO" value={form.obs} onChange={v=>setForm({...form,obs:v})} placeholder="Notas..."/>
          {form.valor>0&&form.parcelas>0&&(
            <div style={{
              background:THEME.accentDim,border:`1px solid ${THEME.accent}40`,
              borderRadius:8,padding:10,marginBottom:12,fontSize:11
            }}>
              <div>Saldo parcelado: <strong>{fmt(form.valor-form.sinal)}</strong></div>
              <div>Parcela mensal ({form.parcelas}x): <strong style={{color:THEME.accent}}>{fmt((form.valor-form.sinal)/form.parcelas)}</strong></div>
              <div style={{fontSize:10,color:THEME.textMuted,marginTop:2}}>Correção anual: IGPM (FGV)</div>
            </div>
          )}
          <div style={{display:"flex",gap:8,justifyContent:"flex-end"}}>
            <Btn onClick={()=>setModal(false)} outline color={THEME.textMuted}>Cancelar</Btn>
            <Btn onClick={salvar}>Salvar Contrato</Btn>
          </div>
        </Modal>
      )}
    </div>
  );
}

// ═══════════════════════════════════════════════════════════════
// FINANCEIRO
// ═══════════════════════════════════════════════════════════════
function Financeiro({financeiro, setFinanceiro, kpi}) {
  const [modal, setModal] = useState(false);
  const [form, setForm] = useState({data:"",descricao:"",tipo:"ENTRADA",categoria:"Sinal",valor:0,obs:""});

  const salvar = () => {
    if(!form.descricao||!form.valor) return;
    setFinanceiro([...financeiro, {...form, id:Date.now()}]);
    setModal(false);
    setForm({data:"",descricao:"",tipo:"ENTRADA",categoria:"Sinal",valor:0,obs:""});
  };

  let saldoAcum = 0;
  const movimentos = [...financeiro].reverse();

  return (
    <div>
      <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:16}}>
        <div>
          <div style={{fontSize:18,fontWeight:800,marginBottom:2}}>💰 Financeiro</div>
          <div style={{fontSize:11,color:THEME.textMuted}}>Fluxo de caixa do empreendimento</div>
        </div>
        <Btn onClick={()=>setModal(true)}>+ Lançamento</Btn>
      </div>

      <div style={{display:"flex",flexWrap:"wrap",gap:12,marginBottom:20}}>
        <KpiCard label="TOTAL ENTRADAS" value={fmt(kpi.entradas)} color={THEME.accent}/>
        <KpiCard label="TOTAL SAÍDAS" value={fmt(kpi.saidas)} color={THEME.red}/>
        <KpiCard label="SALDO LÍQUIDO" value={fmt(kpi.entradas-kpi.saidas)}
          color={kpi.entradas>=kpi.saidas?THEME.accent:THEME.red}/>
      </div>

      {financeiro.length===0 ? (
        <div style={{
          background:THEME.surface,border:`1px solid ${THEME.border}`,
          borderRadius:10,padding:40,textAlign:"center",color:THEME.textDim
        }}>
          <div style={{fontSize:32,marginBottom:8}}>💰</div>
          <div>Nenhum lançamento registrado.</div>
        </div>
      ) : (
        <div style={{
          background:THEME.surface,border:`1px solid ${THEME.border}`,borderRadius:10,overflow:"hidden"
        }}>
          <div style={{
            display:"grid",gridTemplateColumns:"90px 1fr 100px 80px 120px",
            gap:0,padding:"8px 14px",
            background:THEME.surface2,fontSize:10,fontWeight:700,
            color:THEME.textMuted,letterSpacing:1
          }}>
            <span>DATA</span><span>DESCRIÇÃO</span><span>TIPO</span>
            <span style={{textAlign:"right"}}>VALOR</span><span style={{textAlign:"right"}}>SALDO</span>
          </div>
          {[...financeiro].reverse().map(f=>{
            saldoAcum += f.tipo==="ENTRADA"?+f.valor:-+f.valor;
            return (
              <div key={f.id} style={{
                display:"grid",gridTemplateColumns:"90px 1fr 100px 80px 120px",
                gap:0,padding:"9px 14px",
                borderTop:`1px solid ${THEME.border}`,fontSize:12
              }}>
                <span style={{color:THEME.textMuted}}>{f.data}</span>
                <span style={{color:THEME.text}}>{f.descricao}</span>
                <span>
                  <Badge color={f.tipo==="ENTRADA"?THEME.accent:THEME.red}>{f.tipo}</Badge>
                </span>
                <span style={{
                  textAlign:"right",fontWeight:700,
                  color:f.tipo==="ENTRADA"?THEME.accent:THEME.red
                }}>{fmt(+f.valor)}</span>
                <span style={{
                  textAlign:"right",fontWeight:700,
                  color:saldoAcum>=0?THEME.accent:THEME.red
                }}>{fmt(saldoAcum)}</span>
              </div>
            );
          })}
        </div>
      )}

      {modal && (
        <Modal title="Novo Lançamento" onClose={()=>setModal(false)}>
          <Input label="DATA" value={form.data} onChange={v=>setForm({...form,data:v})} type="date"/>
          <Input label="DESCRIÇÃO *" value={form.descricao} onChange={v=>setForm({...form,descricao:v})} placeholder="Ex: Sinal do contrato Q3-L1"/>
          <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:8}}>
            <Input label="TIPO" value={form.tipo} onChange={v=>setForm({...form,tipo:v})}
              options={["ENTRADA","SAÍDA"]}/>
            <Input label="CATEGORIA" value={form.categoria} onChange={v=>setForm({...form,categoria:v})}
              options={["Sinal","Parcela","Obra","Marketing","Jurídico","Outros"]}/>
          </div>
          <Input label="VALOR (R$) *" value={form.valor} onChange={v=>setForm({...form,valor:v})} type="number"/>
          <Input label="OBSERVAÇÃO" value={form.obs} onChange={v=>setForm({...form,obs:v})} placeholder="Notas..."/>
          <div style={{display:"flex",gap:8,justifyContent:"flex-end"}}>
            <Btn onClick={()=>setModal(false)} outline color={THEME.textMuted}>Cancelar</Btn>
            <Btn onClick={salvar}>Salvar</Btn>
          </div>
        </Modal>
      )}
    </div>
  );
}

// ═══════════════════════════════════════════════════════════════
// OBRA
// ═══════════════════════════════════════════════════════════════
function Obra({obra, setObra}) {
  const [itemEdit, setItemEdit] = useState(null);
  const concluidos = obra.filter(o=>o.status==="CONCLUÍDO").length;

  const salvar = (item) => {
    setObra(obra.map(o=>o.id===item.id?item:o));
    setItemEdit(null);
  };

  return (
    <div>
      <div style={{marginBottom:16}}>
        <div style={{fontSize:18,fontWeight:800,marginBottom:2}}>🔨 Cronograma de Obra</div>
        <div style={{fontSize:11,color:THEME.textMuted}}>
          Prazo contratual: 24 meses (Cláusula 13ª) · 
          <span style={{color:THEME.accent}}> {concluidos}</span>/12 marcos concluídos
        </div>
      </div>

      <div style={{
        background:THEME.surface,border:`1px solid ${THEME.border}`,
        borderRadius:10,padding:14,marginBottom:16
      }}>
        <div style={{display:"flex",justifyContent:"space-between",marginBottom:6}}>
          <span style={{fontSize:11,color:THEME.textMuted}}>Progresso da obra</span>
          <span style={{fontSize:11,fontWeight:700,color:THEME.gold}}>{pct(concluidos,12)}%</span>
        </div>
        <div style={{height:8,background:THEME.border,borderRadius:4}}>
          <div style={{
            height:"100%",borderRadius:4,
            width:`${pct(concluidos,12)}%`,
            background:`linear-gradient(90deg,${THEME.gold},${THEME.accent})`
          }}/>
        </div>
      </div>

      <div style={{display:"flex",flexDirection:"column",gap:6}}>
        {obra.map((item,idx)=>{
          const st = STATUS_CORES[item.status]||STATUS_CORES["A FAZER"];
          const cores_st = {"A FAZER":THEME.gold,"AGENDADO":"#A78BFA","EM EXECUÇÃO":THEME.blue,"CONCLUÍDO":THEME.accent,"PARALISADO":THEME.red};
          return (
            <div key={item.id} style={{
              background:THEME.surface,border:`1px solid ${THEME.border}`,
              borderRadius:8,padding:"12px 14px",
              display:"flex",alignItems:"center",gap:12
            }}>
              <div style={{
                width:28,height:28,borderRadius:6,flexShrink:0,
                background:item.status==="CONCLUÍDO"?THEME.accent:THEME.surface2,
                border:`2px solid ${cores_st[item.status]||THEME.gold}`,
                display:"flex",alignItems:"center",justifyContent:"center",
                fontSize:11,fontWeight:800,color:item.status==="CONCLUÍDO"?"#000":THEME.textMuted
              }}>{item.status==="CONCLUÍDO"?"✓":idx+1}</div>
              <div style={{flex:1}}>
                <div style={{
                  fontSize:12,fontWeight:500,
                  textDecoration:item.status==="CONCLUÍDO"?"line-through":"none",
                  color:item.status==="CONCLUÍDO"?THEME.textDim:THEME.text
                }}>{item.etapa}</div>
                {(item.inicioPrev||item.fimPrev)&&(
                  <div style={{fontSize:10,color:THEME.textDim,marginTop:2}}>
                    {item.inicioPrev&&`Início: ${item.inicioPrev}`}
                    {item.fimPrev&&` · Fim prev: ${item.fimPrev}`}
                    {item.fimReal&&` · Concluído: ${item.fimReal}`}
                  </div>
                )}
              </div>
              {item.pct>0&&(
                <div style={{
                  fontSize:11,fontWeight:700,
                  color:THEME.accent,width:36,textAlign:"right"
                }}>{item.pct}%</div>
              )}
              <Badge color={cores_st[item.status]||THEME.gold}>{item.status}</Badge>
              <button onClick={()=>setItemEdit({...item})} style={{
                background:THEME.surface2,border:`1px solid ${THEME.border}`,
                color:THEME.textMuted,borderRadius:5,padding:"3px 8px",
                fontSize:10,cursor:"pointer"
              }}>✏️</button>
            </div>
          );
        })}
      </div>

      {itemEdit && (
        <Modal title={`Editar Etapa ${itemEdit.id}`} onClose={()=>setItemEdit(null)}>
          <div style={{
            background:THEME.surface,borderRadius:8,padding:10,marginBottom:12,
            fontSize:12,fontWeight:600,color:THEME.text
          }}>{itemEdit.etapa}</div>
          <Input label="STATUS" value={itemEdit.status} onChange={v=>setItemEdit({...itemEdit,status:v})}
            options={["A FAZER","AGENDADO","EM EXECUÇÃO","CONCLUÍDO","PARALISADO"]}/>
          <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:8}}>
            <Input label="INÍCIO PREVISTO" value={itemEdit.inicioPrev} onChange={v=>setItemEdit({...itemEdit,inicioPrev:v})} type="date"/>
            <Input label="FIM PREVISTO" value={itemEdit.fimPrev} onChange={v=>setItemEdit({...itemEdit,fimPrev:v})} type="date"/>
          </div>
          <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:8}}>
            <Input label="FIM REAL" value={itemEdit.fimReal} onChange={v=>setItemEdit({...itemEdit,fimReal:v})} type="date"/>
            <Input label="% CONCLUÍDO" value={itemEdit.pct} onChange={v=>setItemEdit({...itemEdit,pct:+v})} type="number"/>
          </div>
          <Input label="RESPONSÁVEL" value={itemEdit.resp} onChange={v=>setItemEdit({...itemEdit,resp:v})} placeholder="Nome"/>
          <Input label="OBSERVAÇÃO" value={itemEdit.obs} onChange={v=>setItemEdit({...itemEdit,obs:v})} placeholder="Notas..."/>
          <div style={{display:"flex",gap:8,justifyContent:"flex-end"}}>
            <Btn onClick={()=>setItemEdit(null)} outline color={THEME.textMuted}>Cancelar</Btn>
            <Btn onClick={()=>salvar(itemEdit)}>Salvar</Btn>
          </div>
        </Modal>
      )}
    </div>
  );
}

// ═══════════════════════════════════════════════════════════════
// CRM / LEADS
// ═══════════════════════════════════════════════════════════════
const ETAPAS = ["NOVO","CONTATO FEITO","VISITA AGENDADA","PROPOSTA ENVIADA","NEGOCIANDO","CONVERTIDO","PERDIDO"];
const ETAPA_CORES = {
  "NOVO":"#7A9BB5","CONTATO FEITO":"#2E86DE","VISITA AGENDADA":"#A78BFA",
  "PROPOSTA ENVIADA":"#F5A623","NEGOCIANDO":"#FF9A3C","CONVERTIDO":"#00C896","PERDIDO":"#FF4757"
};
const TEMP_CORES = {"🔥 Quente":"#FF4757","☀️ Morno":"#F5A623","❄️ Frio":"#7A9BB5"};

function CRM({leads, setLeads, lotes}) {
  const [modal, setModal] = useState(false);
  const [leadEdit, setLeadEdit] = useState(null);
  const [filtroEtapa, setFiltroEtapa] = useState("TODAS");
  const [busca, setBusca] = useState("");

  const formVazio = {nome:"",telefone:"",email:"",origem:"",loteInteresse:"",
    temperatura:"☀️ Morno",etapa:"NOVO",corretor:"",obs:"",dataCadastro:new Date().toISOString().slice(0,10)};
  const [form, setForm] = useState(formVazio);

  const salvar = () => {
    if(!form.nome) return;
    if(leadEdit) {
      setLeads(leads.map(l=>l.id===leadEdit.id?{...form,id:leadEdit.id}:l));
      setLeadEdit(null);
    } else {
      setLeads([...leads, {...form, id:Date.now()}]);
      setModal(false);
    }
    setForm(formVazio);
  };

  const abrirEdit = (lead) => { setLeadEdit(lead); setForm({...lead}); setModal(true); };
  const excluir = (id) => setLeads(leads.filter(l=>l.id!==id));

  const avancarEtapa = (id) => {
    setLeads(leads.map(l=>{
      if(l.id!==id) return l;
      const idx = ETAPAS.indexOf(l.etapa);
      return {...l, etapa: ETAPAS[Math.min(idx+1, ETAPAS.length-1)]};
    }));
  };

  const filtrado = leads.filter(l=>
    (filtroEtapa==="TODAS"||l.etapa===filtroEtapa) &&
    (busca===""||l.nome.toLowerCase().includes(busca.toLowerCase())||
     l.telefone.includes(busca)||l.loteInteresse.toLowerCase().includes(busca.toLowerCase()))
  );

  // Funil por etapa
  const funil = ETAPAS.map(e=>({etapa:e, count:leads.filter(l=>l.etapa===e).length}));

  return (
    <div>
      <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",marginBottom:16,flexWrap:"wrap",gap:8}}>
        <div>
          <div style={{fontSize:18,fontWeight:800,marginBottom:2}}>👥 CRM — Funil de Leads</div>
          <div style={{fontSize:11,color:THEME.textMuted}}>
            <span style={{color:THEME.accent}}>{leads.length}</span> leads · 
            <span style={{color:THEME.red}}> {leads.filter(l=>l.temperatura==="🔥 Quente").length}</span> quentes · 
            <span style={{color:THEME.accent}}> {leads.filter(l=>l.etapa==="CONVERTIDO").length}</span> convertidos
          </div>
        </div>
        <Btn onClick={()=>{setLeadEdit(null);setForm(formVazio);setModal(true);}}>+ Novo Lead</Btn>
      </div>

      {/* Funil visual */}
      <div style={{
        background:THEME.surface,border:`1px solid ${THEME.border}`,
        borderRadius:10,padding:14,marginBottom:16,overflowX:"auto"
      }}>
        <div style={{fontSize:11,fontWeight:700,color:THEME.textMuted,marginBottom:10,letterSpacing:1}}>FUNIL DE VENDAS</div>
        <div style={{display:"flex",gap:4,minWidth:600}}>
          {funil.map(({etapa,count})=>{
            const cor = ETAPA_CORES[etapa]||THEME.textMuted;
            const maxCount = Math.max(...funil.map(f=>f.count),1);
            const h = Math.max(28, Math.round((count/maxCount)*72));
            return (
              <div key={etapa} onClick={()=>setFiltroEtapa(filtroEtapa===etapa?"TODAS":etapa)}
                style={{flex:1,cursor:"pointer",textAlign:"center"}}>
                <div style={{
                  height:h,background:`${cor}30`,border:`1px solid ${cor}60`,
                  borderRadius:"6px 6px 0 0",display:"flex",alignItems:"center",
                  justifyContent:"center",fontWeight:800,fontSize:14,color:cor,
                  marginBottom:4,transition:"all 0.2s",
                  ...(filtroEtapa===etapa?{background:`${cor}50`,borderColor:cor}:{})
                }}>{count}</div>
                <div style={{fontSize:9,color:THEME.textMuted,lineHeight:1.2,letterSpacing:0.3}}>{etapa}</div>
              </div>
            );
          })}
        </div>
      </div>

      {/* Busca e filtros */}
      <div style={{display:"flex",gap:8,marginBottom:12,flexWrap:"wrap",alignItems:"center"}}>
        <input value={busca} onChange={e=>setBusca(e.target.value)}
          placeholder="🔍  Buscar por nome, telefone ou lote..."
          style={{
            flex:1,minWidth:200,padding:"7px 12px",background:THEME.surface,
            border:`1px solid ${THEME.border}`,borderRadius:6,color:THEME.text,fontSize:12
          }}/>
        <button onClick={()=>setFiltroEtapa("TODAS")} style={{
          padding:"5px 12px",borderRadius:6,fontSize:10,fontWeight:700,cursor:"pointer",
          border:`1px solid ${filtroEtapa==="TODAS"?THEME.accent:THEME.border}`,
          background:filtroEtapa==="TODAS"?THEME.accentDim:"transparent",
          color:filtroEtapa==="TODAS"?THEME.accent:THEME.textMuted
        }}>TODAS</button>
      </div>

      {/* Cards de leads */}
      {filtrado.length===0 ? (
        <div style={{
          background:THEME.surface,border:`1px solid ${THEME.border}`,
          borderRadius:10,padding:40,textAlign:"center",color:THEME.textDim
        }}>
          <div style={{fontSize:32,marginBottom:8}}>👥</div>
          <div>Nenhum lead cadastrado ainda.</div>
          <div style={{fontSize:11,marginTop:4}}>Clique em "+ Novo Lead" para começar o funil.</div>
        </div>
      ) : (
        <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill,minmax(280px,1fr))",gap:10}}>
          {filtrado.map(lead=>{
            const etapaCor = ETAPA_CORES[lead.etapa]||THEME.textMuted;
            const tempCor = TEMP_CORES[lead.temperatura]||THEME.textMuted;
            const proximaEtapa = ETAPAS[ETAPAS.indexOf(lead.etapa)+1];
            return (
              <div key={lead.id} style={{
                background:THEME.surface,border:`1px solid ${THEME.border}`,
                borderRadius:10,padding:14,
                borderTop:`3px solid ${etapaCor}`
              }}>
                <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",marginBottom:8}}>
                  <div>
                    <div style={{fontWeight:800,fontSize:13,color:THEME.text}}>{lead.nome}</div>
                    <div style={{fontSize:11,color:THEME.textMuted,marginTop:1}}>{lead.telefone}</div>
                  </div>
                  <span style={{
                    fontSize:16,background:`${tempCor}20`,
                    borderRadius:6,padding:"2px 6px"
                  }}>{lead.temperatura.split(" ")[0]}</span>
                </div>

                <div style={{display:"flex",flexWrap:"wrap",gap:4,marginBottom:8}}>
                  <Badge color={etapaCor}>{lead.etapa}</Badge>
                  {lead.loteInteresse&&<Badge color={THEME.blue}>{lead.loteInteresse}</Badge>}
                  {lead.origem&&<Badge color={THEME.textDim}>{lead.origem}</Badge>}
                  {lead.corretor&&<Badge color={THEME.textMuted}>{lead.corretor}</Badge>}
                </div>

                {lead.obs&&(
                  <div style={{
                    fontSize:10,color:THEME.textDim,fontStyle:"italic",
                    marginBottom:8,padding:"6px 8px",background:THEME.surface2,
                    borderRadius:6,borderLeft:`2px solid ${THEME.border}`
                  }}>{lead.obs}</div>
                )}

                <div style={{display:"flex",gap:6,justifyContent:"space-between",alignItems:"center"}}>
                  <div style={{display:"flex",gap:4}}>
                    <button onClick={()=>abrirEdit(lead)} style={{
                      background:THEME.surface2,border:`1px solid ${THEME.border}`,
                      color:THEME.textMuted,borderRadius:5,padding:"3px 8px",
                      fontSize:10,cursor:"pointer"
                    }}>✏️ Editar</button>
                    <button onClick={()=>excluir(lead.id)} style={{
                      background:"none",border:`1px solid ${THEME.red}30`,
                      color:THEME.red,borderRadius:5,padding:"3px 6px",
                      fontSize:10,cursor:"pointer"
                    }}>✕</button>
                  </div>
                  {proximaEtapa&&lead.etapa!=="CONVERTIDO"&&lead.etapa!=="PERDIDO"&&(
                    <button onClick={()=>avancarEtapa(lead.id)} style={{
                      background:THEME.accentDim,border:`1px solid ${THEME.accent}`,
                      color:THEME.accent,borderRadius:5,padding:"3px 8px",
                      fontSize:9,fontWeight:700,cursor:"pointer",letterSpacing:0.5
                    }}>→ {proximaEtapa}</button>
                  )}
                </div>
              </div>
            );
          })}
        </div>
      )}

      {/* Modal */}
      {modal && (
        <Modal title={leadEdit?"Editar Lead":"Novo Lead"} onClose={()=>{setModal(false);setLeadEdit(null);setForm(formVazio);}}>
          <Input label="NOME *" value={form.nome} onChange={v=>setForm({...form,nome:v})} placeholder="Nome completo"/>
          <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:8}}>
            <Input label="TELEFONE" value={form.telefone} onChange={v=>setForm({...form,telefone:v})} placeholder="(69) 99999-9999"/>
            <Input label="E-MAIL" value={form.email} onChange={v=>setForm({...form,email:v})} placeholder="email@..."/>
          </div>
          <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:8}}>
            <Input label="ORIGEM" value={form.origem} onChange={v=>setForm({...form,origem:v})}
              options={["","Instagram","Facebook","Google","Indicação","Evento","WhatsApp","Corretor","Outdoor","Outro"]}/>
            <Input label="CORRETOR" value={form.corretor} onChange={v=>setForm({...form,corretor:v})} placeholder="Nome do corretor"/>
          </div>
          <Input label="LOTE DE INTERESSE" value={form.loteInteresse} onChange={v=>setForm({...form,loteInteresse:v})}
            options={["","Qualquer","Q3","Q4","Q5","Q6","Q7","Q8","Q9","Q10",
              ...lotes.filter(l=>l.status==="DISPONÍVEL").map(l=>`${l.quadra}-${l.lote}`)
            ]}/>
          <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:8}}>
            <Input label="TEMPERATURA" value={form.temperatura} onChange={v=>setForm({...form,temperatura:v})}
              options={["🔥 Quente","☀️ Morno","❄️ Frio"]}/>
            <Input label="ETAPA DO FUNIL" value={form.etapa} onChange={v=>setForm({...form,etapa:v})}
              options={ETAPAS}/>
          </div>
          <Input label="DATA DE CADASTRO" value={form.dataCadastro} onChange={v=>setForm({...form,dataCadastro:v})} type="date"/>
          <Input label="OBSERVAÇÃO / PRÓXIMO PASSO" value={form.obs} onChange={v=>setForm({...form,obs:v})} placeholder="Ex: Ligar segunda-feira para confirmar visita"/>
          <div style={{display:"flex",gap:8,justifyContent:"flex-end"}}>
            <Btn onClick={()=>{setModal(false);setLeadEdit(null);setForm(formVazio);}} outline color={THEME.textMuted}>Cancelar</Btn>
            <Btn onClick={salvar}>{leadEdit?"Salvar Alterações":"Cadastrar Lead"}</Btn>
          </div>
        </Modal>
      )}
    </div>
  );
}
