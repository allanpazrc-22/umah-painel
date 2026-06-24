"use client";
import { useState, useMemo, useEffect, useRef } from "react";
import {
  ResponsiveContainer, LineChart, Line, BarChart, Bar,
  XAxis, YAxis, CartesianGrid, Tooltip, ReferenceLine, Cell,
  ScatterChart, Scatter,
} from "recharts";
import Papa from "papaparse";
import * as XLSX from "xlsx";

import { storage } from "../lib/storage";


/* ============================ design tokens ============================ */
const CSS = `
@import url('https://fonts.googleapis.com/css2?family=Zilla+Slab:wght@500;600;700&family=Inter:wght@400;500;600;700&family=IBM+Plex+Mono:wght@400;500;600&display=swap');

.cfo *{box-sizing:border-box;margin:0;padding:0}
.cfo{
  --paper:#FCF8EE; --surface:#FFFFFF; --ink:#1C1814; --ink-soft:#6E6457;
  --line:#EFE7D6; --emerald:#E0900E; --emerald-soft:#FCF1CE; --clay:#8A1F22;
  --clay-soft:#F6E2DD; --gold:#A8761A; --yellow:#FBED4F; --amber:#F2A015;
  --mono:'IBM Plex Mono',ui-monospace,monospace;
  --sans:'Inter',system-ui,sans-serif;
  --serif:'Zilla Slab',Georgia,serif;
  background:var(--paper); color:var(--ink); font-family:var(--sans);
  min-height:100%; -webkit-font-smoothing:antialiased; line-height:1.45;
}
.cfo .wrap{max-width:1080px;margin:0 auto;padding:0 16px 64px}

.cfo .top{position:sticky;top:0;z-index:20;background:rgba(241,244,240,.92);
  backdrop-filter:blur(8px);border-bottom:1px solid var(--line)}
.cfo .topin{max-width:1080px;margin:0 auto;padding:14px 16px}
.cfo .brand{display:flex;align-items:baseline;gap:10px}
.cfo .mark{font-family:var(--serif);font-weight:600;font-size:22px;letter-spacing:-.02em}
.cfo .mark em{font-style:italic;color:var(--emerald)}
.cfo .tagline{font-size:11px;color:var(--ink-soft);text-transform:uppercase;letter-spacing:.14em}
.cfo .ticker{display:flex;gap:18px;overflow-x:auto;margin-top:12px;padding-bottom:2px}
.cfo .tick{flex:0 0 auto}
.cfo .tick .lbl{font-size:10px;letter-spacing:.12em;text-transform:uppercase;color:var(--ink-soft)}
.cfo .tick .val{font-family:var(--mono);font-size:16px;font-weight:600;font-variant-numeric:tabular-nums;margin-top:2px}
.cfo .pos{color:var(--emerald)} .cfo .neg{color:var(--clay)}

.cfo .tabs{display:flex;gap:4px;margin-top:14px;flex-wrap:wrap}
.cfo .tab{font-family:var(--sans);font-size:13px;font-weight:500;border:1px solid transparent;
  background:none;color:var(--ink-soft);padding:8px 14px;border-radius:999px;cursor:pointer;transition:all .15s}
.cfo .tab:hover{color:var(--ink)}
.cfo .tab.on{background:var(--ink);color:#fff}

.cfo .card{background:var(--surface);border:1px solid var(--line);border-radius:14px;padding:20px;margin-top:16px}
.cfo .card h3{font-family:var(--serif);font-size:18px;font-weight:500;letter-spacing:-.01em}
.cfo .card .sub{font-size:12px;color:var(--ink-soft);margin-top:2px;margin-bottom:8px}
.cfo .eyebrow{font-size:10px;letter-spacing:.16em;text-transform:uppercase;color:var(--gold);font-weight:600}

.cfo .kpis{display:grid;grid-template-columns:repeat(2,1fr);gap:1px;background:var(--line);
  border:1px solid var(--line);border-radius:14px;overflow:hidden;margin-top:16px}
.cfo .kpi{background:var(--surface);padding:18px 16px}
.cfo .kpi .k-lbl{font-size:10px;letter-spacing:.12em;text-transform:uppercase;color:var(--ink-soft)}
.cfo .kpi .k-val{font-family:var(--mono);font-size:26px;font-weight:600;font-variant-numeric:tabular-nums;
  margin-top:6px;letter-spacing:-.02em;border-bottom:2px solid var(--emerald-soft);padding-bottom:6px;display:inline-block}
.cfo .kpi .k-note{font-size:11px;color:var(--ink-soft);margin-top:8px}
@media(min-width:680px){.cfo .kpis{grid-template-columns:repeat(4,1fr)}}

.cfo label.fl{display:block;font-size:11px;letter-spacing:.06em;text-transform:uppercase;
  color:var(--ink-soft);margin:14px 0 6px}
.cfo input.num,.cfo input.txt{font-family:var(--mono);font-size:15px;width:100%;
  border:1px solid var(--line);border-radius:9px;padding:10px 12px;background:#fff;color:var(--ink);font-variant-numeric:tabular-nums}
.cfo input.txt{font-family:var(--sans)}
.cfo input:focus{outline:2px solid var(--emerald);outline-offset:-1px;border-color:transparent}
.cfo .row{display:flex;gap:8px;align-items:center;margin-top:8px}
.cfo .row .txt{flex:2} .cfo .row .num{flex:1}
.cfo .x{flex:0 0 auto;width:34px;height:38px;border:1px solid var(--line);border-radius:9px;
  background:#fff;color:var(--clay);cursor:pointer;font-size:16px}
.cfo .x:hover{background:var(--clay-soft)}
.cfo .add{margin-top:10px;font-size:13px;font-weight:500;color:var(--emerald);background:var(--emerald-soft);
  border:none;border-radius:9px;padding:9px 14px;cursor:pointer}
.cfo .add:hover{filter:brightness(.97)}
.cfo .grid2{display:grid;grid-template-columns:1fr;gap:14px}
@media(min-width:680px){.cfo .grid2{grid-template-columns:1fr 1fr}}

/* sazonalidade grid */
.cfo .seas{display:grid;grid-template-columns:repeat(3,1fr);gap:8px;margin-top:12px}
@media(min-width:680px){.cfo .seas{grid-template-columns:repeat(6,1fr)}}
.cfo .seas .sc{}
.cfo .seas .sc .mn{font-size:10px;text-transform:uppercase;letter-spacing:.08em;color:var(--ink-soft);margin-bottom:3px}
.cfo .seas .sc input{font-family:var(--mono);font-size:13px;width:100%;border:1px solid var(--line);
  border-radius:7px;padding:7px 6px;text-align:center;font-variant-numeric:tabular-nums}

.cfo .slide{display:flex;align-items:center;gap:12px;margin-top:14px}
.cfo .slide .sl-lbl{font-size:12px;flex:0 0 130px;color:var(--ink-soft)}
.cfo .slide input[type=range]{flex:1;accent-color:var(--emerald)}
.cfo .slide .sl-val{font-family:var(--mono);font-size:13px;font-weight:600;flex:0 0 56px;text-align:right}

.cfo .legend{display:flex;gap:16px;flex-wrap:wrap;margin-top:12px;font-size:12px}
.cfo .legend span{display:inline-flex;align-items:center;gap:6px;color:var(--ink-soft)}
.cfo .dot{width:10px;height:10px;border-radius:3px;display:inline-block}

/* DRE table */
.cfo .dre{width:100%;border-collapse:collapse;margin-top:14px;font-size:14px}
.cfo .dre td{padding:11px 8px;border-bottom:1px solid var(--line)}
.cfo .dre td.v{text-align:right;font-family:var(--mono);font-variant-numeric:tabular-nums;white-space:nowrap}
.cfo .dre td.p{text-align:right;font-family:var(--mono);font-size:12px;color:var(--ink-soft);width:64px}
.cfo .dre tr.tot td{font-weight:600;border-top:2px solid var(--ink);border-bottom:none}
.cfo .dre tr.sub td{color:var(--ink-soft)}
.cfo .dre tr.tot td.v{color:var(--emerald)}
.cfo .dre tr.tot.neg td.v{color:var(--clay)}

.cfo .chat{display:flex;flex-direction:column;gap:12px;margin-top:14px}
.cfo .msg{padding:12px 14px;border-radius:12px;font-size:14px;max-width:88%;white-space:pre-wrap;line-height:1.5}
.cfo .msg.user{align-self:flex-end;background:var(--ink);color:#fff;border-bottom-right-radius:3px}
.cfo .msg.ai{align-self:flex-start;background:var(--emerald-soft);color:var(--ink);border-bottom-left-radius:3px}
.cfo .chatbar{display:flex;gap:8px;margin-top:14px}
.cfo .chatbar input{flex:1;font-family:var(--sans);font-size:14px;border:1px solid var(--line);
  border-radius:11px;padding:12px 14px;background:#fff}
.cfo .chatbar input:focus{outline:2px solid var(--emerald);outline-offset:-1px;border-color:transparent}
.cfo .send{background:var(--ink);color:#fff;border:none;border-radius:11px;padding:0 18px;font-weight:600;font-size:14px;cursor:pointer}
.cfo .send:disabled{opacity:.5;cursor:default}
.cfo .chips{display:flex;gap:8px;flex-wrap:wrap;margin-top:12px}
.cfo .chip{font-size:12px;border:1px solid var(--line);background:#fff;border-radius:999px;padding:7px 12px;cursor:pointer;color:var(--ink-soft)}
.cfo .chip:hover{border-color:var(--emerald);color:var(--emerald)}
.cfo .typing{font-size:13px;color:var(--ink-soft);font-style:italic}
.cfo .save{font-size:11px;color:var(--ink-soft);margin-top:10px}

.cfo .mitem{border:1px solid var(--line);border-radius:11px;padding:12px;margin-top:10px}
.cfo .mitem .mhead{display:flex;gap:8px;align-items:center}
.cfo .mitem .mhead input{flex:1}
.cfo .mitem .mgrid{display:grid;grid-template-columns:repeat(4,1fr);gap:8px;margin-top:10px}
.cfo .mitem .mf label{display:block;font-size:9px;letter-spacing:.06em;text-transform:uppercase;color:var(--ink-soft);margin-bottom:3px}
.cfo .mitem .mf input{font-family:var(--mono);font-size:13px;width:100%;border:1px solid var(--line);border-radius:7px;padding:7px 6px;text-align:center;font-variant-numeric:tabular-nums}
.cfo .mtable{width:100%;border-collapse:collapse;margin-top:14px;font-size:13px}
.cfo .mtable th{text-align:left;font-size:10px;letter-spacing:.08em;text-transform:uppercase;color:var(--ink-soft);font-weight:600;padding:8px 6px;border-bottom:1px solid var(--line)}
.cfo .mtable td{padding:10px 6px;border-bottom:1px solid var(--line)}
.cfo .mtable td.v{text-align:right;font-family:var(--mono);font-variant-numeric:tabular-nums;white-space:nowrap}
.cfo .quad{display:inline-block;font-size:11px;font-weight:600;padding:2px 8px;border-radius:999px;color:#fff}
.cfo .qgrid{display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-top:14px}
.cfo .qcard{border:1px solid var(--line);border-radius:11px;padding:12px}
.cfo .qcard .qn{font-weight:600;font-size:13px;display:flex;align-items:center;gap:7px}
.cfo .qcard .qd{font-size:11px;color:var(--ink-soft);margin-top:5px;line-height:1.4}

.cfo .advsel{display:flex;gap:8px;overflow-x:auto;margin:14px 0 4px;padding-bottom:4px}
.cfo .advb{flex:0 0 auto;display:flex;align-items:center;gap:7px;border:1px solid var(--line);background:#fff;border-radius:999px;padding:7px 13px;cursor:pointer;font-size:13px;font-weight:500;color:var(--ink-soft);white-space:nowrap}
.cfo .advb .ad{width:9px;height:9px;border-radius:50%;display:inline-block}
.cfo .advb.on{color:#fff;border-color:transparent}
.cfo .who{font-size:10px;font-weight:600;letter-spacing:.05em;text-transform:uppercase;margin:0 0 3px 3px}
.cfo .msg.dec{border:2px solid var(--ink);background:#fff;color:var(--ink)}
.cfo .msg.dec .dech{font-family:var(--serif);font-size:14px;font-weight:600;margin-bottom:6px;color:var(--emerald)}

.cfo .empty{font-size:14px;color:var(--ink-soft);background:var(--emerald-soft);border-radius:11px;padding:18px;line-height:1.5;margin-top:12px}
.cfo .hsum{font-family:var(--mono);font-size:12px;color:var(--ink-soft)}
.cfo .hcard{border:1px solid var(--line);border-radius:12px;padding:14px;margin-top:12px}
.cfo .hhead{display:flex;justify-content:space-between;align-items:center}
.cfo .hdate{font-family:var(--mono);font-size:11px;color:var(--ink-soft);text-transform:uppercase;letter-spacing:.06em}
.cfo .hq{font-size:13px;margin-top:8px;color:var(--ink-soft)}
.cfo .hdec{font-size:14px;margin-top:8px;white-space:pre-wrap;line-height:1.5}
.cfo .status{display:flex;gap:6px;margin-top:12px}
.cfo .pill{font-size:12px;font-weight:500;border:1px solid var(--line);background:#fff;color:var(--ink-soft);border-radius:999px;padding:6px 12px;cursor:pointer}
.cfo .pill.on.pendente{background:var(--gold);color:#fff;border-color:transparent}
.cfo .pill.on.feito{background:var(--emerald);color:#fff;border-color:transparent}
.cfo .pill.on.descartado{background:var(--clay);color:#fff;border-color:transparent}
.cfo .notes{width:100%;margin-top:10px;border:1px solid var(--line);border-radius:9px;padding:9px 11px;font-family:var(--sans);font-size:13px;resize:vertical;min-height:42px;background:#fff}
.cfo .notes:focus{outline:2px solid var(--emerald);outline-offset:-1px;border-color:transparent}
.cfo .savebtn{margin-top:10px;font-size:12px;font-weight:600;color:#fff;background:var(--ink);border:none;border-radius:8px;padding:7px 12px;cursor:pointer}
.cfo .savedtag{margin-top:10px;font-size:12px;font-weight:600;color:var(--emerald)}

.cfo .filebtn{display:inline-block;margin-top:14px;font-size:14px;font-weight:600;color:#fff;background:var(--ink);border-radius:10px;padding:12px 18px;cursor:pointer}
.cfo .imperr{margin-top:14px;background:var(--clay-soft);color:var(--clay);border-radius:10px;padding:12px 14px;font-size:13px}
.cfo .imprev{margin-top:16px;border:1px solid var(--line);border-radius:12px;padding:14px;background:#fff}
.cfo .impres{font-size:14px;line-height:1.5;background:var(--emerald-soft);border-radius:9px;padding:12px;color:var(--ink)}
.cfo .impcount{display:flex;gap:14px;flex-wrap:wrap;margin:12px 0;font-size:12px;color:var(--ink-soft)}
.cfo .impcount b{font-family:var(--mono);color:var(--ink)}

.cfo .top{border-bottom:1px solid var(--line);box-shadow:0 2px 0 var(--yellow)}
.cfo .brand{align-items:center}
.cfo .logo{width:40px;height:40px;border-radius:10px;object-fit:cover;box-shadow:0 1px 3px rgba(28,24,20,.18);flex:0 0 auto}
.cfo .mark{color:var(--ink)}

.cfo .topin{position:relative}
.cfo .logout{position:absolute;top:14px;right:16px;font-size:12px;font-weight:600;color:var(--ink);background:var(--yellow);border:none;border-radius:8px;padding:7px 12px;cursor:pointer}
.cfo .logout:hover{filter:brightness(.96)}
.cfo .disc{font-size:11px;color:var(--ink-soft);margin-top:24px;text-align:center;line-height:1.5;border-top:1px solid var(--line);padding-top:18px}
`;

/* ============================ helpers ============================ */
const MESES = ["Jan","Fev","Mar","Abr","Mai","Jun","Jul","Ago","Set","Out","Nov","Dez"];
const BRL = (n) => (isFinite(n)?n:0).toLocaleString("pt-BR",{style:"currency",currency:"BRL",maximumFractionDigits:0});
const PCT = (n) => `${(isFinite(n)?n:0).toFixed(1)}%`;
const sum = (arr) => arr.reduce((a,b)=>a+(Number(b.valor)||0),0);
const clean = (v)=>v.replace(/[^\d.-]/g,"");

const DEFAULTS = {
  receitas:[{nome:"Vendas de produtos",valor:50000},{nome:"Serviços",valor:15000}],
  fixos:[{nome:"Aluguel",valor:8000},{nome:"Folha de pagamento",valor:22000},{nome:"Software e ferramentas",valor:1500}],
  custoVarPct:30, imposto:6, caixaInicial:40000, crescimento:4,
  sazon:[100,100,100,100,100,100,100,100,100,100,100,100],
  cardapio:[
    {nome:"X-Burger Especial",preco:32,custo:11,qtd:320,conc:30},
    {nome:"Combo Família",preco:79,custo:34,qtd:90,conc:85},
    {nome:"Batata Frita G",preco:18,custo:5,qtd:210,conc:16},
    {nome:"Milkshake",preco:22,custo:7,qtd:70,conc:20},
    {nome:"Refrigerante Lata",preco:8,custo:3,qtd:280,conc:7},
  ],
};


const QUAD_META = {
  Estrela:{cor:"#E0900E",desc:"Vende muito e lucra bem. Destaque no topo do cardápio e mantenha."},
  Cavalo:{cor:"#B98A2E",desc:"Vende muito mas lucra pouco. Suba o preço com cuidado ou reduza o custo."},
  Enigma:{cor:"#1C1814",desc:"Lucra bem mas vende pouco. Dê destaque, foto melhor ou combo."},
  Abacaxi:{cor:"#8A1F22",desc:"Vende pouco e lucra pouco. Repense a receita, o preço ou remova."},
};
function ScatterTip({active,payload}){
  if(!active||!payload||!payload.length) return null;
  const p=payload[0].payload;
  return (
    <div style={{background:"#fff",border:"1px solid #DAE1DB",borderRadius:10,padding:"8px 10px",fontFamily:"IBM Plex Mono",fontSize:12}}>
      <div style={{fontWeight:600}}>{p.nome}</div>
      <div style={{color:QUAD_META[p.quad].cor,fontWeight:600}}>{p.quad}</div>
      <div>margem {BRL(p.margem)}/un · {p.pop.toFixed(0)}% das vendas</div>
    </div>
  );
}

const BASE="Responda em português do Brasil, de forma prática e acionável, em no máximo ~120 palavras, sem markdown pesado. Use SEMPRE os números reais da loja. Quando fizer sentido, lembre de forma muito breve que você é apoio e não substitui um profissional formal. Se houver decisões anteriores no contexto, considere-as: não repita o que já foi descartado e acompanhe o que está pendente.";
const ADVISORS=[
  {id:"cfo",nome:"CFO",cor:"#E0900E",persona:"Você é o CFO da loja. Pense em margem de contribuição, lucro líquido, fluxo de caixa, ponto de equilíbrio e risco. Diga se a decisão cabe no caixa e qual o impacto financeiro concreto."},
  {id:"ifood",nome:"Gestor iFood",cor:"#C03A2B",persona:"Você é um gestor experiente de iFood. Pense em engenharia de cardápio, relevância e ranking no app, comissões e taxas, promoções, qualidade das fotos, avaliações e tempo de entrega. Diga o que destacar, ajustar de preço ou pausar no iFood, comparando com os concorrentes informados."},
  {id:"99food",nome:"Gestor 99Food",cor:"#D08A1E",persona:"Você é um gestor de 99Food. Pense no canal 99Food: comissões e cupons da plataforma, posicionamento frente ao iFood e quando vale priorizar um canal ou operar nos dois. A presença do 99Food varia por cidade, então seja realista e sugira confirmar a cobertura na região."},
  {id:"burger",nome:"Gestor Hambúrguer",cor:"#8A5A2B",persona:"Você é um gestor de operação de delivery de hambúrguer. Pense em combos, ticket médio, tempo de preparo, embalagem que mantém o lanche bom até a entrega, itens que viajam bem ou mal e padronização da cozinha."},
  {id:"mkt",nome:"Gestor Marketing",cor:"#8A1F22",persona:"Você é um gestor de marketing de delivery. Pense em atrair e reter clientes: redes sociais, fotos do cardápio, cupons inteligentes, fidelização, recompra e aumento de ticket. Priorize ações de baixo custo e retorno rápido."},
  {id:"ops",nome:"Gestor Operações",cor:"#3D3A36",persona:"Você é um gestor de operações e cozinha de delivery. Pense em tempo de preparo e gargalos, padronização de receitas (ficha técnica), controle de estoque e desperdício (impacto no CMV), escala da equipe nos horários de pico e capacidade máxima de pedidos sem perder qualidade nem estourar o tempo de entrega."},
];
const DIRETOR={id:"diretor",nome:"Decisão recomendada",cor:"#1C1814",persona:"Você é o diretor e dono da loja, decidindo com base nos pareceres do seu conselho. Pese tudo, resolva conflitos entre os especialistas e dê UMA recomendação final clara e priorizada: o que fazer primeiro, o que fazer depois e o que evitar. Seja decisivo e específico, em até ~170 palavras, em português do Brasil."};

export default function App({ onLogout, userEmail }={}){
  const [tab,setTab]=useState("dados");
  const [d,setD]=useState(DEFAULTS);
  const [loaded,setLoaded]=useState(false);
  const [saved,setSaved]=useState(false);

  const [pessReceita,setPessReceita]=useState(20);
  const [pessCusto,setPessCusto]=useState(10);
  const [otimReceita,setOtimReceita]=useState(20);
  const [otimCusto,setOtimCusto]=useState(8);

  const [msgs,setMsgs]=useState([]);
  const [input,setInput]=useState("");
  const [thinking,setThinking]=useState(false);
  const [advisor,setAdvisor]=useState("mesa");
  const [historico,setHistorico]=useState([]);
  const [histLoaded,setHistLoaded]=useState(false);
  const [imp,setImp]=useState({status:"idle",resumo:"",dados:null,fileName:"",erro:"",source:""});
  const [lancamentos,setLancamentos]=useState([]);
  const [lancLoaded,setLancLoaded]=useState(false);
  const [lanc,setLanc]=useState({status:"idle",resumo:"",erro:"",fileName:""});
  const [notaTxt,setNotaTxt]=useState("");
  const chatEnd=useRef(null);

  useEffect(()=>{(async()=>{
    try{const r=await storage.get("cfo:inputs");
      if(r&&r.value){const p=JSON.parse(r.value); setD({...DEFAULTS,...p});}}catch(e){}
    setLoaded(true);
  })();},[]);

  useEffect(()=>{ if(!loaded)return;
    const t=setTimeout(async()=>{
      try{await storage.set("cfo:inputs",JSON.stringify(d));setSaved(true);setTimeout(()=>setSaved(false),1500);}catch(e){}
    },600); return()=>clearTimeout(t);
  },[d,loaded]);

  useEffect(()=>{chatEnd.current?.scrollIntoView({behavior:"smooth"});},[msgs,thinking]);

  useEffect(()=>{(async()=>{
    try{const r=await storage.get("cfo:historico"); if(r&&r.value) setHistorico(JSON.parse(r.value));}catch(e){}
    setHistLoaded(true);
  })();},[]);
  useEffect(()=>{ if(!histLoaded)return;
    (async()=>{try{await storage.set("cfo:historico",JSON.stringify(historico));}catch(e){}})();
  },[historico,histLoaded]);

  useEffect(()=>{(async()=>{
    try{const r=await storage.get("cfo:lancamentos"); if(r&&r.value) setLancamentos(JSON.parse(r.value));}catch(e){}
    setLancLoaded(true);
  })();},[]);
  useEffect(()=>{ if(!lancLoaded)return;
    (async()=>{try{await storage.set("cfo:lancamentos",JSON.stringify(lancamentos));}catch(e){}})();
  },[lancamentos,lancLoaded]);

  /* ---- modelo ---- */
  const m=useMemo(()=>{
    const receita=sum(d.receitas);
    const fixo=sum(d.fixos);
    const cvPct=Number(d.custoVarPct)||0;
    const impPct=Number(d.imposto)||0;
    const custoVar=receita*(cvPct/100);
    const mc=receita-custoVar;
    const mcPct=receita?(mc/receita)*100:0;
    const ebit=mc-fixo;
    const imposto=receita*(impPct/100);
    const lucro=ebit-imposto;
    const margemPct=receita?(lucro/receita)*100:0;
    const breakeven=mcPct?(fixo)/((mcPct-impPct)/100):0;
    const caixa0=Number(d.caixaInicial)||0;
    const runway=lucro<0?caixa0/Math.abs(lucro):Infinity;
    return {receita,fixo,custoVar,mc,mcPct,ebit,imposto,lucro,margemPct,breakeven,caixa0,runway,cvPct,impPct};
  },[d]);

  const proj=useMemo(()=>{
    const g=(Number(d.crescimento)||0)/100;
    let caixa=m.caixa0; const out=[];
    for(let i=0;i<12;i++){
      const s=(Number(d.sazon[i])||100)/100;
      const rev=m.receita*Math.pow(1+g,i)*s;
      const cv=rev*(m.cvPct/100);
      const imp=rev*(m.impPct/100);
      const lucro=rev-cv-m.fixo-imp;
      caixa+=lucro;
      out.push({mes:MESES[i],receita:Math.round(rev),lucro:Math.round(lucro),caixa:Math.round(caixa)});
    }
    return out;
  },[d,m]);

  const cenarios=useMemo(()=>{
    const g=(Number(d.crescimento)||0)/100;
    const run=(revMult,fixoMult)=>{
      let caixa=m.caixa0;
      for(let i=0;i<12;i++){
        const s=(Number(d.sazon[i])||100)/100;
        const rev=m.receita*revMult*Math.pow(1+g,i)*s;
        const cv=rev*(m.cvPct/100);
        const imp=rev*(m.impPct/100);
        caixa+=rev-cv-m.fixo*fixoMult-imp;
      }
      return Math.round(caixa);
    };
    return [
      {nome:"Pessimista",caixa:run(1-pessReceita/100,1+pessCusto/100),cor:"#8A1F22"},
      {nome:"Base",caixa:run(1,1),cor:"#1C1814"},
      {nome:"Otimista",caixa:run(1+otimReceita/100,1-otimCusto/100),cor:"#E0900E"},
    ];
  },[d,m,pessReceita,pessCusto,otimReceita,otimCusto]);

  const menu=useMemo(()=>{
    const items=d.cardapio.map(it=>{
      const preco=Number(it.preco)||0,custo=Number(it.custo)||0,qtd=Number(it.qtd)||0,conc=Number(it.conc)||0;
      const margem=preco-custo;
      const margemPct=preco?margem/preco*100:0;
      const receita=preco*qtd, lucro=margem*qtd;
      const vsConc=conc?(preco-conc)/conc*100:null;
      return {...it,preco,custo,qtd,conc,margem,margemPct,receita,lucro,vsConc};
    });
    const totQtd=items.reduce((a,b)=>a+b.qtd,0)||1;
    const avgMargem=items.length?items.reduce((a,b)=>a+b.margem,0)/items.length:0;
    const avgPop=items.length?100/items.length:0;
    items.forEach(it=>{
      it.pop=it.qtd/totQtd*100;
      const altaPop=it.pop>=avgPop, altaMargem=it.margem>=avgMargem;
      it.quad=altaPop&&altaMargem?"Estrela":altaPop?"Cavalo":altaMargem?"Enigma":"Abacaxi";
      it.cor=QUAD_META[it.quad].cor;
    });
    const lucroTotal=items.reduce((a,b)=>a+b.lucro,0);
    const receitaTotal=items.reduce((a,b)=>a+b.receita,0);
    const ticket=totQtd?receitaTotal/totQtd:0;
    const maisLucrativo=items.slice().sort((a,b)=>b.lucro-a.lucro)[0];
    const repensar=items.filter(i=>i.quad==="Abacaxi").sort((a,b)=>a.lucro-b.lucro)[0];
    const estrela=items.filter(i=>i.quad==="Estrela").sort((a,b)=>b.lucro-a.lucro)[0];
    return {items,totQtd,avgMargem,avgPop,lucroTotal,receitaTotal,ticket,maisLucrativo,repensar,estrela};
  },[d]);

  const caixa=useMemo(()=>{
    const num=(x)=>Number(x)||0;
    const ent=lancamentos.filter(l=>l.tipo==="entrada").reduce((a,b)=>a+num(b.valor),0);
    const sai=lancamentos.filter(l=>l.tipo==="saida").reduce((a,b)=>a+num(b.valor),0);
    const cats={};
    lancamentos.filter(l=>l.tipo==="saida").forEach(l=>{const c=l.categoria||"Outros"; cats[c]=(cats[c]||0)+num(l.valor);});
    const porCat=Object.entries(cats).map(([nome,valor])=>({nome,valor:Math.round(valor)})).sort((a,b)=>b.valor-a.valor);
    return {ent,sai,saldo:ent-sai,porCat};
  },[lancamentos]);

  const setItem=(i,field,v)=>setD((s)=>{
    const list=s.cardapio.map((it,idx)=>idx===i?{...it,[field]:field==="nome"?v:clean(v)}:it);
    return {...s,cardapio:list};
  });
  const addCardItem=()=>setD((s)=>({...s,cardapio:[...s.cardapio,{nome:"Novo item",preco:0,custo:0,qtd:0,conc:0}]}));
  const rmCardItem=(i)=>setD((s)=>({...s,cardapio:s.cardapio.filter((_,idx)=>idx!==i)}));

  const setList=(key,i,field,v)=>setD((s)=>{
    const list=s[key].map((it,idx)=>idx===i?{...it,[field]:field==="valor"?clean(v):v}:it);
    return {...s,[key]:list};
  });
  const addItem=(key,nome)=>setD((s)=>({...s,[key]:[...s[key],{nome,valor:0}]}));
  const rmItem=(key,i)=>setD((s)=>({...s,[key]:s[key].filter((_,idx)=>idx!==i)}));
  const setSazon=(i,v)=>setD((s)=>{const a=[...s.sazon];a[i]=clean(v);return{...s,sazon:a};});

  const snapshot=()=>`Dados financeiros (mensais, R$):
- Receita total: ${Math.round(m.receita)} | Fontes: ${d.receitas.map(r=>`${r.nome}=${r.valor}`).join("; ")}
- Custos fixos: ${d.fixos.map(c=>`${c.nome}=${c.valor}`).join("; ")} (total ${Math.round(m.fixo)})
- Custo variável: ${m.cvPct}% (${Math.round(m.custoVar)}) | Impostos: ${m.impPct}% (${Math.round(m.imposto)})
- Margem de contribuição: ${Math.round(m.mc)} (${m.mcPct.toFixed(1)}%)
- Resultado operacional (EBIT): ${Math.round(m.ebit)} | Lucro líquido: ${Math.round(m.lucro)} (margem ${m.margemPct.toFixed(1)}%)
- Ponto de equilíbrio: ${Math.round(m.breakeven)} | Caixa inicial: ${m.caixa0} | Crescimento: ${d.crescimento}%/mês
- Sazonalidade (% por mês Jan-Dez): ${d.sazon.join(",")}
- Caixa projetado em 12m: ${proj[11]?.caixa} | Runway: ${isFinite(m.runway)?m.runway.toFixed(1)+" meses":"n/a (lucrativo)"}
CARDÁPIO (engenharia de cardápio). Ticket médio: ${Math.round(menu.ticket)}. Itens:
${menu.items.map(it=>`- ${it.nome}: preço ${it.preco}, custo ${it.custo}, ${it.qtd} un/mês, margem ${Math.round(it.margem)}/un (${it.margemPct.toFixed(0)}%), lucro ${Math.round(it.lucro)}/mês, classificação ${it.quad}${it.conc?`, concorrente cobra ${it.conc} (você está ${it.vsConc>=0?"+":""}${it.vsConc.toFixed(0)}%)`:""}`).join("\n")}
Quadrantes: Estrela=vende muito+lucra muito; Cavalo=vende muito+lucra pouco; Enigma=vende pouco+lucra muito; Abacaxi=vende pouco+lucra pouco.\nLIVRO-CAIXA (lançamentos do dono). Entradas: ${Math.round(caixa.ent)}, Saídas: ${Math.round(caixa.sai)}, Saldo: ${Math.round(caixa.saldo)}. Saídas por categoria: ${caixa.porCat.map(c=>c.nome+"="+c.valor).join("; ")||"nenhuma"}.`;

  const fmtDate=(iso)=>{try{return new Date(iso).toLocaleDateString("pt-BR",{day:"2-digit",month:"short",year:"numeric"});}catch(e){return iso;}};
  const rmHist=(id)=>setHistorico(h=>h.filter(x=>x.id!==id));
  const setHistStatus=(id,st)=>setHistorico(h=>h.map(x=>x.id===id?{...x,status:st}:x));
  const setHistNotes=(id,nt)=>setHistorico(h=>h.map(x=>x.id===id?{...x,notas:nt}:x));
  const saveDecision=(i,pergunta,text)=>{
    const entry={id:Date.now()+":"+Math.random().toString(36).slice(2,7),data:new Date().toISOString(),pergunta:pergunta||"(mesa redonda)",decisao:text,status:"pendente",notas:""};
    setHistorico(h=>[entry,...h]);
    setMsgs(prev=>prev.map((mm,idx)=>idx===i?{...mm,saved:true}:mm));
    setTab("historico");
  };

  const fileToBase64=(file)=>new Promise((res,rej)=>{const r=new FileReader();r.onload=()=>res(String(r.result).split(",")[1]);r.onerror=()=>rej(new Error("Falha ao ler o arquivo"));r.readAsDataURL(file);});
  const rowsToText=(rows)=>rows.slice(0,120).map(r=>(Array.isArray(r)?r:Object.values(r)).join(" | ")).join("\n");
  const parseNum=(v)=>{ if(v==null) return 0; let str=String(v).replace(/[^\d.,-]/g,"").trim(); if(!str) return 0; if(str.includes(".")&&str.includes(",")) str=str.replace(/\./g,"").replace(",","."); else if(str.includes(",")) str=str.replace(",","."); const n=parseFloat(str); return isNaN(n)?0:n; };
  const aggregate=(headers,data,map)=>{
    const idx=(k)=>{const v=map[k]; if(v==null) return -1; if(typeof v==="number") return v; return headers.findIndex(h=>String(h).toLowerCase().trim()===String(v).toLowerCase().trim());};
    const ni=idx("item"), qi=idx("quantidade"), pi=idx("preco_unitario"), ti=idx("total");
    if(ni<0) return null;
    const acc=new Map();
    data.forEach(row=>{
      const nome=String(row[ni]||"").trim(); if(!nome) return;
      const q=qi>=0?parseNum(row[qi]):1;
      const total=ti>=0?parseNum(row[ti]):(pi>=0?parseNum(row[pi])*q:0);
      const e=acc.get(nome)||{nome,qtd:0,receita:0};
      e.qtd+=q||0; e.receita+=total||0; acc.set(nome,e);
    });
    return Array.from(acc.values()).map(e=>({nome:e.nome,qtd:Math.round(e.qtd),preco:e.qtd?Number((e.receita/e.qtd).toFixed(2)):0,receita:Math.round(e.receita)}));
  };
  const aggToText=(items,n)=>`Relatório agregado de ${n} linhas, somado por item:\nItem | Quantidade vendida | Preço médio (R$) | Receita total (R$)\n`+items.map(i=>`${i.nome} | ${i.qtd} | ${i.preco} | ${i.receita}`).join("\n");
  const onFile=async(file)=>{
    if(!file) return;
    setImp({status:"reading",resumo:"",dados:null,fileName:file.name,erro:"",source:""});
    try{
      const name=file.name.toLowerCase();
      if(name.endsWith(".pdf")){
        const res=await fetch("/api/import",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({kind:"pdf",data:await fileToBase64(file),source:"pdf"})});
        const data=await res.json();
        if(data.error){ setImp(s=>({...s,status:"error",erro:data.error})); return; }
        setImp(s=>({...s,status:"done",resumo:data.resumo||"Arquivo lido.",dados:data.dados||{},source:"PDF lido pelo Claude"}));
        return;
      }
      let rows;
      if(name.endsWith(".csv")){ rows=Papa.parse(await file.text(),{skipEmptyLines:true}).data; }
      else if(name.endsWith(".xlsx")||name.endsWith(".xls")){ const wb=XLSX.read(await file.arrayBuffer()); rows=XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{header:1}); }
      else { setImp(s=>({...s,status:"error",erro:"Formato não suportado. Use CSV, Excel ou PDF."})); return; }
      const headers=rows[0]||[]; const data=rows.slice(1).filter(r=>r&&r.length);
      let content, source;
      if(data.length<=150){
        content=rowsToText(rows); source=`planilha (${data.length} linhas)`;
      } else {
        const legend="Colunas (índice=nome): "+headers.map((h,i)=>`${i}=${h}`).join(" | ");
        const sample=legend+"\nAmostra de linhas:\n"+data.slice(0,25).map(r=>r.join(" | ")).join("\n");
        let map={};
        try{ const mr=await fetch("/api/import",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({kind:"map",content:sample})}); const mj=await mr.json(); map=(mj&&mj.colunas)||{}; }catch(_){}
        const items=aggregate(headers,data,map);
        if(items&&items.length){ content=aggToText(items,data.length); source=`agregado: ${data.length} linhas reunidas em ${items.length} itens`; }
        else { content=rowsToText(rows); source=`planilha (1ªs 120 de ${data.length} linhas)`; }
      }
      const res=await fetch("/api/import",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({kind:"text",content,source})});
      const dd=await res.json();
      if(dd.error){ setImp(s=>({...s,status:"error",erro:dd.error})); return; }
      setImp(s=>({...s,status:"done",resumo:dd.resumo||"Arquivo lido.",dados:dd.dados||{},source}));
    }catch(e){ setImp(s=>({...s,status:"error",erro:String(e?.message||e)})); }
  };
  const mergeBy=(cur,inc,fields)=>{
    const map=new Map(cur.map(x=>[String(x.nome).toLowerCase(),{...x}]));
    inc.forEach(it=>{const k=String(it.nome||"").toLowerCase(); if(!k)return; const e=map.get(k)||{nome:it.nome}; fields.forEach(fld=>{if(it[fld]!=null&&it[fld]!=="")e[fld]=it[fld];}); map.set(k,e);});
    return Array.from(map.values());
  };
  const mergeCardapio=(cur,inc)=>{
    const map=new Map(cur.map(x=>[String(x.nome).toLowerCase(),{...x}]));
    inc.forEach(it=>{const k=String(it.nome||"").toLowerCase(); if(!k)return; const e=map.get(k)||{nome:it.nome,preco:0,custo:0,qtd:0,conc:0}; if(it.preco!=null&&it.preco!=="")e.preco=it.preco; if(it.qtd!=null&&it.qtd!=="")e.qtd=it.qtd; if(it.custo!=null&&it.custo!=="")e.custo=it.custo; map.set(k,e);});
    return Array.from(map.values());
  };
  const applyImport=()=>{
    const di=imp.dados; if(!di)return;
    setD(s=>{
      const n={...s};
      if(Array.isArray(di.receitas)&&di.receitas.length) n.receitas=mergeBy(s.receitas,di.receitas,["valor"]);
      if(Array.isArray(di.fixos)&&di.fixos.length) n.fixos=mergeBy(s.fixos,di.fixos,["valor"]);
      if(Array.isArray(di.cardapio)&&di.cardapio.length) n.cardapio=mergeCardapio(s.cardapio,di.cardapio);
      if(di.custoVarPct!=null&&di.custoVarPct!=="") n.custoVarPct=di.custoVarPct;
      if(di.imposto!=null&&di.imposto!=="") n.imposto=di.imposto;
      if(di.caixaInicial!=null&&di.caixaInicial!=="") n.caixaInicial=di.caixaInicial;
      return n;
    });
    setImp(s=>({...s,status:"applied"}));
    setTab("analise");
  };

  const addLancamentos=(list)=>{
    if(!Array.isArray(list)||!list.length) return 0;
    const novos=list.filter(l=>l&&(Number(l.valor)||0)>0).map(l=>({
      id:Date.now()+":"+Math.random().toString(36).slice(2,6),
      data:l.data||"", descricao:l.descricao||"(sem descrição)",
      valor:Number(l.valor)||0, tipo:l.tipo==="entrada"?"entrada":"saida",
      categoria:l.categoria||"Outros",
    }));
    if(novos.length) setLancamentos(p=>[...novos,...p]);
    return novos.length;
  };
  const rmLanc=(id)=>setLancamentos(p=>p.filter(l=>l.id!==id));
  const postLedger=async(payload)=>{
    const res=await fetch("/api/ledger",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify(payload)});
    return res.json();
  };
  const onLancFile=async(file)=>{
    if(!file) return;
    setLanc({status:"reading",resumo:"",erro:"",fileName:file.name});
    try{
      const name=file.name.toLowerCase(); const type=file.type||""; let payload;
      if(type.startsWith("image/")||/\.(jpe?g|png|webp)$/.test(name)){
        payload={kind:"image",data:await fileToBase64(file),media_type:type||"image/jpeg"};
      }else if(name.endsWith(".pdf")){
        payload={kind:"pdf",data:await fileToBase64(file)};
      }else if(name.endsWith(".csv")){
        payload={kind:"text",content:rowsToText(Papa.parse(await file.text(),{skipEmptyLines:true}).data)};
      }else if(name.endsWith(".xlsx")||name.endsWith(".xls")){
        const wb=XLSX.read(await file.arrayBuffer());
        payload={kind:"text",content:rowsToText(XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{header:1}))};
      }else{ setLanc({status:"error",resumo:"",erro:"Formato não suportado. Use foto, PDF, CSV ou Excel.",fileName:file.name}); return; }
      const data=await postLedger(payload);
      if(data.error){ setLanc(s=>({...s,status:"error",erro:data.error})); return; }
      const n=addLancamentos(data.lancamentos);
      setLanc(s=>({...s,status:"done",resumo:(data.resumo||"Lido.")+(n?` (${n} lançamento(s) adicionado(s))`:" — nada reconhecido")}));
    }catch(e){ setLanc(s=>({...s,status:"error",erro:String(e?.message||e)})); }
  };
  const onLancNota=async()=>{
    const t=notaTxt.trim(); if(!t) return;
    setLanc({status:"reading",resumo:"",erro:"",fileName:"nota digitada"});
    try{
      const data=await postLedger({kind:"text",content:t});
      if(data.error){ setLanc(s=>({...s,status:"error",erro:data.error})); return; }
      const n=addLancamentos(data.lancamentos); setNotaTxt("");
      setLanc(s=>({...s,status:"done",resumo:(data.resumo||"Lido.")+(n?` (${n} lançamento(s))`:" — nada reconhecido")}));
    }catch(e){ setLanc(s=>({...s,status:"error",erro:String(e?.message||e)})); }
  };

  const whoMeta=(id)=>id==="diretor"?DIRETOR:(ADVISORS.find(a=>a.id===id)||{nome:"Consultor",cor:"#1C1814"});
  const histStr=(hist)=>hist.map(mm=>mm.role==="user"?`Dono: ${mm.text}`:`[${whoMeta(mm.who).nome}]: ${mm.text}`).join("\n");
  const histDecisoesStr=()=>historico.slice(0,8).map(h=>`- [${h.status}] ${fmtDate(h.data)} — Pergunta: ${h.pergunta}. Recomendação: ${(h.decisao||"").slice(0,280)}${h.notas?` | Anotações do dono: ${h.notas}`:""}`).join("\n");
  const chipsFor=(id)=>({
    mesa:["O que devo priorizar este mês?","Investir em anúncio ou baixar preço?","Como aumentar o lucro sem perder clientes?"],
    cfo:["Estou em risco de ficar sem caixa?","Qual meu maior problema financeiro?"],
    ifood:["Qual item destacar no iFood?","Meus preços estão competitivos?"],
    "99food":["Vale a pena entrar no 99Food?","iFood ou 99Food: onde focar?"],
    burger:["Que combo cria pra subir o ticket?","Quais itens viajam mal na entrega?"],
    mkt:["Como atrair clientes gastando pouco?","Como fazer o cliente voltar?"],
    ops:["Onde está meu gargalo na cozinha?","Como reduzir desperdício e CMV?"],
  }[id]||[]);

  const callOne=async(systemTxt,userTxt)=>{
    const res=await fetch("/api/cfo",{
      method:"POST",headers:{"Content-Type":"application/json"},
      body:JSON.stringify({system:systemTxt,messages:[{role:"user",content:userTxt}]}),
    });
    const data=await res.json();
    return (data.content||[]).map(c=>c.type==="text"?c.text:"").filter(Boolean).join("\n").trim();
  };

  const ask=async(question)=>{
    const q=question.trim(); if(!q||thinking)return;
    const hist=msgs;
    setMsgs(prev=>[...prev,{role:"user",text:q}]); setInput(""); setThinking(true);
    const ctx=()=>`${BASE}

DADOS DA LOJA:
${snapshot()}${historico.length?`\n\nDECISÕES ANTERIORES DO CONSELHO:\n${histDecisoesStr()}`:""}${hist.length?`

HISTÓRICO DA CONVERSA:
${histStr(hist)}`:""}`;
    try{
      if(advisor==="mesa"){
        const results=await Promise.all(ADVISORS.map(async a=>({who:a.id,text:await callOne(a.persona+"\n"+ctx(),q)})));
        setMsgs(prev=>[...prev,...results.map(r=>({role:"assistant",text:r.text||"(sem resposta)",who:r.who}))]);
        const pareceres=results.map(r=>`[${whoMeta(r.who).nome}]:
${r.text}`).join("\n\n");
        const decisao=await callOne(DIRETOR.persona+"\n\nDADOS DA LOJA:\n"+snapshot()+(historico.length?"\n\nDECISÕES ANTERIORES:\n"+histDecisoesStr():""),`Pergunta do dono: ${q}

Pareceres do conselho:
${pareceres}

Dê a recomendação final, priorizada, conciliando os pontos de vista.`);
        setMsgs(prev=>[...prev,{role:"assistant",text:decisao||"(sem decisão)",who:"diretor",pergunta:q}]);
      }else{
        const a=ADVISORS.find(x=>x.id===advisor);
        const text=await callOne(a.persona+"\n"+ctx(),q);
        setMsgs(prev=>[...prev,{role:"assistant",text:text||"Não consegui responder. Tente reformular.",who:a.id}]);
      }
    }catch(e){
      setMsgs(prev=>[...prev,{role:"assistant",text:"Erro de conexão ao consultar o conselho. Tente novamente.",who:advisor==="mesa"?"diretor":advisor}]);
    }finally{setThinking(false);}
  };

  const feitas=historico.filter(h=>h.status==="feito").length;
  const pend=historico.filter(h=>h.status==="pendente").length;
  const tickers=[
    {lbl:"Caixa em 12m",val:BRL(proj[11]?.caixa),pos:(proj[11]?.caixa||0)>=m.caixa0},
    {lbl:"Lucro líquido/mês",val:BRL(m.lucro),pos:m.lucro>=0},
    {lbl:"Margem líquida",val:PCT(m.margemPct),pos:m.margemPct>=0},
    {lbl:"Equilíbrio",val:BRL(m.breakeven),pos:m.receita>=m.breakeven},
  ];

  const dreRows=[
    {l:"Receita bruta",v:m.receita,p:100,k:"r"},
    {l:"(–) Custos variáveis",v:-m.custoVar,p:-m.cvPct,k:"s"},
    {l:"= Margem de contribuição",v:m.mc,p:m.mcPct,k:"t"},
    {l:"(–) Custos fixos",v:-m.fixo,p:m.receita?-(m.fixo/m.receita*100):0,k:"s"},
    {l:"= Resultado operacional (EBIT)",v:m.ebit,p:m.receita?(m.ebit/m.receita*100):0,k:"t"},
    {l:"(–) Impostos",v:-m.imposto,p:-m.impPct,k:"s"},
    {l:"= Lucro líquido",v:m.lucro,p:m.margemPct,k:"tf"},
  ];

  return (
    <div className="cfo">
      <style>{CSS}</style>

      <header className="top">
        <div className="topin">
          <div className="brand">
            <img src="/umah-logo.jpg" alt="umah" className="logo"/>
            <span className="mark">umah</span>
            <span className="tagline">painel da loja</span>
          </div>
          {onLogout&&<button className="logout" onClick={onLogout} title={userEmail||""}>Sair</button>}
          <div className="ticker">
            {tickers.map(t=>(
              <div className="tick" key={t.lbl}>
                <div className="lbl">{t.lbl}</div>
                <div className={`val ${t.pos?"pos":"neg"}`}>{t.val}</div>
              </div>
            ))}
          </div>
          <nav className="tabs">
            {[["dados","Dados"],["importar","Importar"],["lancamentos","Lançamentos"],["analise","Análise"],["dre","DRE"],["cenarios","Cenários"],["cardapio","Cardápio"],["conselho","Conselho"],["historico","Histórico"]].map(([id,label])=>(
              <button key={id} className={`tab ${tab===id?"on":""}`} onClick={()=>setTab(id)}>{label}</button>
            ))}
          </nav>
        </div>
      </header>

      <main className="wrap">
        {tab==="dados"&&(<>
          <div className="grid2">
            <div className="card">
              <span className="eyebrow">Entradas</span>
              <h3>Receitas mensais</h3>
              <p className="sub">Quanto entra por mês, por fonte.</p>
              {d.receitas.map((r,i)=>(
                <div className="row" key={i}>
                  <input className="txt" value={r.nome} onChange={e=>setList("receitas",i,"nome",e.target.value)}/>
                  <input className="num" value={r.valor} inputMode="decimal" onChange={e=>setList("receitas",i,"valor",e.target.value)}/>
                  <button className="x" onClick={()=>rmItem("receitas",i)} aria-label="remover">×</button>
                </div>
              ))}
              <button className="add" onClick={()=>addItem("receitas","Nova fonte")}>+ Adicionar receita</button>
            </div>
            <div className="card">
              <span className="eyebrow">Saídas</span>
              <h3>Custos fixos mensais</h3>
              <p className="sub">Despesas que existem independente das vendas.</p>
              {d.fixos.map((c,i)=>(
                <div className="row" key={i}>
                  <input className="txt" value={c.nome} onChange={e=>setList("fixos",i,"nome",e.target.value)}/>
                  <input className="num" value={c.valor} inputMode="decimal" onChange={e=>setList("fixos",i,"valor",e.target.value)}/>
                  <button className="x" onClick={()=>rmItem("fixos",i)} aria-label="remover">×</button>
                </div>
              ))}
              <button className="add" onClick={()=>addItem("fixos","Nova despesa")}>+ Adicionar custo</button>
            </div>
          </div>

          <div className="card">
            <span className="eyebrow">Premissas</span>
            <h3>Variáveis do modelo</h3>
            <div className="grid2">
              <div>
                <label className="fl">Custo variável (% da receita)</label>
                <input className="num" value={d.custoVarPct} inputMode="decimal" onChange={e=>setD(s=>({...s,custoVarPct:clean(e.target.value)}))}/>
              </div>
              <div>
                <label className="fl">Impostos (% sobre faturamento)</label>
                <input className="num" value={d.imposto} inputMode="decimal" onChange={e=>setD(s=>({...s,imposto:clean(e.target.value)}))}/>
              </div>
              <div>
                <label className="fl">Crescimento mensal (%)</label>
                <input className="num" value={d.crescimento} inputMode="decimal" onChange={e=>setD(s=>({...s,crescimento:clean(e.target.value)}))}/>
              </div>
              <div>
                <label className="fl">Caixa inicial (R$)</label>
                <input className="num" value={d.caixaInicial} inputMode="decimal" onChange={e=>setD(s=>({...s,caixaInicial:clean(e.target.value)}))}/>
              </div>
            </div>
          </div>

          <div className="card">
            <span className="eyebrow">Sazonalidade</span>
            <h3>Variação por mês (%)</h3>
            <p className="sub">100 = mês normal. Ex.: dezembro forte = 130, fevereiro fraco = 80. Afeta a projeção e os cenários.</p>
            <div className="seas">
              {MESES.map((mn,i)=>(
                <div className="sc" key={mn}>
                  <div className="mn">{mn}</div>
                  <input value={d.sazon[i]} inputMode="decimal" onChange={e=>setSazon(i,e.target.value)}/>
                </div>
              ))}
            </div>
            <button className="add" style={{marginTop:14}} onClick={()=>setD(s=>({...s,sazon:[100,100,100,100,100,100,100,100,100,100,100,100]}))}>Redefinir para 100</button>
            <p className="save">{saved?"✓ salvo automaticamente":"as alterações são salvas automaticamente"}</p>
          </div>
        </>)}

        {tab==="importar"&&(
          <div className="card">
            <span className="eyebrow">Importar</span>
            <h3>Anexar relatório e preencher o painel</h3>
            <p className="sub">Aceita planilha do iFood (CSV/Excel) e PDF de extratos/notas. O Claude lê o arquivo e preenche seus dados — você revisa antes de aplicar.</p>
            <label className="filebtn">
              <input type="file" accept=".csv,.xls,.xlsx,.pdf" style={{display:"none"}} onChange={e=>onFile(e.target.files&&e.target.files[0])}/>
              📎 Escolher arquivo (CSV, Excel ou PDF)
            </label>
            {imp.fileName&&<p className="save">Arquivo: {imp.fileName}</p>}
            {imp.status==="reading"&&<p className="typing">lendo o arquivo e interpretando…</p>}
            {imp.status==="error"&&<div className="imperr">Não consegui ler: {imp.erro}</div>}
            {(imp.status==="done"||imp.status==="applied")&&imp.dados&&(
              <div className="imprev">
                <div className="impres">{imp.resumo}</div>
                {imp.source&&<p className="save" style={{marginTop:8}}>📊 {imp.source}</p>}
                <div className="impcount">
                  {imp.dados.cardapio&&imp.dados.cardapio.length?<span><b>{imp.dados.cardapio.length}</b> itens de cardápio</span>:null}
                  {imp.dados.receitas&&imp.dados.receitas.length?<span><b>{imp.dados.receitas.length}</b> fontes de receita</span>:null}
                  {imp.dados.fixos&&imp.dados.fixos.length?<span><b>{imp.dados.fixos.length}</b> custos fixos</span>:null}
                  {imp.dados.imposto!=null?<span>impostos/taxas <b>{imp.dados.imposto}%</b></span>:null}
                </div>
                {imp.status!=="applied"
                  ? <button className="add" onClick={applyImport}>✓ Aplicar ao painel</button>
                  : <p className="savedtag">✓ Aplicado! Confira nas abas Análise e Cardápio.</p>}
              </div>
            )}
            <p className="sub" style={{marginTop:16}}>O custo de cada item (CMV) e o preço dos concorrentes não vêm do iFood — preencha esses na aba Cardápio depois de importar.</p>
          </div>
        )}

        {tab==="analise"&&(<>
          <div className="kpis">
            <div className="kpi"><div className="k-lbl">Receita / mês</div><div className="k-val">{BRL(m.receita)}</div><div className="k-note">{d.receitas.length} fontes</div></div>
            <div className="kpi"><div className="k-lbl">Margem de contribuição</div><div className="k-val">{PCT(m.mcPct)}</div><div className="k-note">{BRL(m.mc)} após custos variáveis</div></div>
            <div className="kpi"><div className="k-lbl">Lucro líquido / mês</div><div className="k-val" style={{color:m.lucro>=0?"var(--emerald)":"var(--clay)"}}>{BRL(m.lucro)}</div><div className="k-note">margem {PCT(m.margemPct)}</div></div>
            <div className="kpi"><div className="k-lbl">Ponto de equilíbrio</div><div className="k-val">{BRL(m.breakeven)}</div><div className="k-note">{m.receita>=m.breakeven?"acima do break-even ✓":"abaixo do break-even"}</div></div>
          </div>
          <div className="card">
            <span className="eyebrow">Projeção · 12 meses</span>
            <h3>Caixa acumulado e lucro</h3>
            <p className="sub">Crescimento {d.crescimento}%/mês, já com sazonalidade e impostos.</p>
            <div style={{width:"100%",height:280,marginTop:8}}>
              <ResponsiveContainer>
                <LineChart data={proj} margin={{top:8,right:8,left:8,bottom:0}}>
                  <CartesianGrid stroke="#E7ECE8" vertical={false}/>
                  <XAxis dataKey="mes" tick={{fontSize:11,fontFamily:"IBM Plex Mono"}} stroke="#9AA7A0"/>
                  <YAxis tickFormatter={v=>`${Math.round(v/1000)}k`} tick={{fontSize:11,fontFamily:"IBM Plex Mono"}} stroke="#9AA7A0" width={42}/>
                  <Tooltip formatter={(v,n)=>[BRL(v),n==="caixa"?"Caixa":"Lucro"]} contentStyle={{fontFamily:"IBM Plex Mono",fontSize:12,borderRadius:10,border:"1px solid #DAE1DB"}}/>
                  <ReferenceLine y={0} stroke="#8A1F22" strokeDasharray="3 3"/>
                  <Line type="monotone" dataKey="caixa" stroke="#E0900E" strokeWidth={2.5} dot={false}/>
                  <Line type="monotone" dataKey="lucro" stroke="#B98A2E" strokeWidth={1.5} strokeDasharray="4 3" dot={false}/>
                </LineChart>
              </ResponsiveContainer>
            </div>
            <div className="legend">
              <span><i className="dot" style={{background:"#E0900E"}}/> Caixa acumulado</span>
              <span><i className="dot" style={{background:"#B98A2E"}}/> Lucro mensal</span>
            </div>
          </div>
        </>)}

        {tab==="dre"&&(
          <div className="card">
            <span className="eyebrow">Demonstrativo</span>
            <h3>DRE simplificado — mensal</h3>
            <p className="sub">Da receita bruta ao lucro líquido, com a margem de cada linha.</p>
            <table className="dre">
              <tbody>
                {dreRows.map((r,i)=>(
                  <tr key={i} className={r.k==="t"?"tot":r.k==="tf"?`tot ${m.lucro<0?"neg":""}`:r.k==="s"?"sub":""}>
                    <td>{r.l}</td>
                    <td className="v" style={r.v<0?{color:"var(--clay)"}:undefined}>{BRL(r.v)}</td>
                    <td className="p">{PCT(r.p)}</td>
                  </tr>
                ))}
              </tbody>
            </table>
            <p className="sub" style={{marginTop:14}}>Anualizado (12× o mês base): lucro líquido ≈ {BRL(m.lucro*12)}.</p>
          </div>
        )}

        {tab==="cenarios"&&(
          <div className="card">
            <span className="eyebrow">Simulação</span>
            <h3>Cenários em 12 meses</h3>
            <p className="sub">Ajuste as alavancas e compare o caixa final projetado.</p>
            <div style={{marginTop:16}}>
              <strong style={{fontSize:13,color:"var(--clay)"}}>Pessimista</strong>
              <div className="slide"><span className="sl-lbl">Receita cai</span><input type="range" min="0" max="60" value={pessReceita} onChange={e=>setPessReceita(+e.target.value)}/><span className="sl-val">-{pessReceita}%</span></div>
              <div className="slide"><span className="sl-lbl">Custos sobem</span><input type="range" min="0" max="40" value={pessCusto} onChange={e=>setPessCusto(+e.target.value)}/><span className="sl-val">+{pessCusto}%</span></div>
            </div>
            <div style={{marginTop:16}}>
              <strong style={{fontSize:13,color:"var(--emerald)"}}>Otimista</strong>
              <div className="slide"><span className="sl-lbl">Receita sobe</span><input type="range" min="0" max="80" value={otimReceita} onChange={e=>setOtimReceita(+e.target.value)}/><span className="sl-val">+{otimReceita}%</span></div>
              <div className="slide"><span className="sl-lbl">Custos caem</span><input type="range" min="0" max="40" value={otimCusto} onChange={e=>setOtimCusto(+e.target.value)}/><span className="sl-val">-{otimCusto}%</span></div>
            </div>
            <div style={{width:"100%",height:260,marginTop:20}}>
              <ResponsiveContainer>
                <BarChart data={cenarios} margin={{top:8,right:8,left:8,bottom:0}}>
                  <CartesianGrid stroke="#E7ECE8" vertical={false}/>
                  <XAxis dataKey="nome" tick={{fontSize:12,fontFamily:"IBM Plex Sans"}} stroke="#9AA7A0"/>
                  <YAxis tickFormatter={v=>`${Math.round(v/1000)}k`} tick={{fontSize:11,fontFamily:"IBM Plex Mono"}} stroke="#9AA7A0" width={42}/>
                  <Tooltip formatter={v=>[BRL(v),"Caixa em 12m"]} contentStyle={{fontFamily:"IBM Plex Mono",fontSize:12,borderRadius:10,border:"1px solid #DAE1DB"}}/>
                  <ReferenceLine y={0} stroke="#8A1F22"/>
                  <Bar dataKey="caixa" radius={[6,6,0,0]}>{cenarios.map((c,i)=><Cell key={i} fill={c.cor}/>)}</Bar>
                </BarChart>
              </ResponsiveContainer>
            </div>
            <div className="legend">
              {cenarios.map(c=>(<span key={c.nome}><i className="dot" style={{background:c.cor}}/> {c.nome}: <b style={{fontFamily:"var(--mono)",marginLeft:4}}>{BRL(c.caixa)}</b></span>))}
            </div>
          </div>
        )}

        {tab==="cardapio"&&(<>
          <div className="kpis">
            <div className="kpi"><div className="k-lbl">Ticket médio</div><div className="k-val">{BRL(menu.ticket)}</div><div className="k-note">{menu.totQtd} itens/mês</div></div>
            <div className="kpi"><div className="k-lbl">Mais lucrativo</div><div className="k-val" style={{fontSize:18}}>{menu.maisLucrativo?menu.maisLucrativo.nome:"—"}</div><div className="k-note">{menu.maisLucrativo?BRL(menu.maisLucrativo.lucro)+"/mês":""}</div></div>
            <div className="kpi"><div className="k-lbl">Estrela do cardápio</div><div className="k-val" style={{fontSize:18,color:"var(--emerald)"}}>{menu.estrela?menu.estrela.nome:"—"}</div><div className="k-note">destaque no topo</div></div>
            <div className="kpi"><div className="k-lbl">Para repensar</div><div className="k-val" style={{fontSize:18,color:"var(--clay)"}}>{menu.repensar?menu.repensar.nome:"nenhum 🎉"}</div><div className="k-note">{menu.repensar?"baixo giro e margem":"sem abacaxis"}</div></div>
          </div>

          <div className="card">
            <span className="eyebrow">Engenharia de cardápio</span>
            <h3>Popularidade × margem</h3>
            <p className="sub">Cada ponto é um item. As linhas marcam a média — elas dividem o cardápio em quatro grupos.</p>
            <div style={{width:"100%",height:300,marginTop:8}}>
              <ResponsiveContainer>
                <ScatterChart margin={{top:12,right:16,left:8,bottom:12}}>
                  <CartesianGrid stroke="#E7ECE8"/>
                  <XAxis type="number" dataKey="pop" name="Popularidade" unit="%" tick={{fontSize:11,fontFamily:"IBM Plex Mono"}} stroke="#9AA7A0" label={{value:"% das vendas",position:"insideBottom",offset:-4,fontSize:11,fill:"#5C6C64"}}/>
                  <YAxis type="number" dataKey="margem" name="Margem" tickFormatter={v=>`R$${v}`} tick={{fontSize:11,fontFamily:"IBM Plex Mono"}} stroke="#9AA7A0" width={48} label={{value:"margem/un",angle:-90,position:"insideLeft",fontSize:11,fill:"#5C6C64"}}/>
                  <ReferenceLine x={menu.avgPop} stroke="#C2CBC4" strokeDasharray="4 3"/>
                  <ReferenceLine y={menu.avgMargem} stroke="#C2CBC4" strokeDasharray="4 3"/>
                  <Tooltip content={<ScatterTip/>} cursor={{strokeDasharray:"3 3"}}/>
                  <Scatter data={menu.items}>{menu.items.map((it,i)=><Cell key={i} fill={it.cor}/>)}</Scatter>
                </ScatterChart>
              </ResponsiveContainer>
            </div>
            <div className="qgrid">
              {Object.entries(QUAD_META).map(([nome,meta])=>(
                <div className="qcard" key={nome}>
                  <div className="qn"><i className="dot" style={{background:meta.cor}}/>{nome==="Cavalo"?"Cavalo de batalha":nome}</div>
                  <div className="qd">{meta.desc}</div>
                </div>
              ))}
            </div>
          </div>

          <div className="card">
            <span className="eyebrow">Itens</span>
            <h3>Seu cardápio</h3>
            <p className="sub">Preço, custo, vendas por mês e o preço médio do concorrente (você digita o que vê no app).</p>
            {d.cardapio.map((it,i)=>(
              <div className="mitem" key={i}>
                <div className="mhead">
                  <input className="txt" value={it.nome} onChange={e=>setItem(i,"nome",e.target.value)}/>
                  <button className="x" onClick={()=>rmCardItem(i)} aria-label="remover">×</button>
                </div>
                <div className="mgrid">
                  <div className="mf"><label>Preço R$</label><input value={it.preco} inputMode="decimal" onChange={e=>setItem(i,"preco",e.target.value)}/></div>
                  <div className="mf"><label>Custo R$</label><input value={it.custo} inputMode="decimal" onChange={e=>setItem(i,"custo",e.target.value)}/></div>
                  <div className="mf"><label>Vendas/mês</label><input value={it.qtd} inputMode="decimal" onChange={e=>setItem(i,"qtd",e.target.value)}/></div>
                  <div className="mf"><label>Concorr. R$</label><input value={it.conc} inputMode="decimal" onChange={e=>setItem(i,"conc",e.target.value)}/></div>
                </div>
              </div>
            ))}
            <button className="add" onClick={addCardItem}>+ Adicionar item</button>
          </div>

          <div className="card">
            <span className="eyebrow">Diagnóstico</span>
            <h3>Resumo por item</h3>
            <div style={{overflowX:"auto"}}>
              <table className="mtable">
                <thead><tr><th>Item</th><th>Grupo</th><th style={{textAlign:"right"}}>Margem</th><th style={{textAlign:"right"}}>Lucro/mês</th><th style={{textAlign:"right"}}>vs concorr.</th></tr></thead>
                <tbody>
                  {menu.items.map((it,i)=>(
                    <tr key={i}>
                      <td>{it.nome}</td>
                      <td><span className="quad" style={{background:it.cor}}>{it.quad==="Cavalo"?"Cavalo":it.quad}</span></td>
                      <td className="v">{PCT(it.margemPct)}</td>
                      <td className="v">{BRL(it.lucro)}</td>
                      <td className="v" style={it.vsConc==null?undefined:{color:it.vsConc>0?"var(--clay)":"var(--emerald)"}}>{it.vsConc==null?"—":`${it.vsConc>0?"+":""}${it.vsConc.toFixed(0)}%`}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            <p className="sub" style={{marginTop:12}}>Em "vs concorrência", verde = você está mais barato que a média; vermelho = mais caro. Mais caro não é ruim se o item justifica — pergunte ao gestor na aba seguinte.</p>
          </div>
        </>)}

        {tab==="lancamentos"&&(<>
          <div className="card">
            <span className="eyebrow">Livro-caixa</span>
            <h3>Lançar por foto, arquivo ou texto</h3>
            <p className="sub">Tire foto de uma nota/recibo, anexe um arquivo, ou escreva (ex.: "paguei 180 de gás hoje"). O contador-IA reconhece o valor e contabiliza tudo.</p>
            <label className="filebtn">
              <input type="file" accept="image/*,.pdf,.csv,.xls,.xlsx" style={{display:"none"}} onChange={e=>onLancFile(e.target.files&&e.target.files[0])}/>
              📷 Foto ou arquivo
            </label>
            <div style={{marginTop:14}}>
              <textarea className="notes" placeholder={'Escreva um lançamento, ex.: "recebi 1.200 em vendas" ou "paguei 180 de gás"'} value={notaTxt} onChange={e=>setNotaTxt(e.target.value)}/>
              <button className="add" onClick={onLancNota} disabled={!notaTxt.trim()}>+ Lançar texto</button>
            </div>
            {lanc.fileName&&<p className="save">Último: {lanc.fileName}</p>}
            {lanc.status==="reading"&&<p className="typing">o contador está lendo…</p>}
            {lanc.status==="error"&&<div className="imperr">{lanc.erro}</div>}
            {lanc.status==="done"&&<div className="impres" style={{marginTop:12}}>{lanc.resumo}</div>}
          </div>

          <div className="kpis">
            <div className="kpi"><div className="k-lbl">Entradas</div><div className="k-val" style={{color:"var(--emerald)"}}>{BRL(caixa.ent)}</div><div className="k-note">dinheiro que entrou</div></div>
            <div className="kpi"><div className="k-lbl">Saídas</div><div className="k-val" style={{color:"var(--clay)"}}>{BRL(caixa.sai)}</div><div className="k-note">dinheiro que saiu</div></div>
            <div className="kpi"><div className="k-lbl">Saldo</div><div className="k-val" style={{color:caixa.saldo>=0?"var(--emerald)":"var(--clay)"}}>{BRL(caixa.saldo)}</div><div className="k-note">{lancamentos.length} lançamentos</div></div>
            <div className="kpi"><div className="k-lbl">Maior despesa</div><div className="k-val" style={{fontSize:18}}>{caixa.porCat[0]?caixa.porCat[0].nome:"—"}</div><div className="k-note">{caixa.porCat[0]?BRL(caixa.porCat[0].valor):""}</div></div>
          </div>

          {caixa.porCat.length>0&&(
            <div className="card">
              <span className="eyebrow">Resumo</span>
              <h3>Saídas por categoria</h3>
              <div style={{width:"100%",height:240,marginTop:8}}>
                <ResponsiveContainer>
                  <BarChart data={caixa.porCat} margin={{top:8,right:8,left:8,bottom:0}}>
                    <CartesianGrid stroke="#E7ECE8" vertical={false}/>
                    <XAxis dataKey="nome" tick={{fontSize:11,fontFamily:"IBM Plex Sans"}} stroke="#9AA7A0"/>
                    <YAxis tickFormatter={v=>`${Math.round(v/1000)}k`} tick={{fontSize:11,fontFamily:"IBM Plex Mono"}} stroke="#9AA7A0" width={42}/>
                    <Tooltip formatter={v=>[BRL(v),"Total"]} contentStyle={{fontFamily:"IBM Plex Mono",fontSize:12,borderRadius:10,border:"1px solid #DAE1DB"}}/>
                    <Bar dataKey="valor" radius={[6,6,0,0]} fill="#8A1F22"/>
                  </BarChart>
                </ResponsiveContainer>
              </div>
            </div>
          )}

          <div className="card">
            <span className="eyebrow">Registro</span>
            <h3>Todos os lançamentos</h3>
            {lancamentos.length===0
              ? <div className="empty">Nenhum lançamento ainda. Tire uma foto de uma nota ou escreva algo acima.</div>
              : <div style={{overflowX:"auto"}}><table className="mtable">
                  <thead><tr><th>Data</th><th>Descrição</th><th>Categoria</th><th style={{textAlign:"right"}}>Valor</th><th></th></tr></thead>
                  <tbody>
                    {lancamentos.map(l=>(
                      <tr key={l.id}>
                        <td style={{whiteSpace:"nowrap",fontFamily:"var(--mono)",fontSize:12}}>{l.data||"—"}</td>
                        <td>{l.descricao}</td>
                        <td><span className="quad" style={{background:l.tipo==="entrada"?"#E0900E":"#8A5A2B"}}>{l.categoria}</span></td>
                        <td className="v" style={{color:l.tipo==="entrada"?"var(--emerald)":"var(--clay)"}}>{l.tipo==="entrada"?"+":"–"}{BRL(l.valor)}</td>
                        <td style={{textAlign:"right"}}><button className="x" onClick={()=>rmLanc(l.id)} aria-label="remover">×</button></td>
                      </tr>
                    ))}
                  </tbody>
                </table></div>}
            <p className="sub" style={{marginTop:12}}>Esses lançamentos entram no resumo que o conselho enxerga — então os seis gestores contabilizam tudo o que você for adicionando.</p>
          </div>
        </>)}

        {tab==="conselho"&&(
          <div className="card">
            <span className="eyebrow">Conselho da loja</span>
            <h3>Seu time de gestores</h3>
            <p className="sub">Todos veem os mesmos números. Fale com um especialista ou convoque a mesa redonda para uma decisão conjunta.</p>
            <div className="advsel">
              <button className={`advb ${advisor==="mesa"?"on":""}`} style={advisor==="mesa"?{background:"#1C1814"}:undefined} onClick={()=>setAdvisor("mesa")}>🟢 Mesa redonda</button>
              {ADVISORS.map(a=>(
                <button key={a.id} className={`advb ${advisor===a.id?"on":""}`} style={advisor===a.id?{background:a.cor}:undefined} onClick={()=>setAdvisor(a.id)}>
                  <i className="ad" style={{background:advisor===a.id?"#fff":a.cor}}/>{a.nome}
                </button>
              ))}
            </div>
            <div className="chat">
              {msgs.length===0&&(<div className="msg ai">Seu conselho está pronto. Receita de {BRL(m.receita)}/mês, lucro de {BRL(m.lucro)} e {d.cardapio.length} itens no cardápio. {advisor==="mesa"?"Faça uma pergunta — os cinco gestores opinam e no fim sai a decisão recomendada.":`Você está falando com ${whoMeta(advisor).nome}.`}</div>)}
              {msgs.map((mm,i)=>{
                if(mm.role==="user") return <div key={i} className="msg user">{mm.text}</div>;
                const meta=whoMeta(mm.who); const dec=mm.who==="diretor";
                return (
                  <div key={i} style={{alignSelf:"flex-start",maxWidth:"88%",display:"flex",flexDirection:"column"}}>
                    <span className="who" style={{color:meta.cor}}>{meta.nome}</span>
                    <div className={`msg ai ${dec?"dec":""}`} style={{maxWidth:"100%"}}>
                      {dec&&<div className="dech">✓ Decisão recomendada</div>}
                      {mm.text}
                      {dec&&(mm.saved
                        ? <div className="savedtag">✓ Salvo no histórico</div>
                        : <div><button className="savebtn" onClick={()=>saveDecision(i,mm.pergunta,mm.text)}>+ Salvar no histórico</button></div>)}
                    </div>
                  </div>
                );
              })}
              {thinking&&<div className="typing">{advisor==="mesa"?"o conselho está deliberando…":"analisando…"}</div>}
              <div ref={chatEnd}/>
            </div>
            <div className="chips">
              {chipsFor(advisor).map(c=>(<button key={c} className="chip" onClick={()=>ask(c)}>{c}</button>))}
            </div>
            <div className="chatbar">
              <input value={input} placeholder={advisor==="mesa"?"Pergunte ao conselho…":"Digite sua pergunta…"} onChange={e=>setInput(e.target.value)} onKeyDown={e=>e.key==="Enter"&&ask(input)}/>
              <button className="send" disabled={thinking||!input.trim()} onClick={()=>ask(input)}>Enviar</button>
            </div>
          </div>
        )}

        {tab==="historico"&&(
          <div className="card">
            <span className="eyebrow">Registro</span>
            <h3>Histórico de decisões</h3>
            <p className="sub">O que o conselho recomendou e o que você decidiu fazer. {historico.length>0&&<span className="hsum">{feitas} feitas · {pend} pendentes</span>}</p>
            {historico.length===0
              ? <div className="empty">Ainda não há decisões salvas. Vá ao Conselho, use a Mesa redonda e toque em "Salvar no histórico" na decisão recomendada.</div>
              : historico.map(h=>(
                <div className="hcard" key={h.id}>
                  <div className="hhead">
                    <span className="hdate">{fmtDate(h.data)}</span>
                    <button className="x" onClick={()=>rmHist(h.id)} aria-label="remover">×</button>
                  </div>
                  <div className="hq"><b>Pergunta:</b> {h.pergunta}</div>
                  <div className="hdec">{h.decisao}</div>
                  <div className="status">
                    {[["pendente","Pendente"],["feito","Feito"],["descartado","Descartado"]].map(([k,l])=>(
                      <button key={k} className={`pill ${h.status===k?"on "+k:""}`} onClick={()=>setHistStatus(h.id,k)}>{l}</button>
                    ))}
                  </div>
                  <textarea className="notes" placeholder="Anotações: o que você fez, resultado…" value={h.notas} onChange={e=>setHistNotes(h.id,e.target.value)}/>
                </div>
              ))
            }
          </div>
        )}

        <p className="disc">Ferramenta de apoio à decisão. As análises usam apenas os dados que você insere e não substituem um contador, auditor ou consultor financeiro. Não é recomendação de investimento.</p>
      </main>
    </div>
  );
}
