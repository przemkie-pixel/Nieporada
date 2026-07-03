import { useEffect, useMemo, useRef, useState } from "react";
import { Bell, FileSpreadsheet, RefreshCw, Search, Upload, Zap } from "lucide-react";
import * as XLSX from "xlsx";

const PERIODS = { "1M":22, "3M":66, "6M":132, "1Y":260, "3Y":780, "5Y":1300, "ALL":99999 };

function fmt(n,d=2){
  n = Number(n);
  return Number.isFinite(n) ? n.toLocaleString("pl-PL",{minimumFractionDigits:d,maximumFractionDigits:d}) : "—";
}
function cls(n){ return Number(n) >= 0 ? "up" : "down"; }
function label(score){
  if(score >= 82) return ["MOCNE WEJŚCIE","strong"];
  if(score >= 66) return ["WEJŚCIE","buy"];
  if(score >= 54) return ["OBSERWUJ","watch"];
  if(score >= 42) return ["NEUTRAL","neutral"];
  return ["ODPUŚĆ","avoid"];
}
function normalizeTicker(t){
  if(!t) return "";
  let s = String(t).trim().toUpperCase();
  if(s === "–" || s === "-") return "";
  if(!s.includes(".") && /^[A-Z0-9]{2,8}$/.test(s)) s += ".WA";
  return s;
}
function tickerShort(t){ return String(t||"").replace(".WA","").toUpperCase(); }

export default function Home(){
  const [data,setData] = useState({ rows:[], provider:"" });
  const [selected,setSelected] = useState("PKN");
  const [range,setRange] = useState("1Y");
  const [query,setQuery] = useState("");
  const [portfolio,setPortfolio] = useState([]);
  const [importInfo,setImportInfo] = useState("");
  const [loading,setLoading] = useState(true);
  const [error,setError] = useState("");

  const rows = data.rows || [];
  const active = rows.find(r => r.t === selected) || rows[0];

  async function load(){
    setLoading(true);
    setError("");
    try{
      const res = await fetch("/api/market?ts=" + Date.now(), { cache:"no-store" });
      const json = await res.json();
      if(!res.ok || json.error) throw new Error(json.error || "Błąd API");
      setData(json);
      if(json.rows?.length && !json.rows.find(r => r.t === selected)) {
        setSelected(json.rows[0].t);
      }
    }catch(e){
      setError(e.message);
    }finally{
      setLoading(false);
    }
  }

  useEffect(()=>{ 
    setPortfolio(JSON.parse(localStorage.getItem("gpw_portfolio_excel") || "[]"));
    load(); 
  },[]);

  function savePortfolio(next){
    setPortfolio(next);
    localStorage.setItem("gpw_portfolio_excel", JSON.stringify(next));
  }

  async function importExcel(file){
    const name = file.name || "";
    const lower = name.toLowerCase();

    if(lower.endsWith(".numbers")){
      setImportInfo("Na iPadzie wybierz CSV wyeksportowany z Numbers: Plik → Eksportuj do → CSV. Pliku .numbers przeglądarka nie czyta bezpośrednio.");
      return;
    }

    setImportInfo("Wczytywanie pliku...");

    let positions = [];

    if(lower.endsWith(".csv") || lower.endsWith(".tsv") || lower.endsWith(".txt")){
      const text = await file.text();
      positions = importDelimited(text, name);
    } else {
      const buffer = await file.arrayBuffer();
      const workbook = XLSX.read(buffer, { type:"array" });
      positions = importWorkbook(workbook);
    }

    savePortfolio(positions);
    setImportInfo(`Zaimportowano ${positions.length} pozycji z pliku ${name}.`);
  }

  function parseNumber(v){
    if(v === null || v === undefined || v === "") return null;
    if(typeof v === "number") return v;
    const s = String(v)
      .replace(/\s/g,"")
      .replace(/PLN/gi,"")
      .replace(/zł/gi,"")
      .replace(/%/g,"")
      .replace(",",".")
      .trim();
    const n = Number(s);
    return Number.isFinite(n) ? n : null;
  }

  function guessDelimiter(text){
    const first = text.split(/\r?\n/).find(Boolean) || "";
    if(first.includes("\t")) return "\t";
    if(first.includes(";")) return ";";
    return ",";
  }

  function splitLine(line, delimiter){
    const out = [];
    let cur = "";
    let quote = false;
    for(let i=0;i<line.length;i++){
      const ch = line[i];
      if(ch === '"'){
        quote = !quote;
        continue;
      }
      if(ch === delimiter && !quote){
        out.push(cur);
        cur = "";
      } else {
        cur += ch;
      }
    }
    out.push(cur);
    return out.map(x => x.trim());
  }

  function importDelimited(text, fileName){
    const delimiter = guessDelimiter(text);
    const rows = text.split(/\r?\n/).filter(r => r.trim()).map(line => splitLine(line, delimiter));
    return importRows(rows, fileName.replace(/\.(csv|tsv|txt)$/i,""));
  }

  function importWorkbook(workbook){
    const positions = [];
    const candidateSheets = workbook.SheetNames.filter(name => /mój portfel|moj portfel|portfel|portfolio/i.test(name));
    const sheets = candidateSheets.length ? candidateSheets : workbook.SheetNames;

    for(const sheetName of sheets){
      const ws = workbook.Sheets[sheetName];
      const rows = XLSX.utils.sheet_to_json(ws, { header:1, defval:null });
      positions.push(...importRows(rows, sheetName));
    }
    return positions;
  }

  function importRows(rows, sheetName){
    if(!rows?.length) return [];

    const headerIndex = rows.findIndex(r => {
      const joined = (r || []).map(c => String(c || "").toLowerCase()).join(" | ");
      return (
        (joined.includes("skrót") || joined.includes("ticker") || joined.includes("symbol")) &&
        (joined.includes("akcje") || joined.includes("ilość") || joined.includes("ilosc") || joined.includes("qty"))
      );
    });

    if(headerIndex < 0) return [];

    const headers = rows[headerIndex].map(h => String(h || "").trim().toLowerCase());

    const find = (...names) => headers.findIndex(h => names.some(n => h.includes(n)));

    const idx = {
      ticker: find("skrót","skrot","ticker","symbol"),
      name: find("nazwa","name"),
      current: find("kurs sprzedaży","kurs sprzedazy","aktualny","current","last"),
      qty: find("akcje","ilość","ilosc","qty"),
      buy: find("kurs kupna","cena kupna","buy"),
      cost: find("podstawa kosztowa","koszt","cost"),
      market: find("wartość rynkowa","wartosc rynkowa","wartość sprzedaży","wartosc sprzedazy","market"),
      profit: find("zysk","profit"),
      profitPct: find("zysk %","profit %","return")
    };

    const portfolioName = String(sheetName || "Portfel")
      .replace(/\s*-\s*Mój portfel/i,"")
      .replace(/\s*-\s*Moj portfel/i,"")
      .trim();

    const positions = [];

    for(let i=headerIndex+1;i<rows.length;i++){
      const r = rows[i] || [];
      const tickerRaw = r[idx.ticker];
      const ticker = normalizeTicker(tickerRaw);
      const qty = parseNumber(r[idx.qty]);
      const buy = parseNumber(r[idx.buy]);
      const current = parseNumber(r[idx.current]);

      if(!ticker || !qty || ticker.includes("ARCHIWUM")) continue;

      const cost = parseNumber(r[idx.cost]);
      const market = parseNumber(r[idx.market]);
      const profit = parseNumber(r[idx.profit]);
      const profitPct = parseNumber(r[idx.profitPct]);

      positions.push({
        id: `${sheetName}-${i}-${ticker}`,
        portfolio: portfolioName || "Portfel",
        t: tickerShort(ticker),
        apiSymbol: ticker,
        name: r[idx.name] ? String(r[idx.name]) : tickerShort(ticker),
        qty,
        buyPrice: Number.isFinite(buy) ? buy : null,
        currentPrice: Number.isFinite(current) ? current : null,
        cost: Number.isFinite(cost) ? cost : (Number.isFinite(buy) ? buy*qty : 0),
        marketValue: Number.isFinite(market) ? market : (Number.isFinite(current) ? current*qty : 0),
        profit: Number.isFinite(profit) ? profit : null,
        profitPct: Number.isFinite(profitPct) ? profitPct : null,
        sourceSheet: sheetName
      });
    }

    return positions;
  }


  const filtered = useMemo(()=>{
    const q = query.trim().toUpperCase();
    if(!q) return rows;
    return rows.filter(r => r.t.includes(q) || r.name.toUpperCase().includes(q));
  },[rows,query]);

  const enrichedPortfolio = useMemo(()=>{
    return portfolio.map(p=>{
      const live = rows.find(r => r.t === p.t || r.apiSymbol === p.apiSymbol);
      const current = live?.last ?? p.currentPrice ?? p.buyPrice ?? 0;
      const marketValue = current * p.qty;
      const cost = (p.buyPrice || 0) * p.qty;
      const profit = cost ? marketValue - cost : (p.profit || 0);
      const profitPct = cost ? profit / cost * 100 : (p.profitPct || 0);
      return {...p, live, current, marketValue, cost, profit, profitPct, aiScore: live?.aiScore ?? 50};
    });
  },[portfolio, rows]);

  const portfolioSummary = useMemo(()=>{
    const value = enrichedPortfolio.reduce((s,p)=>s+(p.marketValue||0),0);
    const cost = enrichedPortfolio.reduce((s,p)=>s+(p.cost||0),0);
    const profit = value - cost;
    const best = [...enrichedPortfolio].sort((a,b)=>(b.profit||0)-(a.profit||0))[0];
    const worst = [...enrichedPortfolio].sort((a,b)=>(a.profit||0)-(b.profit||0))[0];
    return {value,cost,profit,profitPct:cost?profit/cost*100:0,best,worst};
  },[enrichedPortfolio]);

  const scanner = useMemo(()=>({
    ai:[...rows].sort((a,b)=>b.aiScore-a.aiScore).slice(0,8),
    momentum:[...rows].sort((a,b)=>b.momentumScore-a.momentumScore).slice(0,8),
    smart:[...rows].sort((a,b)=>b.smartMoneyScore-a.smartMoneyScore).slice(0,8),
    risk:[...rows].sort((a,b)=>b.riskScore-a.riskScore).slice(0,8)
  }),[rows]);

  return <div className="app">
    <aside className="side">
      <div className="brand">
        <div className="logo">〽</div>
        <div><b>GPW Terminal</b><span>IOS SAFE IMPORT</span></div>
      </div>

      <div className="panel">
        <h2>Import Excela</h2>
        <div className="pad">
          <div className="iosImport">
            <p><b>Import na iPhone/iPad</b></p>
            <p className="muted">Najpierw w Numbers: Udostępnij / Eksportuj → CSV → Zapisz w Plikach.</p>
            <input
              className="plainFile"
              type="file"
              onChange={e=>{
                const f = e.target.files && e.target.files[0];
                if(f) importExcel(f);
              }}
            />
            <button className="wide" type="button" onClick={()=>document.querySelector(".plainFile")?.click()}>
              <Upload size={15}/> Otwórz aplikację Pliki
            </button>
          </div>
          <p className="muted">{importInfo || "Numbers: Plik → Eksportuj do → CSV. Obsługiwane: CSV, TSV, XLSX."}</p>
        </div>
      </div>

      <div className="panel">
        <h2>Watchlista</h2>
        <div className="watchlist">
          {filtered.map(r=><button key={r.t} onClick={()=>setSelected(r.t)} className={active?.t===r.t ? "watch active" : "watch"}>
            <div><b>{r.t}</b><small>{r.name}</small></div>
            <div className="right mono"><span>{fmt(r.last)}</span><small className={cls(r.day)}>{r.day>=0?"+":""}{fmt(r.day)}%</small></div>
          </button>)}
        </div>
      </div>

      <div className="panel">
        <h2>AI Scanner</h2>
        <MiniScanner rows={scanner.ai} pick={setSelected}/>
      </div>
    </aside>

    <main className="main">
      <header className="top">
        <div className="search"><Search size={18}/><input value={query} onChange={e=>setQuery(e.target.value)} placeholder="Szukaj spółki / tickera..."/></div>
        <div className="topActions">
          <span className="source"><i/> {data.provider || "backend"}</span>
          <button onClick={load}><RefreshCw size={16}/> Odśwież</button>
        </div>
      </header>

      {error && <div className="error">Błąd danych: {error}<br/>Test backendu: <code>/api/market</code></div>}
      {loading && <div className="loading">Ładowanie danych...</div>}

      <section className="portfolioHero">
        <div>
          <h1>Twój portfel</h1>
          <p>Import z Excela · P/L · AI Score pozycji · koncentracja · heatmapa</p>
        </div>
        <div className="portfolioStats">
          <Stat k="Wartość" v={fmt(portfolioSummary.value)}/>
          <Stat k="Koszt" v={fmt(portfolioSummary.cost)}/>
          <Stat k="P/L" v={fmt(portfolioSummary.profit)} c={cls(portfolioSummary.profit)}/>
          <Stat k="P/L %" v={fmt(portfolioSummary.profitPct)+"%"} c={cls(portfolioSummary.profitPct)}/>
        </div>
      </section>

      <section className="grid">
        <Panel title="Portfolio Heatmap"><PortfolioHeatmap positions={enrichedPortfolio} pick={setSelected}/></Panel>
        <Panel title="AI Portfolio Manager"><PortfolioAI summary={portfolioSummary} positions={enrichedPortfolio}/></Panel>
        <Panel title="Pozycje"><Positions positions={enrichedPortfolio} pick={setSelected} clear={()=>savePortfolio([])}/></Panel>
      </section>

      {active && <>
        <section className="hero">
          <div>
            <h1>{active.t} {active.name} <span>{active.apiSymbol}</span></h1>
            <p>Backend Vercel · Yahoo Finance fallback · canvas chart · AI scanner</p>
            <div><b className="price mono">{fmt(active.last)}</b> PLN <span className={cls(active.day)}>{active.day>=0?"+":""}{fmt(active.change)} ({active.day>=0?"+":""}{fmt(active.day)}%)</span></div>
          </div>
          <div className="stats">
            <Stat k="Open" v={fmt(active.open)}/>
            <Stat k="High" v={fmt(active.high)}/>
            <Stat k="Low" v={fmt(active.low)}/>
            <Stat k="Volume" v={fmt(active.volume,0)}/>
            <Stat k="ATR" v={fmt(active.atr)}/>
          </div>
        </section>

        <section className="tabs">
          {Object.keys(PERIODS).map(p=><button key={p} className={range===p ? "active" : ""} onClick={()=>setRange(p)}>{p}</button>)}
        </section>

        <Chart row={active} range={range}/>

        <section className="grid">
          <Panel title="AI Score"><AIScore row={active}/></Panel>
          <Panel title="Radar"><Radar row={active}/></Panel>
          <Panel title="Poziomy"><Levels row={active}/></Panel>
        </section>

        <section className="grid">
          <Panel title="Heatmapa WIG20"><MarketHeatmap rows={rows} pick={setSelected}/></Panel>
          <Panel title="Skaner"><Scanner scanner={scanner} pick={setSelected}/></Panel>
          <Panel title="Teza AI"><AIThesis row={active}/></Panel>
        </section>
      </>}
    </main>
  </div>;
}

function Panel({title,children}){ return <section className="panel"><h2>{title}</h2>{children}</section>; }
function Stat({k,v,c}){ return <div className="stat"><small>{k}</small><b className={c ? `mono ${c}` : "mono"}>{v}</b></div>; }

function MiniScanner({rows,pick}){
  return <div className="mini">{rows?.map(r=>{const [t,k]=label(r.aiScore);return <button key={r.t} onClick={()=>pick(r.t)}><span>{r.t}</span><b className={k}>{fmt(r.aiScore,0)}</b></button>})}</div>;
}

function Chart({row,range}){
  const ref = useRef(null);

  useEffect(()=>{
    const canvas = ref.current;
    if(!canvas || !row?.candles?.length) return;

    const dpr = window.devicePixelRatio || 1;
    const rect = canvas.getBoundingClientRect();
    const width = Math.max(700, Math.floor(rect.width));
    const height = Math.max(460, Math.floor(rect.height));
    canvas.width = width * dpr;
    canvas.height = height * dpr;

    const ctx = canvas.getContext("2d");
    ctx.setTransform(dpr,0,0,dpr,0,0);
    ctx.clearRect(0,0,width,height);

    const candles = row.candles.slice(-(PERIODS[range] || 260));
    const highs = candles.map(c=>c.high);
    const lows = candles.map(c=>c.low);
    let min = Math.min(...lows);
    let max = Math.max(...highs);
    const spread = max - min || 1;
    min -= spread * .08;
    max += spread * .08;

    const padL=58,padR=18,padT=20,padB=34;
    const cw=width-padL-padR;
    const ch=height-padT-padB;
    const x=i=>padL+(i/Math.max(1,candles.length-1))*cw;
    const y=v=>padT+(max-v)/(max-min)*ch;

    const bg=ctx.createLinearGradient(0,0,0,height);
    bg.addColorStop(0,"#071326");
    bg.addColorStop(1,"#06101b");
    ctx.fillStyle=bg;
    ctx.fillRect(0,0,width,height);

    ctx.strokeStyle="#14243a";
    ctx.fillStyle="#91a0b6";
    ctx.font="11px JetBrains Mono, monospace";
    for(let i=0;i<=5;i++){
      const yy=padT+i/5*ch;
      ctx.beginPath(); ctx.moveTo(padL,yy); ctx.lineTo(width-padR,yy); ctx.stroke();
      ctx.fillText(fmt(max-i/5*(max-min)),8,yy+4);
    }

    const bodyW=Math.max(2,Math.min(10,cw/candles.length*.62));
    candles.forEach((c,i)=>{
      const xx=x(i), o=y(c.open), cl=y(c.close), hi=y(c.high), lo=y(c.low);
      const up=c.close>=c.open;
      ctx.strokeStyle=up?"#20c77a":"#ff5964";
      ctx.fillStyle=ctx.strokeStyle;
      ctx.beginPath(); ctx.moveTo(xx,hi); ctx.lineTo(xx,lo); ctx.stroke();
      ctx.fillRect(xx-bodyW/2,Math.min(o,cl),bodyW,Math.max(1,Math.abs(o-cl)));
    });

    function line(points,color){
      const map=new Map((points||[]).map(p=>[p.time,p.value]));
      ctx.strokeStyle=color; ctx.lineWidth=1.5; ctx.beginPath();
      let started=false;
      candles.forEach((c,i)=>{
        const v=map.get(c.time);
        if(!Number.isFinite(Number(v))) return;
        const xx=x(i), yy=y(v);
        if(!started){ctx.moveTo(xx,yy);started=true;} else ctx.lineTo(xx,yy);
      });
      if(started) ctx.stroke();
    }
    line(row.ema20,"#2997ff");
    line(row.ema50,"#ff9f1a");
    line(row.ema200,"#a66cff");

    ctx.fillStyle="rgba(145,160,182,.12)";
    ctx.font="bold 44px Inter";
    ctx.fillText(row.t+" · "+range,padL+28,padT+62);
  },[row,range]);

  return <section className="chartBox">
    <div className="legend">
      <span>EMA20 <b className="blue">{fmt(row.ma20)}</b></span>
      <span>EMA50 <b className="orange">{fmt(row.ma50)}</b></span>
      <span>EMA200 <b className="purple">{fmt(row.ma200)}</b></span>
      <span>RSI <b>{fmt(row.rsi,1)}</b></span>
      <span>MACD <b className={cls(row.macdHist)}>{fmt(row.macdHist,2)}</b></span>
    </div>
    <canvas ref={ref}/>
  </section>;
}

function AIScore({row}){
  const [text,kind]=label(row.aiScore);
  return <div className="ai">
    <div className="big" style={{"--p":row.aiScore}}><div><b>{fmt(row.aiScore,0)}</b><small>/100</small><em className={kind}>{text}</em></div></div>
    <Check ok={row.ma20>row.ma50&&row.ma50>row.ma200} text="EMA trend wzrostowy"/>
    <Check ok={row.rsi>50} text="RSI powyżej 50"/>
    <Check ok={row.macdHist>0} text="MACD dodatni"/>
    <Check ok={row.smartMoneyScore>55} text="Smart Money powyżej 55"/>
  </div>;
}
function Check({ok,text}){return <div className="check"><span className={ok?"ok":"bad"}>{ok?"✓":"⚠"}</span>{text}</div>}

function Radar({row}){
  const items=[["12H",row.signals?.short?.confidence],["Kilka dni",row.signals?.swing?.confidence],["Long",row.signals?.long?.confidence],["Momentum",row.momentumScore],["Smart",row.smartMoneyScore],["Risk",row.riskScore]];
  return <div className="radar">{items.map(([k,v])=><div key={k}><span>{k}</span><i><b style={{width:`${Math.max(0,Math.min(100,v||0))}%`}}/></i><strong>{fmt(v,0)}</strong></div>)}</div>;
}

function Levels({row}){
  const items=[["Opór 1",row.resistance?.[0],"down"],["Opór 2",row.resistance?.[1],"down"],["Opór 3",row.resistance?.[2],"down"],["Wsparcie 1",row.support?.[0],"up"],["Wsparcie 2",row.support?.[1],"up"],["Wsparcie 3",row.support?.[2],"up"]];
  return <div className="levels">{items.map(([k,v,c])=><div key={k}><span>{k}</span><b className={c}>{fmt(v)}</b></div>)}</div>;
}

function PortfolioHeatmap({positions,pick}){
  if(!positions.length) return <p className="pad muted">Zaimportuj Excel, żeby zobaczyć heatmapę portfela.</p>;
  return <div className="heat">{positions.map(p=>{
    const size = Math.max(72, Math.min(150, 72 + (p.marketValue||0)/600));
    return <button key={p.id} style={{minHeight:size}} className={`tile ${cls(p.profit)}`} onClick={()=>pick(p.t)}>
      <b>{p.t}</b><span>{fmt(p.profitPct,1)}%</span><small>{fmt(p.marketValue)}</small>
    </button>;
  })}</div>;
}

function MarketHeatmap({rows,pick}){
  return <div className="heat">{rows.map(r=>{
    const [_,kind]=label(r.aiScore);
    return <button key={r.t} className={"tile "+kind} onClick={()=>pick(r.t)}><b>{r.t}</b><span>{fmt(r.aiScore,0)}</span><small className={cls(r.day)}>{r.day>=0?"+":""}{fmt(r.day)}%</small></button>;
  })}</div>;
}

function PortfolioAI({summary,positions}){
  if(!positions.length) return <p className="pad muted">Po imporcie Excela tu pojawi się analiza całego portfela.</p>;
  const concentration = [...positions].sort((a,b)=>(b.marketValue||0)-(a.marketValue||0))[0];
  const weak = positions.filter(p=>p.profitPct < -5).slice(0,3);
  const strong = positions.filter(p=>p.profitPct > 10).slice(0,3);
  return <div className="thesis">
    <p><b>Wniosek:</b> portfel jest {summary.profit >= 0 ? "na plusie" : "na minusie"}: <span className={cls(summary.profit)}>{fmt(summary.profit)} PLN ({fmt(summary.profitPct,1)}%)</span>.</p>
    <p><b>Największa ekspozycja:</b> {concentration?.t || "—"} ({fmt(concentration?.marketValue)} PLN).</p>
    <p><b>Mocne pozycje:</b> {strong.length ? strong.map(p=>p.t).join(", ") : "brak pozycji >10%"}.</p>
    <p><b>Do obserwacji:</b> {weak.length ? weak.map(p=>p.t).join(", ") : "brak pozycji poniżej -5%"}.</p>
    <small>Analiza algorytmiczna, nie porada inwestycyjna.</small>
  </div>;
}

function Positions({positions,pick,clear}){
  if(!positions.length) return <p className="pad muted">Brak pozycji. Wczytaj plik Excel.</p>;
  return <div className="positions">
    {positions.slice(0,12).map(p=><button key={p.id} onClick={()=>pick(p.t)}>
      <span>{p.t}<small>{p.portfolio}</small></span>
      <b className={cls(p.profit)}>{fmt(p.profit)} PLN</b>
    </button>)}
    <button className="danger" onClick={clear}>Wyczyść portfel</button>
  </div>;
}

function Scanner({scanner,pick}){
  const groups=[["AI",scanner.ai,"aiScore"],["Momentum",scanner.momentum,"momentumScore"],["Smart",scanner.smart,"smartMoneyScore"],["Risk",scanner.risk,"riskScore"]];
  return <div className="scan">{groups.map(([name,rows,key])=><div key={name}><h4>{name}</h4>{rows.slice(0,4).map(r=><button key={r.t} onClick={()=>pick(r.t)}><span>{r.t}</span><b>{fmt(r[key],0)}</b></button>)}</div>)}</div>;
}

function AIThesis({row}){
  const [text] = label(row.aiScore);
  const positives=[];
  const risks=[];
  if(row.ma20>row.ma50) positives.push("krótki trend powyżej średniego");
  else risks.push("EMA20 pod EMA50");
  if(row.macdHist>0) positives.push("MACD dodatni");
  else risks.push("MACD nie potwierdza momentum");
  if(row.rsi>70) risks.push("RSI wysoko");
  if(row.smartMoneyScore>60) positives.push("Smart Money mocny");
  return <div className="thesis">
    <p><b>{text}</b> dla {row.t}. AI Score: {fmt(row.aiScore,0)}/100.</p>
    <p><b>Za:</b> {positives.length?positives.join(", "):"brak mocnych potwierdzeń"}.</p>
    <p><b>Ryzyka:</b> {risks.length?risks.join(", "):"umiarkowane"}.</p>
    <small>To nie jest porada inwestycyjna.</small>
  </div>
}
