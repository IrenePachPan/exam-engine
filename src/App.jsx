import { useState, useEffect, useRef } from "react";
import * as XLSX from "xlsx";

const PASS = 720;
const DURATION = 5400;
const L = ["A","B","C","D"];

function pad(n){ return String(n).padStart(2,"0"); }
function fmtTime(s){ return `${pad(Math.floor(s/60))}:${pad(s%60)}`; }

function calcScore(data, mc, sc){
  let correct=0, total=0, wrong=[];
  data.questions.forEach(q=>{
    total++;
    if(mc[q.id]===q.correct) correct++;
    else wrong.push(q.id);
  });
  data.scenarios.forEach(s=>s.questions.forEach(q=>{
    total++;
    const k=s.scenario_id+"_"+q.id;
    if(sc[k]===q.correct) correct++;
    else wrong.push(q.id);
  }));
  return { correct, total, score: Math.round(correct/total*1000), wrong };
}

const sCard = {background:"var(--color-background-primary)",border:"0.5px solid var(--color-border-tertiary)",borderRadius:"var(--border-radius-lg)",padding:"1.25rem"};
const sBtn = (p)=>({padding:".5rem 1.1rem",border:`0.5px solid var(--color-border-${p?"primary":"secondary"})`,background:p?"var(--color-text-primary)":"var(--color-background-primary)",color:p?"var(--color-background-primary)":"var(--color-text-primary)",borderRadius:"var(--border-radius-md)",fontSize:14,cursor:"pointer",display:"inline-flex",alignItems:"center",gap:6});
const sTag = {fontSize:11,fontWeight:500,background:"var(--color-background-info)",color:"var(--color-text-info)",padding:"3px 10px",borderRadius:20,display:"inline-block",marginBottom:".75rem"};
const sHeader = {display:"flex",justifyContent:"space-between",alignItems:"center",padding:".75rem 1rem",background:"var(--color-background-secondary)",borderRadius:"var(--border-radius-md)",marginBottom:"1.25rem",border:"0.5px solid var(--color-border-tertiary)"};

export default function App(){
  const [phase,setPhase]=useState("upload");
  const [data,setData]=useState(null);
  const [err,setErr]=useState("");
  const [mi,setMi]=useState(0);
  const [si,setSi]=useState(0);
  const [qi,setQi]=useState(0);
  const [mc,setMc]=useState({});
  const [sc,setSc]=useState({});
  const [fl,setFl]=useState({});
  const [time,setTime]=useState(DURATION);
  const [examDate]=useState(()=>new Date().toLocaleDateString("es-ES"));
  const timer=useRef(null);

  useEffect(()=>()=>clearInterval(timer.current),[]);

  function startTimer(){
    timer.current=setInterval(()=>setTime(t=>{
      if(t<=1){clearInterval(timer.current);setPhase("results");return 0;}
      return t-1;
    }),1000);
  }

  function finish(){ clearInterval(timer.current); setPhase("results"); }

  function loadFile(e){
    const f=e.target.files[0]; if(!f) return;
    const r=new FileReader();
    r.onload=ev=>{
      try{
        const d=JSON.parse(ev.target.result);
        if(!d.questions||!d.scenarios) throw new Error("Faltan campos 'questions' o 'scenarios'");
        setData(d); setPhase("intro"); setErr("");
      } catch(ex){ setErr("Error al parsear JSON: "+ex.message); }
    };
    r.readAsText(f);
  }

  function answerMC(id,l){ if(mc[id]) return; setMc(p=>({...p,[id]:l})); }
  function answerSC(k,l){ if(sc[k]) return; setSc(p=>({...p,[k]:l})); }
  function toggleFlag(k){ setFl(p=>({...p,[k]:!p[k]})); }

  function reset(){
    setPhase("intro"); setMc({}); setSc({}); setFl({});
    setTime(DURATION); setMi(0); setSi(0); setQi(0);
  }

  function exportXLSX(){
    const r=calcScore(data,mc,sc);
    const domains=[...new Set([
      ...data.questions.map(q=>q.domain),
      ...data.scenarios.map(s=>s.domain)
    ])];
    const row=[{
      "Fecha del examen": examDate,
      "Modelo de examen": data.exam_id,
      "Puntuación total (/1000)": r.score,
      "Estado": r.score>=PASS?"Aprobado ✓":"Suspenso ✗",
      "Dominios abarcados": domains.join("; "),
      "IDs preguntas fallidas": r.wrong.join(", ")||"Ninguna"
    }];
    const ws=XLSX.utils.json_to_sheet(row);
    ws["!cols"]=[{wch:18},{wch:18},{wch:22},{wch:14},{wch:50},{wch:40}];
    const wb=XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb,ws,"Resultado");
    XLSX.writeFile(wb,`examen_${data.exam_id}_${examDate.replace(/\//g,"-")}.xlsx`);
  }

  /* ── UPLOAD ── */
  if(phase==="upload") return(
    <div style={{maxWidth:480,margin:"2rem auto",padding:"1rem 0"}}>
      <div style={{...sCard,textAlign:"center",padding:"2rem"}}>
        <i className="ti ti-file-text" aria-hidden="true" style={{fontSize:40,color:"var(--color-text-secondary)"}}></i>
        <h2 style={{fontSize:20,fontWeight:500,margin:"12px 0 8px"}}>Motor de Examen</h2>
        <p style={{fontSize:14,color:"var(--color-text-secondary)",marginBottom:24,lineHeight:1.7}}>Selecciona el archivo <code>.json</code> con las preguntas para iniciar el examen. El temporizador de 90 min arranca al pulsar "Comenzar".</p>
        <label style={{...sBtn(true),cursor:"pointer",justifyContent:"center"}}>
          <i className="ti ti-upload" aria-hidden="true"></i> Seleccionar JSON
          <input type="file" accept=".json" onChange={loadFile} style={{display:"none"}}/>
        </label>
        {err&&<p style={{marginTop:16,fontSize:13,color:"var(--color-text-danger)"}}>{err}</p>}
      </div>
    </div>
  );

  /* ── INTRO ── */
  if(phase==="intro") return(
    <div style={{maxWidth:600,margin:"0 auto",padding:"1.5rem 0"}}>
      <h1 style={{fontSize:22,fontWeight:500,marginBottom:4}}>{data.title}</h1>
      <p style={{fontSize:14,color:"var(--color-text-secondary)",marginBottom:20}}>Modelo: <code>{data.exam_id}</code></p>
      <div style={{display:"grid",gridTemplateColumns:"repeat(4,1fr)",gap:10,marginBottom:20}}>
        {[["Preguntas MC",data.questions.length],["Escenarios",data.scenarios.length],["Tiempo","90 min"],["Aprobado","720/1000"]].map(([l,v])=>(
          <div key={l} style={{background:"var(--color-background-secondary)",borderRadius:"var(--border-radius-md)",padding:".75rem 1rem"}}>
            <div style={{fontSize:12,color:"var(--color-text-secondary)",marginBottom:4}}>{l}</div>
            <div style={{fontSize:20,fontWeight:500}}>{v}</div>
          </div>
        ))}
      </div>
      <p style={{fontSize:13,color:"var(--color-text-secondary)",marginBottom:20,lineHeight:1.7}}>Responde todas las preguntas (sin penalización por error). La explicación aparece tras contestar. Puedes marcar preguntas para revisarlas. El temporizador arranca al pulsar "Comenzar".</p>
      <button style={sBtn(true)} onClick={()=>{startTimer();setPhase("mc");}}>
        <i className="ti ti-player-play" aria-hidden="true"></i> Comenzar examen
      </button>
    </div>
  );

  /* ── MC ── */
  if(phase==="mc"){
    const q=data.questions[mi];
    const ua=mc[q.id]; const answered=ua!==undefined;
    const warn=time<600;
    return(
      <div style={{padding:"1rem 0"}}>
        <div style={sHeader}>
          <div>
            <div style={{fontSize:13,color:"var(--color-text-secondary)"}}>Pregunta {mi+1} de {data.questions.length} — Multiple Choice</div>
            <div style={{fontSize:12,color:"var(--color-text-secondary)"}}>{Object.keys(mc).length}/{data.questions.length} respondidas</div>
          </div>
          <div style={{fontSize:20,fontWeight:500,fontFamily:"var(--font-mono)",color:warn?"var(--color-text-danger)":"var(--color-text-primary)"}}>{fmtTime(time)}</div>
        </div>

        {/* Nav dots */}
        <div style={{display:"grid",gridTemplateColumns:"repeat(10,1fr)",gap:6,marginBottom:"1rem"}}>
          {data.questions.map((qq,i)=>{
            let bg="var(--color-background-secondary)",border="var(--color-border-secondary)",color="var(--color-text-secondary)";
            if(i===mi){bg="var(--color-background-info)";border="var(--color-border-info)";color="var(--color-text-info)";}
            else if(fl["mc_"+qq.id]){bg="var(--color-background-warning)";border="var(--color-border-warning)";color="var(--color-text-warning)";}
            else if(mc[qq.id]){bg="var(--color-background-success)";border="var(--color-border-success)";color="var(--color-text-success)";}
            return<div key={qq.id} onClick={()=>setMi(i)} style={{width:28,height:28,borderRadius:"50%",display:"flex",alignItems:"center",justifyContent:"center",fontSize:10,fontWeight:500,cursor:"pointer",border:`0.5px solid ${border}`,background:bg,color}}>{i+1}</div>;
          })}
        </div>

        <div style={sCard}>
          <div style={sTag}>{q.domain}</div>
          <div style={{fontSize:16,fontWeight:500,marginBottom:"1.25rem",lineHeight:1.6}}>Q{mi+1}. {q.question}</div>
          {L.map(l=>{
            const opt=q.options[l]; if(!opt) return null;
            let border="var(--color-border-tertiary)",bg="transparent";
            if(answered){
              if(l===q.correct){border="var(--color-border-success)";bg="var(--color-background-success)";}
              else if(l===ua){border="var(--color-border-danger)";bg="var(--color-background-danger)";}
            }
            return(
              <div key={l} onClick={()=>answerMC(q.id,l)} style={{display:"flex",alignItems:"flex-start",gap:10,padding:".65rem .9rem",border:`0.5px solid ${border}`,borderRadius:"var(--border-radius-md)",cursor:"pointer",marginBottom:8,background:bg,transition:"background .1s"}}>
                <span style={{fontSize:12,fontWeight:500,minWidth:18,color:"var(--color-text-secondary)",marginTop:2}}>{l}</span>
                <span style={{fontSize:14,lineHeight:1.5}}>{opt}</span>
              </div>
            );
          })}
          {answered&&(
            <div style={{background:ua===q.correct?"var(--color-background-success)":"var(--color-background-danger)",border:`0.5px solid var(--color-border-${ua===q.correct?"success":"danger"})`,borderRadius:"var(--border-radius-md)",padding:".75rem 1rem",fontSize:13,color:`var(--color-text-${ua===q.correct?"success":"danger"})`,marginTop:".75rem",lineHeight:1.6}}>
              <strong>{ua===q.correct?"✓ Correcto":"✗ Incorrecto"}</strong> — {q.explanation}
            </div>
          )}
        </div>

        <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginTop:"1rem"}}>
          <button style={sBtn(false)} onClick={()=>setMi(i=>i-1)} disabled={mi===0}>← Anterior</button>
          <button onClick={()=>toggleFlag("mc_"+q.id)} style={{padding:".4rem .8rem",border:`0.5px solid var(--color-border-${fl["mc_"+q.id]?"warning":"tertiary"})`,background:fl["mc_"+q.id]?"var(--color-background-warning)":"transparent",borderRadius:"var(--border-radius-md)",fontSize:12,color:`var(--color-text-${fl["mc_"+q.id]?"warning":"secondary"})`,cursor:"pointer"}}>
            {fl["mc_"+q.id]?"⚑ Marcada":"⚐ Marcar"}
          </button>
          {mi<data.questions.length-1
            ?<button style={sBtn(true)} onClick={()=>setMi(i=>i+1)}>Siguiente →</button>
            :<button style={sBtn(true)} onClick={()=>{setSi(0);setQi(0);setPhase("scenario");}}>Escenarios →</button>
          }
        </div>
      </div>
    );
  }

  /* ── SCENARIO ── */
  if(phase==="scenario"){
    const scenario=data.scenarios[si];
    const q=scenario.questions[qi];
    const key=scenario.scenario_id+"_"+q.id;
    const ua=sc[key]; const answered=ua!==undefined;
    const isLastQ=qi===scenario.questions.length-1;
    const isLastSc=si===data.scenarios.length-1;
    const warn=time<600;
    return(
      <div style={{padding:"1rem 0"}}>
        <div style={sHeader}>
          <div>
            <div style={{fontSize:13,color:"var(--color-text-secondary)"}}>Escenario {si+1}/{data.scenarios.length} — Pregunta {qi+1}/{scenario.questions.length}</div>
            <div style={{fontSize:12,color:"var(--color-text-secondary)"}}>{Object.keys(sc).filter(k=>k.startsWith(scenario.scenario_id+"_")).length}/{scenario.questions.length} respondidas en este escenario</div>
          </div>
          <div style={{fontSize:20,fontWeight:500,fontFamily:"var(--font-mono)",color:warn?"var(--color-text-danger)":"var(--color-text-primary)"}}>{fmtTime(time)}</div>
        </div>

        {/* Scenario always visible */}
        <div style={{...sCard,marginBottom:"1rem",background:"var(--color-background-secondary)"}}>
          <div style={sTag}>{scenario.domain}</div>
          <h2 style={{fontSize:17,fontWeight:500,marginBottom:".5rem"}}>{scenario.title}</h2>
          <p style={{fontSize:13,color:"var(--color-text-secondary)",lineHeight:1.75,whiteSpace:"pre-line"}}>{scenario.description}</p>
        </div>

        <div style={sCard}>
          <div style={{fontSize:16,fontWeight:500,marginBottom:"1.25rem",lineHeight:1.6}}>P{qi+1}. {q.question}</div>
          {L.map(l=>{
            const opt=q.options[l]; if(!opt) return null;
            let border="var(--color-border-tertiary)",bg="transparent";
            if(answered){
              if(l===q.correct){border="var(--color-border-success)";bg="var(--color-background-success)";}
              else if(l===ua){border="var(--color-border-danger)";bg="var(--color-background-danger)";}
            }
            return(
              <div key={l} onClick={()=>answerSC(key,l)} style={{display:"flex",alignItems:"flex-start",gap:10,padding:".65rem .9rem",border:`0.5px solid ${border}`,borderRadius:"var(--border-radius-md)",cursor:"pointer",marginBottom:8,background:bg}}>
                <span style={{fontSize:12,fontWeight:500,minWidth:18,color:"var(--color-text-secondary)",marginTop:2}}>{l}</span>
                <span style={{fontSize:14,lineHeight:1.5}}>{opt}</span>
              </div>
            );
          })}
          {answered&&(
            <div style={{background:ua===q.correct?"var(--color-background-success)":"var(--color-background-danger)",border:`0.5px solid var(--color-border-${ua===q.correct?"success":"danger"})`,borderRadius:"var(--border-radius-md)",padding:".75rem 1rem",fontSize:13,color:`var(--color-text-${ua===q.correct?"success":"danger"})`,marginTop:".75rem",lineHeight:1.6}}>
              <strong>{ua===q.correct?"✓ Correcto":"✗ Incorrecto"}</strong> — {q.explanation}
            </div>
          )}
        </div>

        <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginTop:"1rem"}}>
          <button style={sBtn(false)} onClick={()=>{
            if(qi>0) setQi(i=>i-1);
            else if(si>0){setSi(i=>i-1);setQi(data.scenarios[si-1].questions.length-1);}
            else{setPhase("mc");setMi(data.questions.length-1);}
          }}>← Anterior</button>
          <button onClick={()=>toggleFlag("sc_"+key)} style={{padding:".4rem .8rem",border:`0.5px solid var(--color-border-${fl["sc_"+key]?"warning":"tertiary"})`,background:fl["sc_"+key]?"var(--color-background-warning)":"transparent",borderRadius:"var(--border-radius-md)",fontSize:12,color:`var(--color-text-${fl["sc_"+key]?"warning":"secondary"})`,cursor:"pointer"}}>
            {fl["sc_"+key]?"⚑ Marcada":"⚐ Marcar"}
          </button>
          {!isLastQ
            ?<button style={sBtn(true)} onClick={()=>setQi(i=>i+1)}>Siguiente →</button>
            :!isLastSc
            ?<button style={sBtn(true)} onClick={()=>{setSi(i=>i+1);setQi(0);}}>Siguiente escenario →</button>
            :<button style={sBtn(true)} onClick={finish}>Finalizar examen →</button>
          }
        </div>
      </div>
    );
  }

  /* ── RESULTS ── */
  if(phase==="results"){
    const r=calcScore(data,mc,sc);
    const passed=r.score>=PASS;
    const pct=Math.round(r.correct/r.total*100);
    const domMap={};
    data.questions.forEach(q=>{
      if(!domMap[q.domain]) domMap[q.domain]={correct:0,total:0};
      domMap[q.domain].total++;
      if(mc[q.id]===q.correct) domMap[q.domain].correct++;
    });
    data.scenarios.forEach(s=>{
      if(!domMap[s.domain]) domMap[s.domain]={correct:0,total:0};
      s.questions.forEach(q=>{
        domMap[s.domain].total++;
        if(sc[s.scenario_id+"_"+q.id]===q.correct) domMap[s.domain].correct++;
      });
    });
    const wrongDetails=[];
    data.questions.forEach(q=>{if(mc[q.id]!==q.correct) wrongDetails.push({id:q.id,q:q.question,ua:mc[q.id],correct:q.correct,exp:q.explanation});});
    data.scenarios.forEach(s=>s.questions.forEach(q=>{
      const k=s.scenario_id+"_"+q.id;
      if(sc[k]!==q.correct) wrongDetails.push({id:q.id,q:q.question,ua:sc[k],correct:q.correct,exp:q.explanation});
    }));

    return(
      <div style={{maxWidth:640,margin:"0 auto",padding:"1rem 0"}}>
        <div style={{...sCard,textAlign:"center",padding:"1.5rem",marginBottom:"1.25rem"}}>
          <div style={{fontSize:48,fontWeight:500,color:passed?"var(--color-text-success)":"var(--color-text-danger)"}}>{r.score}/1000</div>
          <div style={{fontSize:18,fontWeight:500,color:passed?"var(--color-text-success)":"var(--color-text-danger)",marginTop:4}}>{passed?"APROBADO ✓":"SUSPENSO ✗"}</div>
        </div>

        <div style={{display:"grid",gridTemplateColumns:"repeat(4,1fr)",gap:10,marginBottom:"1.25rem"}}>
          {[["Correctas",`${r.correct}/${r.total}`],["Precisión",`${pct}%`],["Umbral","720/1000"],["Modelo",data.exam_id]].map(([l,v])=>(
            <div key={l} style={{background:"var(--color-background-secondary)",borderRadius:"var(--border-radius-md)",padding:".75rem 1rem"}}>
              <div style={{fontSize:12,color:"var(--color-text-secondary)",marginBottom:4}}>{l}</div>
              <div style={{fontSize:16,fontWeight:500}}>{v}</div>
            </div>
          ))}
        </div>

        <div style={{fontSize:12,fontWeight:500,color:"var(--color-text-secondary)",textTransform:"uppercase",letterSpacing:".05em",margin:"1rem 0 .5rem"}}>Resultado por dominio</div>
        <div style={{...sCard,padding:0,overflow:"hidden",marginBottom:"1.25rem"}}>
          {Object.entries(domMap).map(([name,d],i,arr)=>{
            const p=Math.round(d.correct/d.total*100);
            const barColor=p>=80?"var(--color-background-success)":p>=60?"var(--color-background-warning)":"var(--color-background-danger)";
            return(
              <div key={name} style={{display:"flex",alignItems:"center",padding:".65rem 1rem",borderBottom:i<arr.length-1?"0.5px solid var(--color-border-tertiary)":"none",gap:12}}>
                <div style={{fontSize:13,flex:1,minWidth:0,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{name}</div>
                <div style={{width:100,height:6,background:"var(--color-background-secondary)",borderRadius:3,flexShrink:0,overflow:"hidden"}}>
                  <div style={{width:`${p}%`,height:"100%",background:barColor,borderRadius:3}}></div>
                </div>
                <div style={{fontSize:13,fontWeight:500,minWidth:64,textAlign:"right",color:"var(--color-text-secondary)",flexShrink:0}}>{d.correct}/{d.total} ({p}%)</div>
              </div>
            );
          })}
        </div>

        {wrongDetails.length>0&&(
          <>
            <div style={{fontSize:12,fontWeight:500,color:"var(--color-text-secondary)",textTransform:"uppercase",letterSpacing:".05em",margin:"1rem 0 .5rem"}}>Preguntas a revisar ({wrongDetails.length})</div>
            {wrongDetails.map(q=>(
              <div key={q.id} style={{...sCard,borderColor:"var(--color-border-danger)",marginBottom:8}}>
                <div style={{fontSize:13,fontWeight:500,marginBottom:4}}>[{q.id}] {q.q}</div>
                <div style={{fontSize:12,color:"var(--color-text-danger)"}}>✗ Tu respuesta: {q.ua||"(sin responder)"}</div>
                <div style={{fontSize:12,color:"var(--color-text-success)"}}>✓ Correcta: {q.correct}</div>
                <div style={{fontSize:12,color:"var(--color-text-secondary)",marginTop:4,lineHeight:1.5}}>{q.exp}</div>
              </div>
            ))}
          </>
        )}

        <div style={{display:"flex",gap:12,marginTop:"1.5rem",flexWrap:"wrap"}}>
          <button style={sBtn(true)} onClick={exportXLSX}>
            <i className="ti ti-download" aria-hidden="true"></i> Exportar resultados (.xlsx)
          </button>
          <button style={sBtn(false)} onClick={reset}>
            <i className="ti ti-refresh" aria-hidden="true"></i> Repetir examen
          </button>
        </div>
      </div>
    );
  }

  return null;
}
