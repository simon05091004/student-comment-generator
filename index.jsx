import { useState, useEffect } from "react";
import * as XLSX from "xlsx";

const CLASSES = Array.from({ length: 10 }, (_, i) => i + 1);
const SEATS = Array.from({ length: 27 }, (_, i) => i + 1);
const storageKey = (cls, seat) => `student:${cls}:${seat}`;

async function generateComment(traits) {
  const res = await fetch("https://api.anthropic.com/v1/messages", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      model: "claude-sonnet-4-20250514",
      max_tokens: 1000,
      messages: [{
        role: "user",
        content: `你是一位溫暖專業的小學導師，請根據以下學生特質，生成一段30到50個中文字的正面評語，適合放入聯絡簿或成績單。語氣要真誠、具體、積極，避免空泛。只輸出評語本身，不要加任何說明。\n\n學生特質：${traits}`,
      }],
    }),
  });
  const data = await res.json();
  return (data.content || []).map(b => b.text || "").join("").trim().replace(/^["「]|["」]$/g, "");
}

// ── Excel export ──────────────────────────────────────────────────────────
function exportExcel(allData, targetCls) {
  const wb = XLSX.utils.book_new();
  const classes = targetCls === 0 ? Object.keys(allData).map(Number).sort((a,b)=>a-b) : [targetCls];

  classes.forEach(c => {
    if (!allData[c]) return;
    const rows = [["座號", "學生特質", "評語", "字數"]];
    Object.keys(allData[c]).sort((a,b)=>+a-+b).forEach(s => {
      const d = allData[c][s];
      const cc = (d.comment||"").replace(/\s/g,"").length;
      rows.push([+s, d.traits||"", d.comment||"", cc]);
    });
    const ws = XLSX.utils.aoa_to_sheet(rows);
    ws["!cols"] = [{wch:6},{wch:28},{wch:52},{wch:6}];
    // header style
    ["A1","B1","C1","D1"].forEach(ref => {
      if (ws[ref]) ws[ref].s = { font:{bold:true}, fill:{fgColor:{rgb:"3B6D11"}}, alignment:{horizontal:"center"} };
    });
    XLSX.utils.book_append_sheet(wb, ws, `六年${c}班`);
  });

  XLSX.writeFile(wb, targetCls === 0 ? "六年級學生評語_全部班級.xlsx" : `六年${targetCls}班_學生評語.xlsx`);
}

// ── Word export (HTML→.doc) ───────────────────────────────────────────────
function exportWord(allData, targetCls) {
  const classes = targetCls === 0 ? Object.keys(allData).map(Number).sort((a,b)=>a-b) : [targetCls];

  let body = "";
  classes.forEach(c => {
    if (!allData[c]) return;
    const seats = Object.keys(allData[c]).sort((a,b)=>+a-+b);
    body += `
      <h2 style="font-size:16pt;color:#27500A;border-bottom:2px solid #97C459;padding-bottom:4pt;margin-top:24pt;">
        六年 ${c} 班（共 ${seats.length} 位同學）
      </h2>
      <table border="1" cellspacing="0" cellpadding="6"
             style="width:100%;border-collapse:collapse;font-size:11pt;margin-bottom:16pt;">
        <thead>
          <tr style="background:#EAF3DE;">
            <th style="width:40pt;text-align:center;color:#27500A;">座號</th>
            <th style="width:100pt;color:#27500A;">學生特質</th>
            <th style="color:#27500A;">評語</th>
            <th style="width:36pt;text-align:center;color:#27500A;">字數</th>
          </tr>
        </thead>
        <tbody>
    `;
    seats.forEach((s, i) => {
      const d = allData[c][s];
      const cc = (d.comment||"").replace(/\s/g,"").length;
      const bg = i%2===0 ? "#ffffff" : "#f7fbf2";
      body += `
        <tr style="background:${bg};">
          <td style="text-align:center;">${s}</td>
          <td>${d.traits||""}</td>
          <td>${d.comment||""}</td>
          <td style="text-align:center;color:${cc>=30&&cc<=50?"#27500A":"#BA7517"};">${cc}</td>
        </tr>
      `;
    });
    body += `</tbody></table>`;
  });

  const html = `
    <html xmlns:o="urn:schemas-microsoft-com:office:office"
          xmlns:w="urn:schemas-microsoft-com:office:word"
          xmlns="http://www.w3.org/TR/REC-html40">
    <head>
      <meta charset="utf-8"/>
      <title>六年級學生評語</title>
      <!--[if gte mso 9]><xml><w:WordDocument><w:View>Print</w:View>
      <w:Zoom>100</w:Zoom></w:WordDocument></xml><![endif]-->
      <style>
        body { font-family: "標楷體","DFKai-SB",serif; font-size:12pt; margin:2cm; }
        h1 { font-size:18pt; color:#173404; text-align:center; margin-bottom:8pt; }
        p.sub { text-align:center; color:#5F5E5A; font-size:10pt; margin-bottom:24pt; }
        table { border-color:#C0DD97; }
        td, th { border:1px solid #C0DD97; padding:5pt 7pt; vertical-align:top; }
      </style>
    </head>
    <body>
      <h1>六年級學生評語總表</h1>
      <p class="sub">匯出日期：${new Date().toLocaleDateString("zh-TW")}</p>
      ${body}
    </body></html>
  `;

  const blob = new Blob(["\uFEFF" + html], { type: "application/msword;charset=utf-8" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = targetCls === 0 ? "六年級學生評語_全部班級.doc" : `六年${targetCls}班_學生評語.doc`;
  a.click();
  URL.revokeObjectURL(url);
}

// ── Main App ──────────────────────────────────────────────────────────────
export default function App() {
  const [view, setView] = useState("editor");
  const [cls, setCls] = useState(1);
  const [seat, setSeat] = useState(1);
  const [traits, setTraits] = useState("");
  const [comment, setComment] = useState("");
  const [loading, setLoading] = useState(false);
  const [saved, setSaved] = useState(false);
  const [allData, setAllData] = useState({});
  const [loadingData, setLoadingData] = useState(false);
  const [charCount, setCharCount] = useState(0);
  const [appUrl, setAppUrl] = useState("");
  const [exportCls, setExportCls] = useState(0);
  const [exportStatus, setExportStatus] = useState("");

  useEffect(() => { setAppUrl(window.location.href); }, []);

  useEffect(() => {
    setComment(""); setSaved(false);
    loadStudent(cls, seat);
  }, [cls, seat]);

  async function loadStudent(c, s) {
    try {
      const res = await window.storage.get(storageKey(c, s));
      if (res) {
        const d = JSON.parse(res.value);
        setTraits(d.traits || ""); setComment(d.comment || ""); setSaved(!!d.comment);
      } else { setTraits(""); setComment(""); setSaved(false); }
    } catch { setTraits(""); setComment(""); setSaved(false); }
  }

  async function handleGenerate() {
    if (!traits.trim()) return;
    setLoading(true); setSaved(false);
    try {
      const result = await generateComment(traits);
      setComment(result); setCharCount(result.replace(/\s/g,"").length);
    } catch { setComment("⚠️ 生成失敗，請稍後再試。"); }
    setLoading(false);
  }

  async function handleSave() {
    if (!comment) return;
    try {
      await window.storage.set(storageKey(cls, seat), JSON.stringify({ traits, comment, savedAt: new Date().toISOString() }));
      setSaved(true);
    } catch { alert("儲存失敗，請再試一次。"); }
  }

  async function loadAllData() {
    setLoadingData(true);
    const result = {};
    for (let c = 1; c <= 10; c++) {
      for (let s = 1; s <= 27; s++) {
        try {
          const res = await window.storage.get(storageKey(c, s));
          if (res) {
            if (!result[c]) result[c] = {};
            result[c][s] = JSON.parse(res.value);
          }
        } catch {}
      }
    }
    setAllData(result); setLoadingData(false);
  }

  useEffect(() => {
    if (view === "list" || view === "export") loadAllData();
  }, [view]);

  useEffect(() => { if (comment) setCharCount(comment.replace(/\s/g,"").length); }, [comment]);

  const charOk = charCount >= 30 && charCount <= 50;

  const NAV = [
    { id:"editor", label:"輸入", icon:"✎" },
    { id:"list",   label:"總覽", icon:"☰" },
    { id:"export", label:"匯出", icon:"↓" },
    { id:"qr",     label:"分享", icon:"◈" },
  ];

  const totalSaved = Object.values(allData).reduce((a,v) => a + Object.keys(v).length, 0);

  return (
    <div style={{ fontFamily:"'Noto Serif TC',serif", minHeight:"100vh", background:"var(--color-background-tertiary)" }}>
      <link href="https://fonts.googleapis.com/css2?family=Noto+Serif+TC:wght@400;500;700&display=swap" rel="stylesheet"/>

      {/* Header */}
      <div style={{ background:"var(--color-background-primary)", borderBottom:"0.5px solid var(--color-border-tertiary)", padding:"14px 16px", display:"flex", alignItems:"center", gap:10, position:"sticky", top:0, zIndex:10 }}>
        <div style={{ width:34,height:34,borderRadius:8,background:"#3B6D11",display:"flex",alignItems:"center",justifyContent:"center",flexShrink:0 }}>
          <span style={{ color:"#EAF3DE",fontSize:17 }}>✏</span>
        </div>
        <div style={{ flex:1 }}>
          <div style={{ fontWeight:700,fontSize:15,color:"var(--color-text-primary)",lineHeight:1.2 }}>六年級學生評語產生器</div>
          <div style={{ fontSize:11,color:"var(--color-text-secondary)" }}>AI 自動生成 30～50 字正面評語</div>
        </div>
        <div style={{ display:"flex",gap:5 }}>
          {NAV.map(({id,label,icon}) => (
            <button key={id} onClick={()=>setView(id)} style={{
              padding:"5px 9px", borderRadius:"var(--border-radius-md)",
              border:"0.5px solid", borderColor:view===id?"#3B6D11":"var(--color-border-tertiary)",
              background:view===id?"#EAF3DE":"var(--color-background-primary)",
              color:view===id?"#3B6D11":"var(--color-text-secondary)",
              fontSize:12, fontFamily:"'Noto Serif TC',serif", cursor:"pointer",
              display:"flex", alignItems:"center", gap:3,
            }}>
              <span>{icon}</span><span>{label}</span>
            </button>
          ))}
        </div>
      </div>

      {/* ── EDITOR ── */}
      {view === "editor" && (
        <div style={{ maxWidth:600,margin:"0 auto",padding:"18px 14px" }}>
          <div style={{ background:"var(--color-background-primary)",border:"0.5px solid var(--color-border-tertiary)",borderRadius:"var(--border-radius-lg)",padding:"14px 18px",marginBottom:12 }}>
            <div style={{ fontSize:12,color:"var(--color-text-secondary)",marginBottom:10,fontWeight:500 }}>選擇班級與座號</div>
            <div style={{ display:"grid",gridTemplateColumns:"1fr 1fr",gap:12 }}>
              <div>
                <div style={{ fontSize:11,color:"var(--color-text-secondary)",marginBottom:6 }}>班級</div>
                <div style={{ display:"flex",flexWrap:"wrap",gap:5 }}>
                  {CLASSES.map(c=>(
                    <button key={c} onClick={()=>setCls(c)} style={{ width:34,height:34,borderRadius:"var(--border-radius-md)",border:"0.5px solid",borderColor:cls===c?"#3B6D11":"var(--color-border-tertiary)",background:cls===c?"#EAF3DE":"var(--color-background-primary)",color:cls===c?"#27500A":"var(--color-text-primary)",fontSize:13,fontFamily:"'Noto Serif TC',serif",cursor:"pointer",fontWeight:cls===c?500:400 }}>{c}</button>
                  ))}
                </div>
              </div>
              <div>
                <div style={{ fontSize:11,color:"var(--color-text-secondary)",marginBottom:6 }}>座號</div>
                <div style={{ display:"flex",flexWrap:"wrap",gap:4 }}>
                  {SEATS.map(s=>(
                    <button key={s} onClick={()=>setSeat(s)} style={{ width:30,height:30,borderRadius:"var(--border-radius-md)",border:"0.5px solid",borderColor:seat===s?"#185FA5":"var(--color-border-tertiary)",background:seat===s?"#E6F1FB":"var(--color-background-primary)",color:seat===s?"#0C447C":"var(--color-text-primary)",fontSize:11,fontFamily:"'Noto Serif TC',serif",cursor:"pointer",fontWeight:seat===s?500:400 }}>{s}</button>
                  ))}
                </div>
              </div>
            </div>
          </div>

          <div style={{ display:"flex",alignItems:"center",gap:8,marginBottom:12 }}>
            <div style={{ padding:"4px 12px",borderRadius:20,background:"#EAF3DE",border:"0.5px solid #C0DD97",fontSize:13,color:"#27500A",fontWeight:500 }}>六年 {cls} 班　第 {seat} 號</div>
            {saved && <div style={{ padding:"4px 12px",borderRadius:20,background:"#E6F1FB",border:"0.5px solid #B5D4F4",fontSize:12,color:"#185FA5" }}>✓ 已儲存</div>}
          </div>

          <div style={{ background:"var(--color-background-primary)",border:"0.5px solid var(--color-border-tertiary)",borderRadius:"var(--border-radius-lg)",padding:"14px 18px",marginBottom:10 }}>
            <div style={{ fontSize:12,color:"var(--color-text-secondary)",marginBottom:7,fontWeight:500 }}>學生特質描述</div>
            <textarea value={traits} onChange={e=>setTraits(e.target.value)}
              placeholder="例：認真負責，樂於助人，個性開朗活潑，在班上深受同學喜愛…"
              style={{ width:"100%",minHeight:76,border:"0.5px solid var(--color-border-secondary)",borderRadius:"var(--border-radius-md)",padding:"9px 11px",fontSize:14,fontFamily:"'Noto Serif TC',serif",color:"var(--color-text-primary)",background:"var(--color-background-secondary)",resize:"vertical",boxSizing:"border-box" }}/>
            <button onClick={handleGenerate} disabled={loading||!traits.trim()} style={{ marginTop:9,width:"100%",padding:"11px",borderRadius:"var(--border-radius-md)",border:"none",background:loading||!traits.trim()?"var(--color-background-secondary)":"#3B6D11",color:loading||!traits.trim()?"var(--color-text-tertiary)":"#EAF3DE",fontSize:14,fontFamily:"'Noto Serif TC',serif",fontWeight:500,cursor:loading||!traits.trim()?"not-allowed":"pointer",letterSpacing:"0.05em" }}>
              {loading ? "✦ AI 生成中…" : "✦ 生成評語"}
            </button>
          </div>

          {comment && (
            <div style={{ background:"var(--color-background-primary)",border:`0.5px solid ${charOk?"#C0DD97":"#FAC775"}`,borderRadius:"var(--border-radius-lg)",padding:"14px 18px" }}>
              <div style={{ display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:9 }}>
                <span style={{ fontSize:12,color:"var(--color-text-secondary)",fontWeight:500 }}>生成評語</span>
                <span style={{ fontSize:11,padding:"2px 9px",borderRadius:20,background:charOk?"#EAF3DE":"#FAEEDA",color:charOk?"#27500A":"#633806",border:`0.5px solid ${charOk?"#C0DD97":"#FAC775"}` }}>{charCount} 字 {charOk?"✓":"（建議30-50字）"}</span>
              </div>
              <textarea value={comment} onChange={e=>{setComment(e.target.value);setSaved(false);}}
                style={{ width:"100%",minHeight:86,border:"0.5px solid var(--color-border-secondary)",borderRadius:"var(--border-radius-md)",padding:"9px 11px",fontSize:14,fontFamily:"'Noto Serif TC',serif",color:"var(--color-text-primary)",background:"var(--color-background-secondary)",resize:"vertical",lineHeight:1.8,boxSizing:"border-box" }}/>
              <button onClick={handleSave} disabled={!comment||saved} style={{ marginTop:9,width:"100%",padding:"10px",borderRadius:"var(--border-radius-md)",border:"0.5px solid",borderColor:saved?"#C0DD97":"#185FA5",background:saved?"#EAF3DE":"#E6F1FB",color:saved?"#27500A":"#0C447C",fontSize:13,fontFamily:"'Noto Serif TC',serif",fontWeight:500,cursor:saved?"default":"pointer" }}>
                {saved ? "✓ 已儲存至雲端" : "↑ 儲存評語"}
              </button>
            </div>
          )}
        </div>
      )}

      {/* ── LIST ── */}
      {view === "list" && (
        <div style={{ maxWidth:700,margin:"0 auto",padding:"18px 14px" }}>
          {loadingData ? (
            <div style={{ textAlign:"center",padding:"60px 0",color:"var(--color-text-secondary)",fontSize:14 }}>載入中…</div>
          ) : Object.keys(allData).length === 0 ? (
            <div style={{ textAlign:"center",padding:"60px 20px",color:"var(--color-text-secondary)",fontSize:14 }}>尚無任何評語紀錄。</div>
          ) : Object.keys(allData).sort((a,b)=>+a-+b).map(c=>(
            <div key={c} style={{ marginBottom:18 }}>
              <div style={{ fontSize:13,fontWeight:600,color:"#3B6D11",marginBottom:7,borderLeft:"3px solid #97C459",paddingLeft:10 }}>
                六年 {c} 班　（{Object.keys(allData[c]).length} 位）
              </div>
              <div style={{ display:"flex",flexDirection:"column",gap:7 }}>
                {Object.keys(allData[c]).sort((a,b)=>+a-+b).map(s=>{
                  const d=allData[c][s]; const cc=(d.comment||"").replace(/\s/g,"").length;
                  return (
                    <div key={s} style={{ background:"var(--color-background-primary)",border:"0.5px solid var(--color-border-tertiary)",borderRadius:"var(--border-radius-md)",padding:"11px 15px",display:"flex",gap:10,alignItems:"flex-start" }}>
                      <div style={{ width:30,height:30,borderRadius:7,background:"#E6F1FB",border:"0.5px solid #B5D4F4",display:"flex",alignItems:"center",justifyContent:"center",fontSize:12,color:"#185FA5",fontWeight:600,flexShrink:0 }}>{s}</div>
                      <div style={{ flex:1 }}>
                        <div style={{ fontSize:12,color:"var(--color-text-secondary)",marginBottom:3 }}>特質：{d.traits}</div>
                        <div style={{ fontSize:13,color:"var(--color-text-primary)",lineHeight:1.7 }}>{d.comment}</div>
                        <div style={{ fontSize:10,color:"var(--color-text-tertiary)",marginTop:3 }}>{cc} 字</div>
                      </div>
                    </div>
                  );
                })}
              </div>
            </div>
          ))}
        </div>
      )}

      {/* ── EXPORT ── */}
      {view === "export" && (
        <div style={{ maxWidth:540,margin:"0 auto",padding:"20px 14px" }}>

          {/* Stats bar */}
          {!loadingData && (
            <div style={{ display:"grid",gridTemplateColumns:"1fr 1fr",gap:10,marginBottom:16 }}>
              {[
                { label:"已儲存班級數", value:Object.keys(allData).length, color:"#3B6D11", bg:"#EAF3DE", border:"#C0DD97" },
                { label:"已儲存學生總數", value:totalSaved, color:"#185FA5", bg:"#E6F1FB", border:"#B5D4F4" },
              ].map(({label,value,color,bg,border})=>(
                <div key={label} style={{ background:bg,border:`0.5px solid ${border}`,borderRadius:"var(--border-radius-md)",padding:"12px 16px" }}>
                  <div style={{ fontSize:11,color:"var(--color-text-secondary)",marginBottom:4 }}>{label}</div>
                  <div style={{ fontSize:22,fontWeight:700,color }}>{loadingData?"…":value}</div>
                </div>
              ))}
            </div>
          )}

          {loadingData ? (
            <div style={{ textAlign:"center",padding:"40px 0",color:"var(--color-text-secondary)",fontSize:14 }}>載入資料中…</div>
          ) : Object.keys(allData).length === 0 ? (
            <div style={{ background:"var(--color-background-primary)",border:"0.5px solid var(--color-border-tertiary)",borderRadius:"var(--border-radius-lg)",padding:"32px 20px",textAlign:"center",color:"var(--color-text-secondary)",fontSize:14 }}>
              尚無評語資料可匯出。<br/>
              <span style={{ fontSize:12 }}>請先在「輸入」頁面生成並儲存評語。</span>
            </div>
          ) : (
            <>
              {/* Class selector */}
              <div style={{ background:"var(--color-background-primary)",border:"0.5px solid var(--color-border-tertiary)",borderRadius:"var(--border-radius-lg)",padding:"16px 18px",marginBottom:12 }}>
                <div style={{ fontSize:12,color:"var(--color-text-secondary)",marginBottom:10,fontWeight:500 }}>選擇匯出範圍</div>
                <div style={{ display:"flex",flexWrap:"wrap",gap:7 }}>
                  <button onClick={()=>setExportCls(0)} style={{ padding:"7px 14px",borderRadius:"var(--border-radius-md)",border:"0.5px solid",borderColor:exportCls===0?"#3B6D11":"var(--color-border-tertiary)",background:exportCls===0?"#EAF3DE":"var(--color-background-primary)",color:exportCls===0?"#27500A":"var(--color-text-primary)",fontSize:13,fontFamily:"'Noto Serif TC',serif",cursor:"pointer",fontWeight:exportCls===0?500:400 }}>
                    全部班級（{Object.keys(allData).length} 班）
                  </button>
                  {Object.keys(allData).sort((a,b)=>+a-+b).map(c=>(
                    <button key={c} onClick={()=>setExportCls(+c)} style={{ padding:"7px 14px",borderRadius:"var(--border-radius-md)",border:"0.5px solid",borderColor:exportCls===+c?"#3B6D11":"var(--color-border-tertiary)",background:exportCls===+c?"#EAF3DE":"var(--color-background-primary)",color:exportCls===+c?"#27500A":"var(--color-text-primary)",fontSize:13,fontFamily:"'Noto Serif TC',serif",cursor:"pointer",fontWeight:exportCls===+c?500:400 }}>
                      {c} 班（{Object.keys(allData[c]).length} 人）
                    </button>
                  ))}
                </div>
              </div>

              {/* Export buttons */}
              <div style={{ display:"grid",gridTemplateColumns:"1fr 1fr",gap:10,marginBottom:12 }}>
                {/* Excel */}
                <button onClick={()=>{ exportExcel(allData,exportCls); setExportStatus("excel"); setTimeout(()=>setExportStatus(""),3000); }}
                  style={{ padding:"18px 14px",borderRadius:"var(--border-radius-lg)",border:"0.5px solid #C0DD97",background:"#EAF3DE",color:"#173404",cursor:"pointer",fontFamily:"'Noto Serif TC',serif",textAlign:"center",transition:"all 0.2s" }}>
                  <div style={{ fontSize:28,marginBottom:6 }}>📊</div>
                  <div style={{ fontSize:14,fontWeight:600,marginBottom:3 }}>匯出 Excel</div>
                  <div style={{ fontSize:11,color:"#3B6D11" }}>.xlsx 試算表格式</div>
                  <div style={{ fontSize:10,color:"#5F5E5A",marginTop:4 }}>含座號、特質、評語、字數</div>
                  <div style={{ marginTop:8,padding:"4px 10px",borderRadius:20,background:exportStatus==="excel"?"#97C459":"#C0DD97",fontSize:11,color:"#27500A",transition:"all 0.3s" }}>
                    {exportStatus==="excel"?"✓ 下載中！":"點擊下載"}
                  </div>
                </button>

                {/* Word */}
                <button onClick={()=>{ exportWord(allData,exportCls); setExportStatus("word"); setTimeout(()=>setExportStatus(""),3000); }}
                  style={{ padding:"18px 14px",borderRadius:"var(--border-radius-lg)",border:"0.5px solid #B5D4F4",background:"#E6F1FB",color:"#042C53",cursor:"pointer",fontFamily:"'Noto Serif TC',serif",textAlign:"center",transition:"all 0.2s" }}>
                  <div style={{ fontSize:28,marginBottom:6 }}>📝</div>
                  <div style={{ fontSize:14,fontWeight:600,marginBottom:3 }}>匯出 Word</div>
                  <div style={{ fontSize:11,color:"#185FA5" }}>.doc 文件格式</div>
                  <div style={{ fontSize:10,color:"#5F5E5A",marginTop:4 }}>含班級表格與評語排版</div>
                  <div style={{ marginTop:8,padding:"4px 10px",borderRadius:20,background:exportStatus==="word"?"#85B7EB":"#B5D4F4",fontSize:11,color:"#0C447C",transition:"all 0.3s" }}>
                    {exportStatus==="word"?"✓ 下載中！":"點擊下載"}
                  </div>
                </button>
              </div>

              {/* Format notes */}
              <div style={{ background:"var(--color-background-primary)",border:"0.5px solid var(--color-border-tertiary)",borderRadius:"var(--border-radius-lg)",padding:"14px 18px" }}>
                <div style={{ fontSize:12,fontWeight:500,color:"var(--color-text-secondary)",marginBottom:10 }}>格式說明</div>
                {[
                  ["📊 Excel 格式", "每個班級獨立工作表，欄位含座號、學生特質、評語、字數，字數超出範圍以橙色標示，方便篩選與修改。"],
                  ["📝 Word 格式", "每班一個表格區塊，標楷體排版，奇偶行底色交替，字數不足30或超過50字會以不同顏色標示，適合直接列印填報。"],
                ].map(([title, desc])=>(
                  <div key={title} style={{ marginBottom:8 }}>
                    <div style={{ fontSize:12,fontWeight:500,color:"var(--color-text-primary)",marginBottom:2 }}>{title}</div>
                    <div style={{ fontSize:11,color:"var(--color-text-secondary)",lineHeight:1.6 }}>{desc}</div>
                  </div>
                ))}
              </div>
            </>
          )}
        </div>
      )}

      {/* ── QR ── */}
      {view === "qr" && (
        <div style={{ maxWidth:380,margin:"0 auto",padding:"24px 14px",textAlign:"center" }}>
          <div style={{ background:"var(--color-background-primary)",border:"0.5px solid var(--color-border-tertiary)",borderRadius:"var(--border-radius-lg)",padding:"24px 20px",marginBottom:12 }}>
            <div style={{ fontSize:15,fontWeight:600,color:"var(--color-text-primary)",marginBottom:5 }}>掃描 QR Code 進入</div>
            <div style={{ fontSize:12,color:"var(--color-text-secondary)",marginBottom:18 }}>將此頁面分享給其他老師使用</div>
            <div style={{ display:"flex",justifyContent:"center",marginBottom:14 }}>
              <img src={`https://api.qrserver.com/v1/create-qr-code/?size=200x200&data=${encodeURIComponent(appUrl)}&bgcolor=ffffff&color=27500A`} alt="QR Code" style={{ width:200,height:200,borderRadius:8 }}/>
            </div>
            <div style={{ fontSize:10,color:"var(--color-text-tertiary)",wordBreak:"break-all",padding:"7px 10px",background:"var(--color-background-secondary)",borderRadius:"var(--border-radius-md)",fontFamily:"monospace",marginBottom:12 }}>{appUrl}</div>
            <button onClick={()=>navigator.clipboard.writeText(appUrl).then(()=>alert("已複製網址！"))} style={{ width:"100%",padding:"9px",borderRadius:"var(--border-radius-md)",border:"0.5px solid #B5D4F4",background:"#E6F1FB",color:"#0C447C",fontSize:13,fontFamily:"'Noto Serif TC',serif",cursor:"pointer" }}>複製網址</button>
          </div>
          <div style={{ background:"var(--color-background-primary)",border:"0.5px solid var(--color-border-tertiary)",borderRadius:"var(--border-radius-lg)",padding:"14px 18px",textAlign:"left" }}>
            <div style={{ fontSize:12,fontWeight:500,color:"var(--color-text-primary)",marginBottom:8 }}>使用說明</div>
            {["選擇班級（1–10 班）","選擇學生座號（1–27 號）","輸入學生特質關鍵詞","點擊「生成評語」取得 AI 評語","確認後點「儲存」，資料存入雲端","「匯出」頁可下載 Word / Excel"].map((t,i)=>(
              <div key={i} style={{ display:"flex",gap:8,alignItems:"flex-start",marginBottom:6,fontSize:12,color:"var(--color-text-secondary)" }}>
                <span style={{ width:18,height:18,borderRadius:9,background:"#EAF3DE",color:"#27500A",fontSize:10,fontWeight:600,display:"flex",alignItems:"center",justifyContent:"center",flexShrink:0 }}>{i+1}</span>{t}
              </div>
            ))}
          </div>
        </div>
      )}
    </div>
  );
}
