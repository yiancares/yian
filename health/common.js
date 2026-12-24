// 健檢基本資料：填寫頁與彙整頁共用
const $=id=>document.getElementById(id);
const esc=s=>String(s==null?"":s).replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const SHEET="工作表1";
// 醫院公版 A～N 欄順序
const COLS=["dept","name","sex","birth","id","hire","emp","tel","addr","note","plan","special","nation","mail"];
const half=s=>String(s==null?"":s).normalize("NFKC").trim();
const digits=s=>half(s).replace(/\D/g,"");
function idOK(id){ // 身分證與新式居留證檢查碼；舊式居留證（第二碼 A-D）只看格式
  if(/^[A-Z][A-D]\d{8}$/.test(id)) return true;
  if(!/^[A-Z][1289]\d{8}$/.test(id)) return false;
  const n="ABCDEFGHJKLMNPQRSTUVXYWZIO".indexOf(id[0])+10;
  let t=Math.floor(n/10)+(n%10)*9; for(let i=1;i<9;i++) t+=+id[i]*(9-i);
  return (t+ +id[9])%10===0;
}
function cleanAddr(a){ // 醫院規定：不要郵遞區號、里、鄰
  a=half(a).replace(/\s+/g,"").replace(/^[(（]?\d{3,6}[)）]?/,"");
  a=a.replace(/([區鄉鎮市])[^\d區鄉鎮市路街道段巷村]{1,4}里(?=\d+鄰)/,"$1").replace(/\d+鄰/,"");
  return a.replace(/([區鄉鎮])[^\d區鄉鎮市路街道段巷村里]{1,3}里(?=[^區鄉鎮市路街道段巷村\d]{1,6}(?:路|街|大道))/,"$1");
}
function rocOK(s){ // 民國 yymmdd / yyymmdd
  const m=/^(\d{2,3})(\d{2})(\d{2})$/.exec(s); if(!m) return false;
  const d=new Date(+m[1]+1911,+m[2]-1,+m[3]); return d.getMonth()===+m[2]-1&&d.getDate()===+m[3]&&d<=new Date();
}
function check(p){
  const e=[]; if(!p.name) e.push("姓名"); if(!/^[男女]$/.test(p.sex)) e.push("性別");
  if(!rocOK(p.birth)) e.push("生日"); if(!idOK(p.id)) e.push("身分證字號"); if(p.tel&&!/^09\d{8}$/.test(p.tel)) e.push("手機"); return e;
}
async function buildXlsx(list){
  const r=await fetch("health/template.xlsx"); if(!r.ok) throw new Error("範本讀取失敗，請確認網路後再試");
  const wb=new ExcelJS.Workbook(); await wb.xlsx.load(await r.arrayBuffer());
  const ws=wb.getWorksheet(SHEET);
  list.forEach((p,i)=>COLS.forEach((k,c)=>{ const cell=ws.getCell(i+2,c+1); cell.numFmt="@"; if(p[k]) cell.value=String(p[k]); }));
  return new Blob([await wb.xlsx.writeBuffer()],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"});
}
function download(blob,name){ const u=URL.createObjectURL(blob),a=document.createElement("a"); a.href=u; a.download=name; document.body.appendChild(a); a.click(); a.remove(); setTimeout(()=>URL.revokeObjectURL(u),60000); }
function stamp(){ const d=new Date(); return d.getFullYear()+String(d.getMonth()+1).padStart(2,"0")+String(d.getDate()).padStart(2,"0"); }
const GAS_URL="https://script.google.com/macros/s/AKfycbyGv6f0CgUNkSf5aVNWtf5s4xnmwNRdAHVVM57L4TKc6JQ7i8ImVsFclrE-T0Vv5Ei7/exec";
async function api(body){ let r; try{ r=await fetch(GAS_URL,{method:"POST",headers:{"Content-Type":"text/plain;charset=utf-8"},body:JSON.stringify(body)}); r=await r.json(); }catch(e){ throw new Error("連不上網路，資料還在，請再按一次"); } if(!r.ok){ const e=new Error(r.error||"失敗，請再試一次"); e.code=r.error; throw e; } return r; }
