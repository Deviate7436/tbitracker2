// Service order (.docx) — shared by the app (Export button) and the
// weekly Netlify function (netlify/functions/weekly-service-order.mjs).
// Keep this file free of React and browser-only APIs.
import { HebrewCalendar, HDate, flags } from "@hebcal/core";
import { getLeyningOnDate } from "@hebcal/leyning";
import { getTriennialForParshaHaShavua } from "@hebcal/triennial";
import { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, Header, AlignmentType, WidthType, BorderStyle, ShadingType, VerticalAlign, LevelFormat } from "docx";

// Fallback for the server: mirrors isInHiddenSection in App.jsx (parts 5/6/7, retired BAH cards).
const SO_RETIRED = [1,2,3,4,5,6].map(n=>`Blessing After Haftarah – part ${n}`);
export function soDefaultHidden(p,learner){
  if(p&&SO_RETIRED.includes(p.name))return true;
  const rs=learner?.category==="rs_learner";
  if(p.part===5)return rs||!learner?.show_torah_service;
  if(p.part===6)return rs||!learner?.show_shacharit;
  if(p.part===7)return rs||!learner?.show_maariv;
  return false;
}
const SO_MAARIV_PART = 7;

// ── Service Order export (.docx) ─────────────────────────────────────────────
// Builds a Word document in the TBI service-order format for one learner.
// Rows are led by the learner only when the matching prayer/reading card is
// visible on the tracker and has status "Learned" or "Needs Review".
const SO_QUALIFYING_STATUSES = ["Learned","Needs Review"];
const soNorm = s => String(s||"").toLowerCase().replace(/[^a-z0-9]/g,"");
const SO_MATCH = {
  shalomAleichem: n => n.startsWith("shalomaleichem"),
  shema: n => n.startsWith("shemapart") || n==="shema" || n.startsWith("shemavahavta") || n.startsWith("vahavta"),
  shemaEchad: n => n.includes("shemaechadgadlu"),
  vshamru: n => n.startsWith("vshamru") || n.startsWith("veshamru"),
  fridayKiddush: n => n.includes("fridaynightkiddush"),
  aleinu: n => n.startsWith("aleinu"),
  tallit: n => n.includes("tallitblessing"),
  torahBlessings: n => n.startsWith("torahblessing"),
  maftir: n => n.includes("maftir"),
  haftarah: n => n.includes("haftarahreading") || n.includes("blessingbeforehaftarah") || n.includes("blessingafterhaftarah") || n.includes("blessingsafterhaftarah"),
  einKamocha: n => n.includes("einkamocha"),
  avHarachamim: n => n.includes("avharachamim"),
  beiAna: n => n.includes("beiana"),
  yehalelu: n => n.startsWith("yehalelu"),
  eitzChayim: n => n.includes("eitzchayim"),
  shocheinAd: n => n.includes("shocheinad"),
  yishtabach: n => n.includes("yishtabach"),
  chatziKaddish: n => n==="chatzikaddish",
  barchu: n => n.startsWith("barchu"),
  yotzerOr: n => n.includes("yotzeror"),
  elAdon: n => n.startsWith("eladon"),
  titbarach: n => n.includes("titbarach"),
  ahavahRabah: n => n.includes("ahavahrabah"),
  ldorVador: n => n.startsWith("ldorvador"),
  avot: n => n==="avot",
  gvurot: n => n.includes("gvurot"),
  kedusha: n => n==="kedusha",
  osehShalom: n => n.includes("osehshalom"),
  kaddishShalem: n => n==="kaddishshalem",
};

// ── Hebrew calendar (@hebcal/core, Diaspora) ────────────────────────────────
// Lev Shalem page numbers for special-Shabbat rows.
const SO_PAGES = {hallel:"316", alHanissim:"430", rcMusaf:"193-202", festivalMusaf:"343-354", fridayVeshamru:"46"};
const SO_MONTH_EN = {Tishrei:"Tishrei",Cheshvan:"Marcheshvan",Kislev:"Kislev",Tevet:"Tevet","Sh'vat":"Shevat",Adar:"Adar","Adar I":"Adar I","Adar II":"Adar II",Nisan:"Nisan",Iyyar:"Iyar",Sivan:"Sivan",Tamuz:"Tammuz",Av:"Av",Elul:"Elul"};
const SO_MONTH_HE = {Cheshvan:"מרחשון",Kislev:"כסלו",Tevet:"טבת","Sh'vat":"שבט",Adar:"אדר","Adar I":"אדר א׳","Adar II":"אדר ב׳",Nisan:"ניסן",Iyyar:"אייר",Sivan:"סיון",Tamuz:"תמוז",Av:"אב",Elul:"אלול"};
const SO_DAY_HE = ["ראשון","שני","שלישי","רביעי","חמישי","שישי","שבת קודש"];
const SO_DAY_EN = ["Sunday","Monday","Tuesday","Wednesday","Thursday","Friday","Saturday"];
function soUTCDate(iso, addDays=0){const d=new Date(iso+"T12:00:00Z");d.setUTCDate(d.getUTCDate()+addDays);return d;}
function soLocalDate(iso, addDays=0){const [y,m,d]=iso.split("-").map(Number);return new Date(y,m-1,d+addDays,12);}
function soEvents(iso, addDays=0){
  const dt=soLocalDate(iso,addDays);
  return HebrewCalendar.calendar({start:dt,end:dt,il:false,sedrot:false,shabbatMevarchim:true,noMinorFast:true,noModern:true});
}
function soBirkatHachodesh(saturdayISO){
  try{
    for(let k=1;k<=8;k++){
      const hd=new HDate(soLocalDate(saturdayISO,k));
      if(hd.getDate()!==1)continue;
      const mName=hd.getMonthName();
      if(mName==="Tishrei")return null; // no Birkat Hachodesh before Rosh Hashanah
      const twoDays=new HDate(soLocalDate(saturdayISO,k-1)).getDate()===30;
      const start=twoDays?k-1:k;
      if(start<1||start>7)return null;
      const d1=soLocalDate(saturdayISO,start).getDay();
      const d2=twoDays?soLocalDate(saturdayISO,k).getDay():null;
      const eve=SO_DAY_EN[(d1+6)%7];
      const hebrew=`ראש חדש ${SO_MONTH_HE[mName]||mName} יהיה ביום ${SO_DAY_HE[d1]}${d2!=null?` וביום ${SO_DAY_HE[d2]}`:""}`;
      const english=d2!=null?`${eve} night, ${SO_DAY_EN[d1]}, and ${SO_DAY_EN[d2]}`:`${eve} night and ${SO_DAY_EN[d1]}`;
      return {month:SO_MONTH_EN[mName]||mName,hebrew,english};
    }
  }catch(e){console.error("Birkat Hachodesh calc failed:",e);}
  return null;
}
// Everything special about a Shabbat (Saturday ISO date) and its Friday evening.
function soSpecials(saturdayISO){
  const out={rc:false,rcMonth:null,chanukah:false,chanukahDay:null,cholHamoed:null,parsha:null,machar:false,mevarchim:false,friChanukah:false,friRC:false,labels:[],fridayLabels:[]};
  try{
    const evs=soEvents(saturdayISO);
    const has=(f)=>evs.filter(e=>e.getFlags()&f);
    const rcEv=has(flags.ROSH_CHODESH)[0];
    if(rcEv){out.rc=true;out.rcMonth=SO_MONTH_EN[new HDate(soLocalDate(saturdayISO)).getMonthName()]||"";}
    const hd=new HDate(soLocalDate(saturdayISO));
    if(hd.getDate()===30){out.rc=true;out.rcMonth=SO_MONTH_EN[new HDate(soLocalDate(saturdayISO,1)).getMonthName()]||"";}
    // hebcal lists "Chanukah: N Candles" on the day whose evening lights candle N, and "Chanukah: 8th Day" on the last day.
    const chDay=(ev)=>{const t=ev.render("en");if(/8th Day/.test(t))return 8;const m=t.match(/(\d+)\s*Candle/);return m?Number(m[1])-1:null;};
    const chEv=evs.find(e=>/^Chanukah/.test(e.getDesc()));
    if(chEv){const d=chDay(chEv);if(d&&d>=1){out.chanukah=true;out.chanukahDay=d;}}
    if(has(flags.CHOL_HAMOED).length)out.cholHamoed=hd.getMonthName()==="Nisan"?"Pesach":"Sukkot";
    const sp=has(flags.SPECIAL_SHABBAT).map(e=>e.render("en"))[0];
    if(sp)out.parsha=sp; // e.g. "Shabbat Shekalim"
    out.mevarchim=has(flags.SHABBAT_MEVARCHIM).length>0;
    const sunRC=soEvents(saturdayISO,1).some(e=>e.getFlags()&flags.ROSH_CHODESH);
    if(sunRC&&!out.rc)out.machar=true;
    const friEvs=soEvents(saturdayISO,-1);
    out.friChanukah=friEvs.some(e=>/^Chanukah/.test(e.getDesc())&&!/8th Day/.test(e.render("en")));
    out.friRC=out.rc; // Friday evening is already Shabbat Rosh Chodesh
  }catch(e){console.error("Special Shabbat calc failed:",e);}
  if(out.rc)out.labels.push(`Shabbat Rosh Chodesh${out.rcMonth?` ${out.rcMonth}`:""}`);
  if(out.chanukah)out.labels.push(`Shabbat Chanukah${out.chanukahDay?` (Day ${out.chanukahDay})`:""}`);
  if(out.cholHamoed)out.labels.push(`Shabbat Chol HaMoed ${out.cholHamoed}`);
  if(out.parsha)out.labels.push(out.parsha);
  if(out.machar)out.labels.push("Shabbat Machar Chodesh");
  if(out.mevarchim)out.labels.push("Shabbat Mevarchim");
  if(out.friRC)out.fridayLabels.push(`Rosh Chodesh${out.rcMonth?` ${out.rcMonth}`:""}`);
  if(out.friChanukah)out.fridayLabels.push("Chanukah");
  return out;
}
function soLongDate(iso,addDays=0){
  return soUTCDate(iso,addDays).toLocaleDateString("en-US",{month:"long",day:"numeric",year:"numeric",timeZone:"UTC"});
}
function soPageRange(pages){
  const nums=pages.map(p=>String(p??"").trim()).filter(Boolean);
  if(!nums.length)return "";
  const ints=nums.flatMap(p=>p.split(/[-–]/).map(x=>parseInt(x,10))).filter(n=>!isNaN(n));
  if(ints.length&&nums.every(p=>/^\d+([-–]\d+)?$/.test(p))){const lo=Math.min(...ints),hi=Math.max(...ints);return lo===hi?`${lo}`:`${lo}-${hi}`;}
  return [...new Set(nums)].join(", ");
}

// ── Torah readers from tbitorah.org (tbi-torah Supabase, public read) ──────
const TORAH_SUPA_URL = "https://bnbtamhdxuomnrkiexhj.supabase.co";
const TORAH_SUPA_KEY = "sb_publishable_uNnl9eXeLLdSBby32v7OdA_y92qA-EC"; // publishable key, already public in tbitorah.org
function soAliyahRanges(nums){
  const n=[...nums].sort((a,b)=>a-b);const out=[];
  for(let i=0;i<n.length;){let j=i;while(j+1<n.length&&n[j+1]===n[j]+1)j++;out.push(j>i?`${n[i]}-${n[j]}`:`${n[i]}`);i=j+1;}
  return out.join(", ");
}
// Returns {lines:["TBI CLERGY 1, 3-7","MICHAEL BENDER 2"], assigned, clergy} or null if no readings / unreachable.
export async function fetchTorahReaders(saturdayISO){
  if(!saturdayISO)return null;
  const q=cols=>fetch(`${TORAH_SUPA_URL}/rest/v1/readings?date=eq.${saturdayISO}&select=aliyah_label,requests(${cols})`,{headers:{apikey:TORAH_SUPA_KEY}});
  try{
    let res=await q("congregant_name,status,request_type,created_at");
    if(!res.ok)res=await q("congregant_name,status");
    if(!res.ok)return null;
    const rows=await res.json();
    const byAliyah={};
    for(const r of rows||[]){
      const n=parseInt(r.aliyah_label,10);
      if(!(n>=1&&n<=7))continue; // aliyot 1-7 only; Maftir is the learner's own row
      let best=null;
      for(const q2 of r.requests||[]){
        if(q2.status!=="approved")continue;
        if(q2.request_type&&q2.request_type!=="reading")continue;
        if(!best||(q2.created_at||"")>(best.created_at||""))best=q2;
      }
      const name=(best?.congregant_name||"").trim();
      byAliyah[n]=name?name.toUpperCase():"TBI CLERGY";
    }
    const nums=Object.keys(byAliyah).map(Number).sort((a,b)=>a-b);
    if(!nums.length)return null;
    const groups=[];
    for(const n of nums){let g=groups.find(x=>x.name===byAliyah[n]);if(!g){g={name:byAliyah[n],nums:[]};groups.push(g);}g.nums.push(n);}
    const lines=groups.map(g=>`${g.name} ${soAliyahRanges(g.nums)}`);
    const clergy=nums.filter(n=>byAliyah[n]==="TBI CLERGY").length;
    return {lines,assigned:nums.length-clergy,clergy};
  }catch(e){console.error("tbitorah.org readers fetch failed:",e);return null;}
}

// ── Torah / haftarah verses (@hebcal/leyning + @hebcal/triennial, Diaspora) ──
// Checked against Luah 5787 (pp. 87-88): triennial aliyot, 2nd-scroll maftir and haftarah match.
function soBook(b){return String(b||"").replace(/^II /,"2 ").replace(/^I /,"1 ");}
function soRange(k,b,e){
  if(!b)return "";
  const [c1,v1]=String(b).split(":"),[c2,v2]=String(e||b).split(":");
  const tail=c1===c2?`${v2}`:`${c2}:${v2}`;
  return `${soBook(k)} ${c1}:${v1}${(c1===c2&&v1===v2)?"":`–${tail}`}`;
}
function soHaftarahText(h){return h?soBook(String(h)).replace(/(\d)-(\d)/g,"$1–$2").replace(/; /g,"; "):"";}
// {main:"Genesis 41:53–43:15", extras:["Numbers 7:54–8:4"], haftarah:"1 Kings 7:40–50"} or null
function soVerses(saturdayISO, extraCount){
  try{
    const dt=soLocalDate(saturdayISO);
    const ley=getLeyningOnDate(new HDate(dt),false);
    if(!ley)return null;
    const fk=ley.fullkriyah||{};
    const mainKeys=extraCount>=2?["1","2","3","4","5","6"]:["1","2","3","4","5","6","7"];
    let aliyot=null;
    const pe=HebrewCalendar.calendar({start:dt,end:dt,il:false,sedrot:true}).find(e=>e.getFlags()&flags.PARSHA_HASHAVUA);
    if(pe){try{aliyot=getTriennialForParshaHaShavua(pe,false)?.aliyot||null;}catch(e){aliyot=null;}}
    const src=aliyot||fk; // Chol HaMoed etc. have no weekly parashah → festival reading
    const first=src[mainKeys[0]], last=src[mainKeys[mainKeys.length-1]];
    const main=first&&last?(first.k===last.k?soRange(first.k,first.b,last.e):`${soRange(first.k,first.b,first.e)} … ${soRange(last.k,last.b,last.e)}`):"";
    const extraKeys=extraCount>=2?["7","M"]:extraCount===1?["M"]:[];
    const extras=extraKeys.map(k=>fk[k]?soRange(fk[k].k,fk[k].b,fk[k].e):"");
    return {main,extras,haftarah:soHaftarahText(ley.haftara)};
  }catch(e){console.error("Leyning lookup failed:",e);return null;}
}

// ── Service-order data model ────────────────────────────────────────────────
// Row text markup: *italic*, "\n" = line break. hl: "who"/"prayer" highlight colors.
export function buildServiceOrderModel(learner, prayers, readers=null, {isHidden=soDefaultHidden}={}){
  const first=(learner.name||"Learner").trim().split(/\s+/)[0];
  const qualCards=(prayers||[]).filter(p=>!isHidden(p,learner)&&Number(p.part)!==SO_MAARIV_PART&&SO_QUALIFYING_STATUSES.includes(p.status));
  const qualified=qualCards.map(p=>soNorm(p.name));
  const has=key=>qualified.some(n=>SO_MATCH[key](n));
  const pagesFor=key=>soPageRange(qualCards.filter(p=>SO_MATCH[key](soNorm(p.name))).map(p=>p.page));
  const sat=learner.date_of_service;
  const Y="yellow", CY="cyan", GR="green";

  const sp=sat?soSpecials(sat):{labels:[],fridayLabels:[]};
  // Friday list: {text, page}
  const fridayItems=[
    ["Shalom Aleichem","shalomAleichem"],
    ["Shema - V’ahavta - L’maan","shema"],
    ["Veshamru","vshamru",SO_PAGES.fridayVeshamru],
    ["Friday Night Kiddush","fridayKiddush"],
    ["Aleinu","aleinu"],
  ].filter(([,k])=>has(k)).map(([text,k,fixed])=>({text,page:fixed||pagesFor(k)}));
  // Friday specials (informational, not highlighted)
  const fridayNotes=[];
  if(sp.friChanukah)fridayNotes.push({text:"Al HaNissim (Chanukah)",page:SO_PAGES.alHanissim});

  // Row helpers
  const R=(who,page,text,time="",opts={})=>({type:"row",who,page,text,time,...opts});
  const S=title=>({type:"section",title});
  // Multi-prayer row: learner leads all → learner; some → "Cantor & Learner" with a note.
  function multi(defaultWho,page,text,time,parts){
    const q=parts.filter(([,k])=>has(k));
    if(!q.length)return R(defaultWho,page,text,time);
    if(q.length===parts.length)return R(first,page,text,time,{hlWho:Y,hlPrayer:Y});
    return R(`${defaultWho||"Cantor"} & ${first}`,page,`${text}\n${first}: ${q.map(([l])=>l).join(", ")}`,time,{hlWho:Y,hlPrayer:Y});
  }
  function single(defaultWho,page,text,time,key,leadText){
    return has(key)?R(first,page,leadText||text,time,{hlWho:Y,hlPrayer:Y}):R(defaultWho,page,text,time);
  }

  const torahLead=has("torahBlessings")||has("maftir");
  const torahText=has("maftir")?(has("torahBlessings")?"Torah blessings & torah reading":"Maftir torah reading"):"Torah blessings";
  const birkat=sp.mevarchim&&sat?soBirkatHachodesh(sat):null;
  // Hallel: full on Chanukah and Chol HaMoed Sukkot; partial on Rosh Chodesh and Chol HaMoed Pesach
  const hallel=sp.chanukah||sp.cholHamoed==="Sukkot"?"Hallel":(sp.rc||sp.cholHamoed==="Pesach")?"Hallel (partial)":null;
  // Torah scrolls: main + one per special
  const extraScrolls=[];
  if(sp.rc)extraScrolls.push(`Rosh Chodesh${sp.chanukah||sp.parsha?"":" – Maftir"}`);
  if(sp.cholHamoed)extraScrolls.push(`${sp.cholHamoed} – Maftir`);
  if(sp.chanukah)extraScrolls.push(`Chanukah – Maftir`);
  if(sp.parsha&&/Shekalim|Zachor|Parah|HaChodesh/.test(sp.parsha))extraScrolls.push(`${sp.parsha.replace(/^Shabbat /,"")} – Maftir`);
  const ordinal=["2nd","3rd","4th"];
  const verses=sat?soVerses(sat,extraScrolls.length):null;
  const scrollLines=extraScrolls.map((t,i)=>`${ordinal[i]} Torah: ${t}${verses?.extras?.[i]?`, ${verses.extras[i]}`:""}`);
  // Haftarah precedence
  let haftarahNote="";
  if(sp.chanukah)haftarahNote="Chanukah haftarah";
  else if(sp.parsha&&/Shekalim|Zachor|Parah|HaChodesh/.test(sp.parsha))haftarahNote=`${sp.parsha} haftarah`;
  else if(sp.cholHamoed)haftarahNote=`Chol HaMoed ${sp.cholHamoed} haftarah`;
  else if(sp.rc)haftarahNote="Shabbat Rosh Chodesh haftarah";
  else if(sp.parsha)haftarahNote=`${sp.parsha} haftarah`;
  else if(sp.machar)haftarahNote="Machar Chodesh haftarah";
  const megillah=sp.cholHamoed==="Sukkot"?"Kohelet (Ecclesiastes)":sp.cholHamoed==="Pesach"?"Shir HaShirim (Song of Songs)":null;
  const musaf=sp.rc?{page:SO_PAGES.rcMusaf,text:"Rosh Chodesh Musaf"}:sp.cholHamoed?{page:SO_PAGES.festivalMusaf,text:"Festival Musaf"}:null;
  const parashah=(learner.parashah||"").trim();
  const hebName=(learner.hebrew_name||"").trim();

  const rows=[
    S("PESUKEI DEZIMRA"),
    R("Cantor & Rabbi","103-111","Birchot Hashachar","9:30"),
    R("Cantor","122-147","Pesukei Dezimra","9:45"),
    S("SHACHARIT"),
    multi("","147-148","*Shochein ad* through *Chatzi Kaddish*","9:50",[["Shochein Ad","shocheinAd"],["Yishtabach","yishtabach"],["Chatzi Kaddish","chatziKaddish"]]),
    has("tallit")?R(`${first} & Parents`,"","Presentation of Tallit","",{hlWho:Y,hlPrayer:CY}):R("Parents","","Presentation of Tallit","",{hlPrayer:CY}),
    multi("Cantor","149-154","*Barchu*\nthrough *Ahavah Rabah*","",[["Bar'chu","barchu"],["Yotzer Or","yotzerOr"],["El Adon","elAdon"],["Titbarach","titbarach"],["Ahavah Rabah","ahavahRabah"]]),
    single("Cantor","155-156","*Shema / V’ahavta-L’ma’an*","10:00","shema"),
    multi("Cantor","157","*L’dor vador hu kayam*\nthrough *tzur yisra’el*","",[["L'dor Vador","ldorVador"]]),
    multi("","159-161","*Avot* through *Kedusha*","10:10",[["Avot","avot"],["G'vurot","gvurot"],["Kedusha","kedusha"]]),
    multi("","162-166","Quiet amidah","",[["Oseh Shalom","osehShalom"]]),
    ...(sp.chanukah?[R("",SO_PAGES.alHanissim,"Al HaNissim (Chanukah)\n*Shacharit & Musaf Amidah*")]:[]),
    ...(hallel?[R("Cantor",SO_PAGES.hallel,hallel)]:[]),
    multi("","167","Kaddish Shalem","",[["Kaddish Shalem","kaddishShalem"]]),
    ...(megillah?[R("","",`Megillah: ${megillah}`)]:[]),
    S("TORAH SERVICE"),
    multi("Cantor","168","*Ein Kamocha* through *Ki Mitziyon*","10:20",[["Ein Kamocha","einKamocha"],["Av Harachamim - Ki Mitziyon","avHarachamim"]]),
    R("Rabbi","","Prayer before ark"),
    single("Cantor","170","*Bei ana racheitz*","","beiAna"),
    R("Rabbi","","L’dor Vador passing of sefer torah","",{hlWho:CY,hlPrayer:CY}),
    has("shemaEchad")
      ?R(first,"171","*Shema-Echad-Gadlu*\nThen process with Torah","10:30",{hlWho:Y,hlPrayer:Y})
      :R("Cantor","171","*Shema-Echad-Gadlu*\nThen process with Torah","10:30"),
    R(first,"","D’var Torah","",{hlWho:Y,hlPrayer:Y}),
    R("Rabbi","","Torah reading intro","10:40"),
    R("","",`**Torah Readings${parashah?` – ${parashah}`:""}**${verses?.main?`\n${verses.main}`:""}${scrollLines.length?`\n${scrollLines.join("\n")}`:""}\n${readers?.lines?.length?readers.lines.join("\n"):"Read by Cantor Childs"}`),
    R("Cantor","174","Chatzi kaddish","11:10"),
    R("","","V’zot hatorah"),
    R("","",`Cantor calls maftir aliyah${hebName?`\n${/[\u0590-\u05FF]/.test(hebName)?"@@":""}${hebName}`:""}`),
    torahLead?R(first,"",torahText,"",{hlWho:Y,hlPrayer:Y}):R("Cantor","","Torah blessings & torah reading"),
    R("Rabbi","","Haftarah Intro"),
    single("Cantor","175",`Haftarah with blessings${haftarahNote?`\n*${haftarahNote}*`:""}${verses?.haftarah?`\n${verses.haftarah}`:""}`,"11:20","haftarah"),
    R("Cantor","","Siman Tov (candy!)"),
    R("Guest","177-178","Prayers for Our Country, Israel, Peace","",{shadeWho:"D9EAD3"}),
    ...(birkat?[R("","",`Birkat Hachodesh\n@@${birkat.hebrew}\n*${birkat.english}*`)]:[]),
    R("Cantor","181","*Ashrei*"),
    has("yehalelu")
      ?R(first,"183","*Yehalelu* & *Hodo al eretz*\nProcess with torah","",{hlWho:Y,hlPrayer:Y})
      :R("","183","*Yehalelu* & *Hodo al eretz*\nProcess with torah"),
    ...(has("eitzChayim")?[R(first,"184","*Eitz Chayim*","",{hlWho:Y,hlPrayer:Y})]:[]),
    R("Rabbi","","Sermon"),
    R("Cantor","184","Chatzi Kaddish","11:50"),
    ...(musaf?[R("",musaf.page,musaf.text)]:[R("","185-187","Avot through Kedusha"),R("","188-192","Quiet Amidah")]),
    R("","203","Kaddish Shalem"),
    R("Rabbi","","Charge for B/M","12:00"),
    R("TBI Rep","","Gifts for B/M","",{shadeWho:"D9EAD3"}),
    R("Cantor","204","*Ein Keloheinu*"),
    single("Cantor","205","Aleinu","","aleinu"),
    R("Rabbi","207","Yahrtzeit list & Kaddish Yatom"),
    R("Cantor","211","*Adon Olam*"),
    R("President","","Announcements","12:10"),
    single("Cantor","77","V’shamru & Kiddush","12:15","vshamru"),
  ];
  return {first,fullName:learner.name||"Learner",sat,fridayItems,fridayNotes,rows,birkat,specials:sp.labels,fridaySpecials:sp.fridayLabels};
}

// ── .docx writer ────────────────────────────────────────────────────────────
export function serviceOrderFileName(learner){
  const safeName=(learner.name||"Learner").replace(/[\\/:*?"<>|]+/g,"").trim();
  return `Service Order - ${safeName} - ${learner.date_of_service}.docx`;
}
// Returns {doc, model, fileName}; caller packs it (Packer.toBlob in the browser, toBuffer on the server).
export function buildServiceOrderDocument(learner, prayers, readers=null, opts={}){
  if(!learner?.date_of_service)throw new Error("This learner has no date of service.");
  const m=buildServiceOrderModel(learner,prayers,readers,opts);
  const FONT="Arial";
  const W=[1700,1100,5360,1200]; // Letter, 1" margins → 9360 DXA
  const border={style:BorderStyle.SINGLE,size:4,color:"000000"};
  const borders={top:border,bottom:border,left:border,right:border};
  const title=(text,size=20)=>new Paragraph({alignment:AlignmentType.CENTER,children:[new TextRun({text,bold:true,font:FONT,size})]});
  const headerBlock=(label,dateText)=>[
    title(`${label} - ${m.fullName} B’nei Mitzvah`),
    title("Temple Beth Israel"),
    title(dateText),
  ];
  // Markup → runs: **bold**, *italic*, "@@" prefix = Hebrew RTL line
  function runsFor(line,{highlight,bold:baseBold}={}){
    const isHe=line.startsWith("@@");
    const text=isHe?line.slice(2):line;
    const out=[];
    const re=/(\*\*[^*]+\*\*|\*[^*]+\*)/g;let last=0,mm;
    const push=(t,o={})=>{if(t)out.push(new TextRun({text:t,font:FONT,size:20,bold:baseBold||o.bold,italics:o.italics,highlight,rightToLeft:isHe}));};
    while((mm=re.exec(text))){push(text.slice(last,mm.index));const tok=mm[0];if(tok.startsWith("**"))push(tok.slice(2,-2),{bold:true});else push(tok.slice(1,-1),{italics:true});last=mm.index+tok.length;}
    push(text.slice(last));
    return out;
  }
  const cellParas=(text,opts)=>String(text||"").split("\n").map(line=>new Paragraph({alignment:AlignmentType.CENTER,bidirectional:line.startsWith("@@"),children:runsFor(line,opts)}));
  const cell=(text,i,{fill,highlight,bold,color,span}={})=>new TableCell({
    borders,width:{size:span?W.reduce((a,b)=>a+b,0):W[i],type:WidthType.DXA},columnSpan:span||undefined,
    verticalAlign:VerticalAlign.CENTER,margins:{top:60,bottom:60,left:100,right:100},
    shading:fill?{fill,type:ShadingType.CLEAR,color:"auto"}:undefined,
    children:color
      ?[new Paragraph({alignment:AlignmentType.CENTER,children:[new TextRun({text,font:FONT,size:20,bold:true,color})]})]
      :cellParas(text,{highlight,bold}),
  });
  const tableRows=[
    new TableRow({tableHeader:true,children:["Who","Page","Prayer / Event","Time"].map((t,i)=>cell(t,i,{fill:"D9D9D9",bold:true}))}),
    ...m.rows.map(r=>r.type==="section"
      ?new TableRow({children:[cell("",0,{fill:"666666"}),cell("",1,{fill:"666666"}),cell(r.title,2,{fill:"666666",color:"FFFFFF"}),cell("",3,{fill:"666666"})]})
      :new TableRow({cantSplit:true,children:[
        cell(r.who,0,{highlight:r.hlWho,fill:r.shadeWho}),
        cell(r.page,1),
        cell(r.text,2,{highlight:r.hlPrayer}),
        cell(r.time,3),
      ]})),
  ];
  const fridayChildren=[
    ...headerBlock("Shabbat Evening",soLongDate(m.sat,-1)),
    ...(m.fridaySpecials.length?[new Paragraph({alignment:AlignmentType.CENTER,spacing:{after:120},children:[new TextRun({text:m.fridaySpecials.join(" · "),font:FONT,size:20,italics:true})]})]:[]),
    new Paragraph({spacing:{before:120,after:120},children:[new TextRun({text:`Tefilot ${m.first} is leading:`,font:FONT,size:26})]}),
    ...(m.fridayItems.length
      ?m.fridayItems.map(it=>new Paragraph({numbering:{reference:"so-bullets",level:0},spacing:{after:160},children:[new TextRun({text:it.text,font:FONT,size:24,highlight:"yellow"}),...(it.page?[new TextRun({text:` — p. ${it.page}`,font:FONT,size:24})]:[])]}))
      :[new Paragraph({children:[new TextRun({text:"(No tefilot at Learned or Needs Review yet)",font:FONT,size:22,italics:true})]})]),
    ...(m.fridayNotes.length?[
      new Paragraph({spacing:{before:240,after:120},children:[new TextRun({text:"Special insertions:",font:FONT,size:24})]}),
      ...m.fridayNotes.map(it=>new Paragraph({numbering:{reference:"so-bullets",level:0},spacing:{after:160},children:[new TextRun({text:`${it.text}${it.page?` — p. ${it.page}`:""}`,font:FONT,size:24})]})),
    ]:[]),
  ];
  const saturdayChildren=[
    ...headerBlock("Shabbat Morning",soLongDate(m.sat)),
    ...(m.specials.length?[new Paragraph({alignment:AlignmentType.CENTER,children:[new TextRun({text:m.specials.join(" · "),font:FONT,size:20,italics:true})]})]:[]),
    new Paragraph({children:[]}),
    new Table({width:{size:W.reduce((a,b)=>a+b,0),type:WidthType.DXA},columnWidths:W,rows:tableRows}),
  ];
  const pageProps={page:{size:{width:12240,height:15840},margin:{top:1080,bottom:1080,left:1440,right:1440}}};
  const header=new Header({children:[new Paragraph({children:[new TextRun({text:"v1",font:FONT,size:18})]})]});
  const doc=new Document({
    styles:{default:{document:{run:{font:FONT,size:20}}}},
    numbering:{config:[{reference:"so-bullets",levels:[{level:0,format:LevelFormat.BULLET,text:"●",alignment:AlignmentType.LEFT,style:{paragraph:{indent:{left:720,hanging:360}}}}]}]},
    sections:[
      {properties:pageProps,headers:{default:header},children:fridayChildren},
      {properties:pageProps,headers:{default:header},children:saturdayChildren},
    ],
  });
  return {doc,model:m,fileName:serviceOrderFileName(learner)};

}

export { Packer };
export function longServiceDate(iso){return soLongDate(iso);}
