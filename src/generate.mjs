import PptxGenJS from "pptxgenjs";
import fs from "fs";
import path from "path";

const C = {
  bgDark:"111111", bgLight:"F9FAFB", blue:"2563EB", textDark:"1F2937",
  textBody:"374151", textMuted:"6B7280", border:"E5E7EB", cardBg:"FFFFFF",
  lightBlue:"DBEAFE", red:"DC2626", tabBg:"1a1a1a", pageNum:"999999", green:"16A34A",
};
const FH="Noto Sans KR Black", FM="Noto Sans KR Medium", FB="Noto Sans KR", FL="Noto Sans KR DemiLight";
const TITLE="원삼청년매점 운영보고", TOTAL=18;

function svgB64(s){return "image/svg+xml;base64,"+Buffer.from(s).toString("base64")}

// Load image aspect ratios
const RATIOS = JSON.parse(fs.readFileSync(path.resolve("optimized","ratios.json"),"utf8"));

function img(fp){
  const abs=path.resolve("optimized",fp);
  if(!fs.existsSync(abs))return null;
  const ext=fp.endsWith(".png")?"png":"jpeg";
  return `image/${ext};base64,`+fs.readFileSync(abs).toString("base64");
}

// Fit image within bounds preserving aspect ratio, fill mode (crop to fill)
function fitImg(key, bx, by, bw, bh, mode="cover") {
  const r = RATIOS[key];
  if (!r) return { x: bx, y: by, w: bw, h: bh };
  const imgRatio = r.ratio; // w/h
  const boxRatio = bw / bh;
  let w, h, x, y;
  if (mode === "cover") {
    // Fill the box, crop overflow (centered)
    if (imgRatio > boxRatio) {
      // Image wider than box -> fit height, crop width
      h = bh; w = bh * imgRatio;
      x = bx - (w - bw) / 2; y = by;
    } else {
      // Image taller than box -> fit width, crop height
      w = bw; h = bw / imgRatio;
      x = bx; y = by - (h - bh) / 2;
    }
    // PptxGenJS doesn't support crop, so use "contain" with sizing
    // Actually for PPTX we should use contain to avoid distortion
    return fitImg(key, bx, by, bw, bh, "contain");
  }
  // Contain: fit entirely within bounds
  if (imgRatio > boxRatio) {
    // Image wider -> fit width
    w = bw; h = bw / imgRatio;
    x = bx; y = by + (bh - h) / 2;
  } else {
    // Image taller -> fit height
    h = bh; w = bh * imgRatio;
    x = bx + (bw - w) / 2; y = by;
  }
  return { x, y, w, h };
}

// SVG icons
const I={
  doc:f=>`<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="${f}"><path d="M14 2H6c-1.1 0-2 .9-2 2v16c0 1.1.9 2 2 2h12c1.1 0 2-.9 2-2V8l-6-6zm-1 2l5 5h-5V4zM6 20V4h5v7h7v9H6zm2-7h8v2H8v-2zm0 3h5v2H8v-2z"/></svg>`,
  search:f=>`<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="${f}"><path d="M15.5 14h-.79l-.28-.27A6.47 6.47 0 0016 9.5 6.5 6.5 0 109.5 16c1.61 0 3.09-.59 4.23-1.57l.27.28v.79l5 4.99L20.49 19l-4.99-5zm-6 0C7.01 14 5 11.99 5 9.5S7.01 5 9.5 5 14 7.01 14 9.5 11.99 14 9.5 14z"/></svg>`,
  chart:f=>`<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="${f}"><path d="M5 9.2h3V19H5zM10.6 5h2.8v14h-2.8zm5.6 8H19v6h-2.8z"/></svg>`,
  warning:f=>`<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="${f}"><path d="M1 21h22L12 2 1 21zm12-3h-2v-2h2v2zm0-4h-2v-4h2v4z"/></svg>`,
  heart:f=>`<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="${f}"><path d="M12 21.35l-1.45-1.32C5.4 15.36 2 12.28 2 8.5 2 5.42 4.42 3 7.5 3c1.74 0 3.41.81 4.5 2.09C13.09 3.81 14.76 3 16.5 3 19.58 3 22 5.42 22 8.5c0 3.78-3.4 6.86-8.55 11.54L12 21.35z"/></svg>`,
  clock:f=>`<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="${f}"><path d="M12 2C6.5 2 2 6.5 2 12s4.5 10 10 10 10-4.5 10-10S17.5 2 12 2zm0 18c-4.4 0-8-3.6-8-8s3.6-8 8-8 8 3.6 8 8-3.6 8-8 8zm.5-13H11v6l5.2 3.1.8-1.3-4.5-2.7V7z"/></svg>`,
  people:f=>`<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="${f}"><path d="M16 11c1.66 0 2.99-1.34 2.99-3S17.66 5 16 5c-1.66 0-3 1.34-3 3s1.34 3 3 3zm-8 0c1.66 0 2.99-1.34 2.99-3S9.66 5 8 5C6.34 5 5 6.34 5 8s1.34 3 3 3zm0 2c-2.33 0-7 1.17-7 3.5V19h14v-2.5c0-2.33-4.67-3.5-7-3.5zm8 0c-.29 0-.62.02-.97.05 1.16.84 1.97 1.97 1.97 3.45V19h6v-2.5c0-2.33-4.67-3.5-7-3.5z"/></svg>`,
  settings:f=>`<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="${f}"><path d="M19.14 12.94c.04-.3.06-.61.06-.94 0-.32-.02-.64-.07-.94l2.03-1.58a.49.49 0 00.12-.61l-1.92-3.32a.49.49 0 00-.59-.22l-2.39.96c-.5-.38-1.03-.7-1.62-.94l-.36-2.54a.484.484 0 00-.48-.41h-3.84c-.24 0-.43.17-.47.41l-.36 2.54c-.59.24-1.13.57-1.62.94l-2.39-.96c-.22-.08-.47 0-.59.22L2.74 8.87c-.12.21-.08.47.12.61l2.03 1.58c-.05.3-.07.62-.07.94s.02.64.07.94l-2.03 1.58a.49.49 0 00-.12.61l1.92 3.32c.12.22.37.29.59.22l2.39-.96c.5.38 1.03.7 1.62.94l.36 2.54c.05.24.24.41.48.41h3.84c.24 0 .44-.17.47-.41l.36-2.54c.59-.24 1.13-.56 1.62-.94l2.39.96c.22.08.47 0 .59-.22l1.92-3.32c.12-.22.07-.47-.12-.61l-2.01-1.58zM12 15.6c-1.98 0-3.6-1.62-3.6-3.6s1.62-3.6 3.6-3.6 3.6 1.62 3.6 3.6-1.62 3.6-3.6 3.6z"/></svg>`,
  shield:f=>`<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="${f}"><path d="M12 1L3 5v6c0 5.55 3.84 10.74 9 12 5.16-1.26 9-6.45 9-12V5l-9-4zm0 10.99h7c-.53 4.12-3.28 7.79-7 8.94V12H5V6.3l7-3.11v8.8z"/></svg>`,
  trending:f=>`<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="${f}"><path d="M16 6l2.29 2.29-4.88 4.88-4-4L2 16.59 3.41 18l6-6 4 4 6.3-6.29L22 12V6z"/></svg>`,
  grid:f=>`<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="${f}"><path d="M3 3h8v8H3zm0 10h8v8H3zM13 3h8v8h-8zm0 10h8v8h-8z"/></svg>`,
  coffee:f=>`<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="${f}"><path d="M18.5 3H6c-1.1 0-2 .9-2 2v5.71c0 3.83 2.95 7.18 6.78 7.29 3.96.12 7.22-3.06 7.22-7v-1h.5c1.93 0 3.5-1.57 3.5-3.5S20.43 3 18.5 3zM16 5v3h2.5c.83 0 1.5.67 1.5 1.5S19.33 11 18.5 11H16V5zM4 19h16v2H4z"/></svg>`,
  arrow:f=>`<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="${f}"><path d="M12 4l-1.41 1.41L16.17 11H4v2h12.17l-5.58 5.59L12 20l8-8z"/></svg>`,
  store:f=>`<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="${f}"><path d="M20 4H4v2h16V4zm1 10v-2l-1-5H4l-1 5v2h1v6h10v-6h4v6h2v-6h1zm-9 4H6v-4h6v4z"/></svg>`,
  money:f=>`<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="${f}"><path d="M11.8 10.9c-2.27-.59-3-1.2-3-2.15 0-1.09 1.01-1.85 2.7-1.85 1.78 0 2.44.85 2.5 2.1h2.21c-.07-1.72-1.12-3.3-3.21-3.81V3h-3v2.16c-1.94.42-3.5 1.68-3.5 3.61 0 2.31 1.91 3.46 4.7 4.13 2.5.6 3 1.48 3 2.41 0 .69-.49 1.79-2.7 1.79-2.06 0-2.87-.92-2.98-2.1h-2.2c.12 2.19 1.76 3.42 3.68 3.83V21h3v-2.15c1.95-.37 3.5-1.5 3.5-3.55 0-2.84-2.43-3.81-4.7-4.4z"/></svg>`,
  cart:f=>`<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="${f}"><path d="M7 18c-1.1 0-1.99.9-1.99 2S5.9 22 7 22s2-.9 2-2-.9-2-2-2zM1 2v2h2l3.6 7.59-1.35 2.45c-.16.28-.25.61-.25.96 0 1.1.9 2 2 2h12v-2H7.42c-.14 0-.25-.11-.25-.25l.03-.12.9-1.63h7.45c.75 0 1.41-.41 1.75-1.03l3.58-6.49A1 1 0 0020.01 4H5.21l-.94-2H1zm16 16c-1.1 0-1.99.9-1.99 2s.89 2 1.99 2 2-.9 2-2-.9-2-2-2z"/></svg>`,
  camera:f=>`<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="${f}"><path d="M12 15.2A3.2 3.2 0 108.8 12 3.2 3.2 0 0012 15.2zM9 2L7.17 4H4c-1.1 0-2 .9-2 2v12c0 1.1.9 2 2 2h16c1.1 0 2-.9 2-2V6c0-1.1-.9-2-2-2h-3.17L15 2H9zm3 15c-2.76 0-5-2.24-5-5s2.24-5 5-5 5 2.24 5 5-2.24 5-5 5z"/></svg>`,
  build:f=>`<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="${f}"><path d="M22.7 19l-9.1-9.1c.9-2.3.4-5-1.5-6.9-2-2-5-2.4-7.4-1.3L9 6 6 9 1.6 4.7C.4 7.1.9 10.1 2.9 12.1c1.9 1.9 4.6 2.4 6.9 1.5l9.1 9.1c.4.4 1 .4 1.4 0l2.3-2.3c.5-.4.5-1.1.1-1.4z"/></svg>`,
  handshake:f=>`<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="${f}"><path d="M16.48 10.41c-.39.39-1.04.39-1.43 0l-4.47-4.46-7.05 7.04-.66-.63a3 3 0 010-4.24l4.24-4.24a3 3 0 014.24 0L16.48 9a1 1 0 010 1.41zm2.12 2.12a1 1 0 00-1.41 0l-4.47 4.46-2.12-2.12a1 1 0 00-1.41 1.41l2.83 2.83a1 1 0 001.41 0l5.17-5.17a1 1 0 000-1.41z"/></svg>`,
};

// Helpers
function hdr(s,title,pg){
  s.addShape("rect",{x:0,y:0,w:10,h:0.64,fill:{color:C.bgDark}});
  const logo=img("로고2.png"); if(logo) s.addImage({data:logo,x:0.15,y:0.08,w:0.48,h:0.48});
  s.addText(title,{x:0.7,y:0,w:5,h:0.64,fontFace:FM,fontSize:13,bold:true,color:"FFFFFF",valign:"middle"});
  s.addText(`${TITLE}  ${pg}/${TOTAL}`,{x:5,y:0,w:4.6,h:0.64,fontFace:FL,fontSize:10,color:C.pageNum,align:"right",valign:"middle"});
}
const TABS=["운영현황","매출분석","재무현황","운영과제","사회공헌"];
function tabs(s,a){
  s.addShape("rect",{x:0,y:0.64,w:10,h:0.36,fill:{color:C.tabBg}});
  const tw=10/TABS.length;
  TABS.forEach((t,i)=>{
    if(i===a) s.addShape("rect",{x:i*tw,y:0.64,w:tw,h:0.36,fill:{color:C.blue}});
    s.addText(t,{x:i*tw,y:0.64,w:tw,h:0.36,fontFace:FM,fontSize:11,bold:true,color:i===a?"FFFFFF":C.textMuted,align:"center",valign:"middle"});
  });
}
function bg(s){s.addShape("rect",{x:0,y:1.0,w:10,h:4.625,fill:{color:C.bgLight}})}
function sec(s,sub,main){
  s.addText(sub,{x:0.5,y:1.08,w:9,h:0.26,fontFace:FM,fontSize:15,bold:true,color:C.blue});
  s.addText(main,{x:0.5,y:1.34,w:9,h:0.38,fontFace:FH,fontSize:21,color:C.textDark});
}
function photo(s,key,bx,by,bw,bh,o={}){
  const d=img(key);if(!d)return;
  const f=fitImg(key,bx,by,bw,bh);
  s.addImage({data:d,x:f.x,y:f.y,w:f.w,h:f.h,...o});
}
function caption(s,text,x,y,w){s.addText(text,{x,y,w,h:0.22,fontFace:FL,fontSize:9,color:C.textMuted,align:"center"})}
function bullets(items){return items.map((t,j)=>({text:t,options:{bullet:{indent:12},breakLine:j<items.length-1}}))}

const pptx=new PptxGenJS();
pptx.defineLayout({name:"G",width:10,height:5.625});pptx.layout="G";

// ═══ 1. 타이틀 ═══════════════════════════════════
{const s=pptx.addSlide();s.background={fill:C.bgDark};
  s.addShape("rect",{x:0,y:0,w:0.06,h:5.625,fill:{color:C.blue}});
  photo(s,"slide8_그림_6.jpg",0,0,10,5.625,{transparency:92});
  s.addShape("rect",{x:0.5,y:0.5,w:1.2,h:0.42,fill:{color:C.blue},rectRadius:0.04});
  s.addText("2026",{x:0.5,y:0.5,w:1.2,h:0.42,fontFace:FH,fontSize:17,color:"FFFFFF",align:"center",valign:"middle"});
  s.addText("원삼청년매점",{x:0.5,y:1.1,w:5.5,h:0.85,fontFace:FH,fontSize:52,color:"FFFFFF",lineSpacingMultiple:0.85});
  s.addText("운영보고",{x:0.5,y:1.9,w:5.5,h:0.85,fontFace:FH,fontSize:52,color:"FFFFFF",lineSpacingMultiple:0.85});
  s.addShape("line",{x:0.5,y:3.0,w:5,h:0,line:{color:C.blue,width:2}});
  s.addText("SK하이닉스 원삼 캠퍼스 · 지역상생 및 주민복지",{x:0.5,y:3.15,w:5.5,h:0.28,fontFace:FB,fontSize:12,color:C.textMuted});
  ["매출성장","지역공헌","수익운영"].forEach((t,i)=>{
    const tx=0.5+i*1.85;
    s.addShape("rect",{x:tx,y:3.65,w:1.7,h:0.38,fill:{color:"111111"},line:{color:C.blue,width:1},rectRadius:0.04});
    s.addText(t,{x:tx,y:3.65,w:1.7,h:0.38,fontFace:FM,fontSize:11,color:"FFFFFF",align:"center",valign:"middle"});
  });
  s.addText("(사)원삼면지역발전협의회 · 원삼청년회",{x:0.5,y:4.95,w:4,h:0.3,fontFace:FL,fontSize:11,color:C.textMuted});
  const logo=img("로고2.png"); if(logo) s.addImage({data:logo,x:6.6,y:1.0,w:2.8,h:2.73,transparency:5});
}

// ═══ 2. 목차 ═════════════════════════════════════
{const s=pptx.addSlide();hdr(s,"목차",2);tabs(s,-1);bg(s);sec(s,"CONTENTS","전체 구성");
  [{n:"01",t:"운영현황",d:"배경, 개요, 매점 현황",icon:I.doc},{n:"02",t:"매출분석",d:"성장 지표 및 요인",icon:I.search},{n:"03",t:"재무현황",d:"투자 비용 및 수익",icon:I.chart},{n:"04",t:"운영과제",d:"문제점 및 개선",icon:I.warning},{n:"05",t:"사회공헌",d:"수익 환원/봉사활동",icon:I.heart}].forEach((it,i)=>{
    const cw=1.68,cx=0.5+i*(cw+0.15),cy=2.0;
    s.addShape("rect",{x:cx,y:cy,w:cw,h:0.85,fill:{color:C.blue},rectRadius:0.06});
    s.addShape("rect",{x:cx,y:cy+0.55,w:cw,h:0.3,fill:{color:C.blue}});
    s.addImage({data:svgB64(it.icon("#FFFFFF")),x:cx+0.12,y:cy+0.12,w:0.28,h:0.28});
    s.addText(it.n,{x:cx+0.5,y:cy+0.05,w:1.1,h:0.7,fontFace:FH,fontSize:30,color:"FFFFFF",align:"right",valign:"middle"});
    s.addShape("rect",{x:cx,y:cy+0.85,w:cw,h:1.6,fill:{color:C.cardBg},line:{color:C.border,width:0.5},rectRadius:0.06});
    s.addShape("rect",{x:cx,y:cy+0.85,w:cw,h:0.3,fill:{color:C.cardBg}});
    s.addText(it.t,{x:cx,y:cy+0.95,w:cw,h:0.4,fontFace:FH,fontSize:14,color:C.textDark,align:"center",valign:"middle"});
    s.addText(it.d,{x:cx+0.1,y:cy+1.4,w:cw-0.2,h:0.8,fontFace:FL,fontSize:10,color:C.textMuted,align:"center",valign:"top"});
  });
}

// ═══ 3. 운영 배경 (NEW - 사진 중심) ══════════════
{const s=pptx.addSlide();hdr(s,"운영현황 — 운영 배경",3);tabs(s,0);bg(s);sec(s,"BACKGROUND","매점 운영 배경");
  // Left: text card
  s.addShape("rect",{x:0.5,y:1.85,w:4.2,h:3.3,fill:{color:C.cardBg},line:{color:C.border,width:0.5},rectRadius:0.05});
  s.addShape("rect",{x:0.5,y:1.85,w:4.2,h:0.06,fill:{color:C.blue}});
  s.addText("원삼면 × SK하이닉스 지역상생",{x:0.8,y:1.98,w:3.6,h:0.35,fontFace:FM,fontSize:14,bold:true,color:C.textDark});
  s.addText(bullets(["원삼면과 SK하이닉스 지역상생 협력 사업","원삼면 주민 복지 증진을 위한 매점 운영","청년회 주도의 자립형 수익 모델 구축","수익금의 지역사회 환원 목표"]),
    {x:0.8,y:2.4,w:3.6,h:1.8,fontFace:FB,fontSize:12,color:C.textBody,valign:"top",paraSpaceAfter:10,lineSpacingMultiple:1.2});
  s.addText("주 6일 운영  |  05:30 ~ 18:00  |  상주 인력 직접 운영",{x:0.8,y:4.5,w:3.6,h:0.4,fontFace:FL,fontSize:10,color:C.blue,valign:"middle"});
  // Right: 2 stacked photos
  photo(s,"slide2_Image_0.jpg",5.0,1.85,4.6,1.58);
  caption(s,"SK하이닉스 원삼캠퍼스 현장",5.0,3.43,4.6);
  photo(s,"slide2_그림_20.jpg",5.0,3.72,4.6,1.43);
  caption(s,"원삼청년회 단체 활동",5.0,5.15,4.6);
}

// ═══ 4. 운영 개요 + 입체도 ═══════════════════════
{const s=pptx.addSlide();hdr(s,"운영현황 — 매점 개요",4);tabs(s,0);bg(s);sec(s,"OVERVIEW","원삼청년매점 운영 개요");
  [{icon:I.clock,t:"운영 시간",d:"주 6일 (월~토)  |  05:30 ~ 18:00  |  일요일/명절 휴무"},
   {icon:I.settings,t:"운영 방식",d:"상주 인력 직접 운영  |  파트타임 활용  |  CCTV/POS 시스템"},
   {icon:I.cart,t:"판매 품목",d:"음료/과자  |  빵/신선식품/빙과류  |  생필품/담배"}].forEach((c,i)=>{
    const cy=1.88+i*0.88;
    s.addShape("rect",{x:0.5,y:cy,w:5.3,h:0.75,fill:{color:C.cardBg},line:{color:C.border,width:0.5},rectRadius:0.05});
    s.addShape("rect",{x:0.5,y:cy,w:0.06,h:0.75,fill:{color:C.blue},rectRadius:0.03});
    s.addImage({data:svgB64(c.icon("#2563EB")),x:0.75,y:cy+0.17,w:0.3,h:0.3});
    s.addText(c.t,{x:1.15,y:cy+0.05,w:1.5,h:0.35,fontFace:FM,fontSize:13,bold:true,color:C.textDark,valign:"middle"});
    s.addText(c.d,{x:1.15,y:cy+0.38,w:4.5,h:0.3,fontFace:FB,fontSize:10.5,color:C.textBody,valign:"top"});
  });
  photo(s,"slide5_그림_20.jpg",6.1,1.88,3.5,2.44);
  caption(s,"매점 입체도 (카페 + 매점 통합)",6.1,4.35,3.5);
}

// ═══ 5. 매점 내부 현황 (NEW - 사진 전용) ═════════
{const s=pptx.addSlide();hdr(s,"운영현황 — 매장 현황",5);tabs(s,0);bg(s);sec(s,"STORE VIEW","매장 내부 현황");
  // 큰 사진 2장 with overlay captions
  photo(s,"slide4_그림_18.jpg",0.5,1.85,4.5,2.53);
  // Caption overlay on photo
  s.addShape("rect",{x:0.5,y:3.98,w:4.5,h:0.4,fill:{color:C.bgDark},transparency:30});
  s.addText("매점 진열대 — 음료, 과자, 생필품",{x:0.7,y:3.98,w:4.1,h:0.4,fontFace:FM,fontSize:11,color:"FFFFFF",valign:"middle"});

  photo(s,"slide13_Picture_2.jpg",5.2,1.85,4.4,2.53);
  s.addShape("rect",{x:5.2,y:3.98,w:4.4,h:0.4,fill:{color:C.bgDark},transparency:30});
  s.addText("식품 코너 — 편의식, 빵, 유제품",{x:5.4,y:3.98,w:4.0,h:0.4,fontFace:FM,fontSize:11,color:"FFFFFF",valign:"middle"});

  // Bottom: product category chips
  const cats=["음료 및 과자류","유제품 및 빙과류","빵과 신선식품","생필품 및 담배","커피 음료"];
  cats.forEach((t,i)=>{
    const cx=0.5+i*1.88;
    s.addShape("rect",{x:cx,y:4.6,w:1.75,h:0.35,fill:{color:C.lightBlue},rectRadius:0.04});
    s.addText(t,{x:cx,y:4.6,w:1.75,h:0.35,fontFace:FM,fontSize:10,color:C.blue,align:"center",valign:"middle"});
  });
}

// ═══ 6. 공간 활용 계획 (NEW) ═════════════════════
{const s=pptx.addSlide();hdr(s,"운영현황 — 공간 활용",6);tabs(s,0);bg(s);sec(s,"SPACE PLAN","수익성 극대화를 위한 공간 활용");
  // Left: floor plan
  photo(s,"slide5_그림_20.jpg",0.5,1.85,4.5,3.14);
  caption(s,"매점 + 카페 통합 공간 설계",0.5,5.02,4.5);
  // Right: 3 benefit cards
  [{icon:I.coffee,t:"체류형 소비 유도",d:"커피와 음료 제조로\n부가매출 창출"},
   {icon:I.people,t:"동선 분리 효율",d:"매점은 회전율 중심\n카페는 체류형으로 분리"},
   {icon:I.trending,t:"고객군 세분화",d:"커피 고객과 간식 고객\n분리를 통한 만족도 상승"}].forEach((c,i)=>{
    const cy=1.85+i*1.1;
    s.addShape("rect",{x:5.3,y:cy,w:4.3,h:0.95,fill:{color:C.cardBg},line:{color:C.border,width:0.5},rectRadius:0.05});
    s.addShape("rect",{x:5.3,y:cy,w:0.06,h:0.95,fill:{color:C.blue},rectRadius:0.03});
    s.addImage({data:svgB64(c.icon("#2563EB")),x:5.55,y:cy+0.15,w:0.28,h:0.28});
    s.addText(c.t,{x:5.9,y:cy+0.08,w:2.0,h:0.35,fontFace:FM,fontSize:13,bold:true,color:C.textDark,valign:"middle"});
    s.addText(c.d,{x:5.9,y:cy+0.45,w:3.3,h:0.45,fontFace:FB,fontSize:10.5,color:C.textBody,valign:"top"});
  });
}

// ═══ 7. 매출 KPI ═════════════════════════════════
{const s=pptx.addSlide();hdr(s,"매출분석 — 핵심 지표",7);tabs(s,1);bg(s);sec(s,"PERFORMANCE","4대 핵심 성과 지표");
  [{v:"2억",l:"월 예상 매출",d:"일 평균 800만원 달성"},{v:"10%",l:"순이익률",d:"안정적 수익 구조"},{v:"8개월",l:"투자 회수",d:"초기 1.6억 회수"},{v:"1.6억",l:"초기 투자",d:"인테리어/장비/재고"}].forEach((k,i)=>{
    const cw=2.1,cx=0.5+i*(cw+0.2),cy=1.9;
    s.addShape("rect",{x:cx,y:cy,w:cw,h:0.06,fill:{color:C.blue}});
    s.addShape("rect",{x:cx,y:cy+0.06,w:cw,h:2.5,fill:{color:C.cardBg},line:{color:C.border,width:0.5}});
    s.addText(k.v,{x:cx,y:cy+0.2,w:cw,h:0.85,fontFace:FH,fontSize:38,color:C.blue,align:"center",valign:"middle"});
    s.addShape("line",{x:cx+0.5,y:cy+1.2,w:cw-1,h:0,line:{color:C.border,width:0.5}});
    s.addText(k.l,{x:cx,y:cy+1.3,w:cw,h:0.35,fontFace:FM,fontSize:13,color:C.textDark,align:"center"});
    s.addText(k.d,{x:cx+0.15,y:cy+1.7,w:cw-0.3,h:0.5,fontFace:FL,fontSize:10,color:C.textMuted,align:"center",valign:"top"});
  });
}

// ═══ 8. 매출 성장 요인 + 팀 사진 ═════════════════
{const s=pptx.addSlide();hdr(s,"매출분석 — 성장 요인",8);tabs(s,1);bg(s);sec(s,"GROWTH","매출 성장 핵심 요인");
  photo(s,"slide7_Picture_2.jpg",7.2,1.85,2.4,3.2);
  caption(s,"청년회 봉사단",7.2,5.08,2.4);
  [{icon:I.people,t:"서비스 혁신",lines:["청년 회원 자발적 봉사","간판/안내판 설치로 인지도 상승"]},
   {icon:I.coffee,t:"상품 다각화",lines:["담배 판매로 객단가 상승","카페 병행, 수요 반영 상품 확대"]},
   {icon:I.trending,t:"운영 효율화",lines:["재고/동선 관리 개선","POS 기반 매출 데이터 분석"]}].forEach((c,i)=>{
    const cy=1.85+i*1.1;
    s.addShape("rect",{x:0.5,y:cy,w:6.4,h:0.95,fill:{color:C.cardBg},line:{color:C.border,width:0.5},rectRadius:0.05});
    s.addShape("rect",{x:0.5,y:cy,w:0.06,h:0.95,fill:{color:C.blue},rectRadius:0.03});
    s.addImage({data:svgB64(c.icon("#2563EB")),x:0.75,y:cy+0.15,w:0.28,h:0.28});
    s.addText(c.t,{x:1.12,y:cy+0.08,w:1.5,h:0.35,fontFace:FM,fontSize:13,bold:true,color:C.textDark,valign:"middle"});
    s.addText(bullets(c.lines),{x:2.7,y:cy+0.1,w:3.8,h:0.75,fontFace:FB,fontSize:11,color:C.textBody,valign:"middle",paraSpaceAfter:4});
  });
}

// ═══ 9. 성장 현장 (NEW - 사진 전용) ══════════════
{const s=pptx.addSlide();hdr(s,"매출분석 — 성장 현장",9);tabs(s,1);bg(s);sec(s,"FIELD EVIDENCE","매출 성장 현장 기록");
  // 3 photos with captions
  photo(s,"slide8_그림_6.jpg",0.5,1.85,4.4,2.48);
  s.addShape("rect",{x:0.5,y:3.93,w:4.4,h:0.4,fill:{color:C.bgDark},transparency:30});
  s.addText("현장 시설 — 매점 외부 환경",{x:0.7,y:3.93,w:4.0,h:0.4,fontFace:FM,fontSize:11,color:"FFFFFF",valign:"middle"});

  photo(s,"slide8_그림_8.jpg",5.1,1.85,4.5,2.48);
  s.addShape("rect",{x:5.1,y:3.93,w:4.5,h:0.4,fill:{color:C.bgDark},transparency:30});
  s.addText("현장 시설 — 고객 유입 경로",{x:5.3,y:3.93,w:4.1,h:0.4,fontFace:FM,fontSize:11,color:"FFFFFF",valign:"middle"});

  // Bottom strip: before/after style
  photo(s,"slide14_Picture_2.jpg",0.5,4.55,4.4,0.9,{transparency:15});
  s.addShape("rect",{x:0.5,y:4.55,w:4.4,h:0.9,fill:{color:C.bgLight},transparency:50});
  s.addText("초기 매장 (Before)",{x:0.5,y:4.55,w:4.4,h:0.9,fontFace:FM,fontSize:11,color:C.textDark,align:"center",valign:"middle"});

  photo(s,"slide4_그림_18.jpg",5.1,4.55,4.5,0.9,{transparency:15});
  s.addShape("rect",{x:5.1,y:4.55,w:4.5,h:0.9,fill:{color:C.bgLight},transparency:50});
  s.addText("현재 매장 (After)",{x:5.1,y:4.55,w:4.5,h:0.9,fontFace:FM,fontSize:11,color:C.blue,align:"center",valign:"middle"});
}

// ═══ 10. 투자 비용 테이블 ════════════════════════
{const s=pptx.addSlide();hdr(s,"재무현황 — 투자 비용",10);tabs(s,2);bg(s);sec(s,"INVESTMENT","초기 투자 비용 현황");
  const h={bold:true,color:"FFFFFF",fill:{color:C.blue},align:"center"};
  s.addTable([
    [{text:"구분",options:h},{text:"내용",options:h},{text:"금액",options:h},{text:"비고",options:h}],
    [{text:"초기\n투자",options:{bold:true,align:"center",fill:{color:C.lightBlue}}},{text:"인테리어",options:{align:"center"}},{text:"81,000,000원",options:{align:"right"}},{text:"매점 및 카페",options:{align:"center"}}],
    [{text:""},{text:"커피 장비",options:{align:"center"}},{text:"32,000,000원",options:{align:"right"}},{text:"머신, 그라인더 등",options:{align:"center"}}],
    [{text:""},{text:"컨테이너",options:{align:"center"}},{text:"17,000,000원",options:{align:"right"}},{text:"사무실, 자재창고",options:{align:"center"}}],
    [{text:""},{text:"초기 재고",options:{align:"center"}},{text:"30,000,000원",options:{align:"right"}},{text:"",options:{align:"center"}}],
    [{text:"합계",options:{bold:true,align:"center",fill:{color:C.bgDark},color:"FFFFFF"}},{text:"",options:{fill:{color:C.bgDark}}},{text:"160,000,000원",options:{bold:true,align:"right",fill:{color:C.bgDark},color:"FFFFFF"}},{text:"인건비 및 기타 제외",options:{align:"center",fill:{color:C.bgDark},color:"FFFFFF"}}],
  ],{x:0.7,y:1.95,w:8.6,fontFace:FB,fontSize:11,color:C.textBody,border:{type:"solid",pt:0.5,color:C.border},rowH:[0.4,0.45,0.4,0.4,0.4,0.45],colW:[1.5,2.0,2.8,2.3],valign:"middle"});
  s.addText("* 제품 추가 사입비 2,000만원, 담배 재고 8,000만원 및 기타 시설물 구입과 인건비 별도",{x:0.7,y:4.55,w:8.6,h:0.3,fontFace:FL,fontSize:9,color:C.textMuted});
}

// ═══ 11. 수익 구조 테이블 ════════════════════════
{const s=pptx.addSlide();hdr(s,"재무현황 — 수익 구조",11);tabs(s,2);bg(s);sec(s,"REVENUE","월간 비용 구조 및 수익");
  const h={bold:true,color:"FFFFFF",fill:{color:C.blue},align:"center"};
  const dk=(t,e={})=>({text:t,options:{align:"center",fill:{color:C.bgDark},color:"FFFFFF",...e}});
  s.addTable([
    [{text:"구분",options:h},{text:"내용",options:h},{text:"금액",options:h},{text:"비율",options:h}],
    [{text:"예상 매출",options:{bold:true,align:"center",fill:{color:C.lightBlue}}},{text:"월 매출",options:{align:"center"}},{text:"200,000,000원",options:{align:"right",bold:true,color:C.blue}},{text:"일 800만원",options:{align:"center"}}],
    [{text:"비용\n구조",options:{bold:true,align:"center",fill:{color:"FEF2F2"}}},{text:"상품 원가",options:{align:"center"}},{text:"120,000,000원",options:{align:"right"}},{text:"60%",options:{align:"center"}}],
    [{text:""},{text:"인건비",options:{align:"center"}},{text:"44,000,000원",options:{align:"right"}},{text:"22%",options:{align:"center"}}],
    [{text:""},{text:"기타 비용",options:{align:"center"}},{text:"16,000,000원",options:{align:"right"}},{text:"8%",options:{align:"center"}}],
    [{text:""},{text:"총 비용",options:{align:"center",bold:true}},{text:"180,000,000원",options:{align:"right",bold:true}},{text:"90%",options:{align:"center",bold:true}}],
    [dk("순이익",{bold:true}),dk("월 순이익"),dk("20,000,000원",{align:"right",bold:true}),dk("이익률 10%")],
    [{text:"투자 회수",options:{bold:true,align:"center",fill:{color:C.lightBlue}}},{text:"회수 기간",options:{align:"center"}},{text:"약 8개월",options:{align:"right",bold:true,color:C.blue}},{text:"변동 시 12개월+",options:{align:"center",color:C.textMuted}}],
  ],{x:0.7,y:1.95,w:8.6,fontFace:FB,fontSize:11,color:C.textBody,border:{type:"solid",pt:0.5,color:C.border},rowH:[0.38,0.38,0.42,0.38,0.38,0.38,0.42,0.38],colW:[1.5,1.8,2.8,2.5],valign:"middle"});
}

// ═══ 12. 운영 관리 ══════════════════════════════
{const s=pptx.addSlide();hdr(s,"운영과제 — 관리 방안",12);tabs(s,3);bg(s);sec(s,"MANAGEMENT","운영 관리 체계");
  [{icon:I.grid,t:"시스템 도입",d:"통합 관리시스템 및 POS 기반\n회계 시스템 도입"},{icon:I.shield,t:"보안 관리",d:"CCTV 및 재고 관리\n시스템 구축"},{icon:I.doc,t:"정산 보고",d:"분기 단위 정산 보고\n원지회 제출"},{icon:I.settings,t:"품질 관리",d:"정기 점검 및\n품질 관리 체계"}].forEach((c,i)=>{
    const row=Math.floor(i/2),col=i%2,cx=0.5+col*3.15,cy=1.88+row*1.45,cw=2.85;
    s.addShape("rect",{x:cx,y:cy,w:cw,h:1.25,fill:{color:C.cardBg},line:{color:C.border,width:0.5},rectRadius:0.05});
    s.addShape("rect",{x:cx,y:cy,w:0.06,h:1.25,fill:{color:C.blue},rectRadius:0.03});
    s.addImage({data:svgB64(c.icon("#2563EB")),x:cx+0.25,y:cy+0.15,w:0.28,h:0.28});
    s.addText(c.t,{x:cx+0.6,y:cy+0.08,w:1.8,h:0.38,fontFace:FM,fontSize:13,bold:true,color:C.textDark,valign:"middle"});
    s.addText(c.d,{x:cx+0.6,y:cy+0.5,w:2.0,h:0.65,fontFace:FB,fontSize:10.5,color:C.textBody,valign:"top"});
  });
  photo(s,"slide4_그림_18.jpg",6.6,1.88,3.0,1.69);
  s.addShape("rect",{x:6.6,y:3.75,w:3.0,h:1.55,fill:{color:C.cardBg},line:{color:C.border,width:0.5},rectRadius:0.05});
  s.addShape("rect",{x:6.6,y:3.75,w:3.0,h:0.06,fill:{color:C.red}});
  s.addText("리스크 관리",{x:6.8,y:3.82,w:2.6,h:0.35,fontFace:FM,fontSize:12,bold:true,color:C.red,valign:"middle"});
  s.addText(bullets(["매출 부진: 상품 변경/프로모션","인력 부족: 예비 인력 확보","위생 문제: 비산먼지 관리"]),
    {x:6.8,y:4.2,w:2.6,h:1.0,fontFace:FB,fontSize:9.5,color:C.textBody,valign:"top",paraSpaceAfter:5});
}

// ═══ 13. 향후 문제점 (NEW - 사진 증거) ═══════════
{const s=pptx.addSlide();hdr(s,"운영과제 — 현장 문제점",13);tabs(s,3);bg(s);sec(s,"CHALLENGES","향후 매점 운영 문제점");
  // Left: 함바업체 경쟁
  s.addShape("rect",{x:0.5,y:1.85,w:4.3,h:0.45,fill:{color:C.red}});
  s.addText("내부 함바업체 편의식 판매 경쟁",{x:0.5,y:1.85,w:4.3,h:0.45,fontFace:FM,fontSize:12,bold:true,color:"FFFFFF",align:"center",valign:"middle"});
  photo(s,"slide13_Picture_3.jpg",0.5,2.3,4.3,2.0);

  // Right: 좁은 공간
  s.addShape("rect",{x:5.1,y:1.85,w:4.5,h:0.45,fill:{color:C.red}});
  s.addText("비좁은 공간, 매출 성장 한계",{x:5.1,y:1.85,w:4.5,h:0.45,fontFace:FM,fontSize:12,bold:true,color:"FFFFFF",align:"center",valign:"middle"});
  photo(s,"slide14_Picture_2.jpg",5.1,2.3,4.5,2.0);

  // Bottom: problem list
  s.addShape("rect",{x:0.5,y:4.5,w:9.1,h:0.95,fill:{color:C.cardBg},line:{color:C.border,width:0.5},rectRadius:0.05});
  s.addShape("rect",{x:0.5,y:4.5,w:9.1,h:0.06,fill:{color:C.red}});
  const probs=["판매시간 제한","현 매점 6월 철거","인건비/유통비 상승","먼지 공해","인력관리/외압"];
  probs.forEach((t,i)=>{
    const cx=0.7+i*1.78;
    s.addImage({data:svgB64(I.warning("#DC2626")),x:cx,y:4.62,w:0.2,h:0.2});
    s.addText(t,{x:cx+0.25,y:4.58,w:1.4,h:0.3,fontFace:FM,fontSize:10,color:C.red,valign:"middle"});
  });
}

// ═══ 14. AS-IS vs TO-BE ══════════════════════════
{const s=pptx.addSlide();hdr(s,"운영과제 — 개선 방향",14);tabs(s,3);bg(s);sec(s,"AS-IS vs TO-BE","현재 문제점과 개선 방향");
  const bw=4.0,bh=3.1,by=2.0;
  s.addShape("rect",{x:0.5,y:by,w:bw,h:0.5,fill:{color:C.red}});
  s.addText("AS-IS  현재 문제점",{x:0.5,y:by,w:bw,h:0.5,fontFace:FM,fontSize:14,bold:true,color:"FFFFFF",align:"center",valign:"middle"});
  s.addShape("rect",{x:0.5,y:by+0.5,w:bw,h:bh-0.5,fill:{color:C.cardBg},line:{color:C.border,width:0.5}});
  s.addText(bullets(["내부 함바업체 편의식 경쟁","판매 시간 제한 문제","현 매점 6월 철거 예정","비좁은 공간, 성장 한계","인건비/유통비 상승","먼지 공해와 위생 관리"]),
    {x:0.8,y:by+0.65,w:bw-0.6,h:2.2,fontFace:FB,fontSize:11.5,color:C.textBody,valign:"top",paraSpaceAfter:8,lineSpacingMultiple:1.2});
  s.addImage({data:svgB64(I.arrow("#2563EB")),x:4.65,y:3.15,w:0.5,h:0.5});
  s.addShape("rect",{x:5.3,y:by,w:bw,h:0.5,fill:{color:C.blue}});
  s.addText("TO-BE  개선 방향",{x:5.3,y:by,w:bw,h:0.5,fontFace:FM,fontSize:14,bold:true,color:"FFFFFF",align:"center",valign:"middle"});
  s.addShape("rect",{x:5.3,y:by+0.5,w:bw,h:bh-0.5,fill:{color:C.cardBg},line:{color:C.border,width:0.5}});
  s.addText(bullets(["차별화된 상품/서비스 전략","수요 시 24시간 전환 검토","신규 매점 이전/공간 확보","카페 병행 수익 극대화","비용 구조 최적화","정기 위생 점검/먼지 관리"]),
    {x:5.6,y:by+0.65,w:bw-0.6,h:2.2,fontFace:FB,fontSize:11.5,color:C.textBody,valign:"top",paraSpaceAfter:8,lineSpacingMultiple:1.2});
}

// ═══ 15. 개선 로드맵 ════════════════════════════
{const s=pptx.addSlide();hdr(s,"운영과제 — 개선 로드맵",15);tabs(s,3);bg(s);sec(s,"ROADMAP","3단계 개선 로드맵");
  [{step:"STEP 1",t:"서비스 개선",p:"즉시 시행",items:["친절도/응대 수준 향상","고객 의견 수렴 체계","직원 교육 프로그램"]},
   {step:"STEP 2",t:"상품 확대",p:"단기 (3개월)",items:["고객 수요 반영 확대","지역 특산품 도입","상품 구성 최적화"]},
   {step:"STEP 3",t:"공간 혁신",p:"중기 (6개월~)",items:["카페 본격 운영","동선 분리/효율화","24시간 전환 검토"]}].forEach((st,i)=>{
    const cw=2.8,cx=0.5+i*(cw+0.3),cy=1.9;
    s.addShape("rect",{x:cx,y:cy,w:cw,h:0.5,fill:{color:C.blue},rectRadius:0.06});
    s.addShape("rect",{x:cx,y:cy+0.3,w:cw,h:0.2,fill:{color:C.blue}});
    s.addText(`${st.step}  ${st.t}`,{x:cx,y:cy,w:cw,h:0.5,fontFace:FM,fontSize:14,bold:true,color:"FFFFFF",align:"center",valign:"middle"});
    s.addShape("rect",{x:cx,y:cy+0.5,w:cw,h:0.38,fill:{color:C.lightBlue}});
    s.addText(st.p,{x:cx,y:cy+0.5,w:cw,h:0.38,fontFace:FM,fontSize:12,color:C.blue,align:"center",valign:"middle"});
    s.addShape("rect",{x:cx,y:cy+0.88,w:cw,h:1.82,fill:{color:C.cardBg},line:{color:C.border,width:0.5}});
    s.addText(bullets(st.items),{x:cx+0.25,y:cy+1.0,w:cw-0.5,h:1.5,fontFace:FB,fontSize:12,color:C.textBody,valign:"top",paraSpaceAfter:10,lineSpacingMultiple:1.2});
    if(i<2) s.addImage({data:svgB64(I.arrow("#2563EB")),x:cx+cw+0.02,y:2.85,w:0.26,h:0.26});
  });
}

// ═══ 16. 수익 운영 계획 ══════════════════════════
{const s=pptx.addSlide();hdr(s,"사회공헌 — 수익 환원",16);tabs(s,4);bg(s);sec(s,"SOCIAL VALUE","수익 환원 및 운영 계획");
  [{icon:I.handshake,t:"공익법인 기부",d:"원삼면지역발전협의회\n공익법인 원지회 기부"},{icon:I.heart,t:"주민 복지 지원",d:"지역 행사/복지 지원\n사회적 약자 장학기금"},{icon:I.money,t:"재난/공익 지원",d:"긴급 재난 시 지원금\n주민 공익사업 운영"}].forEach((c,i)=>{
    const cx=0.5+i*3.15,cy=1.85,cw=2.85;
    s.addShape("rect",{x:cx,y:cy,w:cw,h:0.06,fill:{color:C.blue}});
    s.addShape("rect",{x:cx,y:cy+0.06,w:cw,h:1.85,fill:{color:C.cardBg},line:{color:C.border,width:0.5}});
    s.addImage({data:svgB64(c.icon("#2563EB")),x:cx+1.0,y:cy+0.2,w:0.6,h:0.6});
    s.addText(c.t,{x:cx,y:cy+0.85,w:cw,h:0.35,fontFace:FM,fontSize:13,bold:true,color:C.textDark,align:"center"});
    s.addText(c.d,{x:cx+0.2,y:cy+1.2,w:cw-0.4,h:0.6,fontFace:FB,fontSize:11,color:C.textBody,align:"center",valign:"top"});
  });
  // Bottom: activity summary bar
  s.addShape("rect",{x:0.5,y:4.0,w:9.1,h:1.35,fill:{color:C.cardBg},line:{color:C.border,width:0.5},rectRadius:0.05});
  s.addShape("rect",{x:0.5,y:4.0,w:9.1,h:0.06,fill:{color:C.green}});
  s.addImage({data:svgB64(I.people("#16A34A")),x:0.8,y:4.15,w:0.24,h:0.24});
  s.addText("주요 봉사 실적",{x:1.1,y:4.1,w:2.0,h:0.35,fontFace:FM,fontSize:12,bold:true,color:C.textDark,valign:"middle"});
  s.addText(bullets(["원지회 회의/집회/공청회 참여  |  구민체육대회/면민의날 지원  |  불우이웃 김장봉사","원삼초 100주년 기념행사  |  3.21만세운동/송년의밤  |  대보름맞이 척사대회 개최","마을 제초/정화작업  |  노인회관 청소 및 집수리 봉사  |  독거노인 지원 활동"]),
    {x:0.8,y:4.5,w:8.5,h:0.8,fontFace:FB,fontSize:10,color:C.textBody,valign:"top",paraSpaceAfter:4,lineSpacingMultiple:1.15});
}

// ═══ 17. 봉사활동 — 행사 지원 (NEW 사진 슬라이드) ═
{const s=pptx.addSlide();hdr(s,"사회공헌 — 행사 지원 봉사",17);tabs(s,4);bg(s);sec(s,"VOLUNTEER","행사 지원 및 봉사 활동");
  // 4 photos grid (2x2)
  photo(s,"slide2_그림_20.jpg",0.5,1.85,4.4,2.15);
  s.addShape("rect",{x:0.5,y:3.6,w:4.4,h:0.4,fill:{color:C.bgDark},transparency:30});
  s.addText("구민체육대회 / 면민의날 행사 지원",{x:0.7,y:3.6,w:4.0,h:0.4,fontFace:FM,fontSize:10,color:"FFFFFF",valign:"middle"});

  photo(s,"slide17_Image_0.jpg",5.1,1.85,4.5,2.15);
  s.addShape("rect",{x:5.1,y:3.6,w:4.5,h:0.4,fill:{color:C.bgDark},transparency:30});
  s.addText("불우이웃 김장봉사 활동",{x:5.3,y:3.6,w:4.1,h:0.4,fontFace:FM,fontSize:10,color:"FFFFFF",valign:"middle"});

  photo(s,"slide18_Picture_2.jpg",0.5,4.15,3.0,1.3);
  s.addShape("rect",{x:0.5,y:5.05,w:3.0,h:0.4,fill:{color:C.bgDark},transparency:30});
  s.addText("대보름맞이 척사대회",{x:0.7,y:5.05,w:2.6,h:0.4,fontFace:FM,fontSize:10,color:"FFFFFF",valign:"middle"});

  photo(s,"slide18_Image_3.jpg",3.7,4.15,3.0,1.3);
  s.addShape("rect",{x:3.7,y:5.05,w:3.0,h:0.4,fill:{color:C.bgDark},transparency:30});
  s.addText("마을 제초 및 정화작업",{x:3.9,y:5.05,w:2.6,h:0.4,fontFace:FM,fontSize:10,color:"FFFFFF",valign:"middle"});

  photo(s,"slide19_Picture_3.jpg",6.9,4.15,2.7,1.3);
  s.addShape("rect",{x:6.9,y:5.05,w:2.7,h:0.4,fill:{color:C.bgDark},transparency:30});
  s.addText("노인회관 봉사활동",{x:7.1,y:5.05,w:2.3,h:0.4,fontFace:FM,fontSize:10,color:"FFFFFF",valign:"middle"});
}

// ═══ 18. 마감 ════════════════════════════════════
{const s=pptx.addSlide();s.background={fill:C.bgDark};
  photo(s,"slide2_그림_20.jpg",0,0,10,5.625,{transparency:93});
  s.addShape("rect",{x:9.94,y:0,w:0.06,h:5.625,fill:{color:C.blue}});
  s.addShape("rect",{x:0,y:0,w:0.06,h:5.625,fill:{color:C.blue}});
  const logo=img("로고2.png"); if(logo) s.addImage({data:logo,x:4.25,y:0.5,w:1.5,h:1.46});
  s.addText("원삼청년회,",{x:0,y:2.1,w:10,h:0.7,fontFace:FH,fontSize:42,color:"FFFFFF",align:"center",valign:"middle"});
  s.addText("지역과 함께 성장합니다",{x:0,y:2.75,w:10,h:0.7,fontFace:FH,fontSize:42,color:"FFFFFF",align:"center",valign:"middle"});
  s.addShape("line",{x:3.5,y:3.7,w:3,h:0,line:{color:C.blue,width:2}});
  s.addText("지역 발전을 위해 발로 뛰고 땀흘리며 최선의 노력을 다하겠습니다",{x:1,y:3.9,w:8,h:0.35,fontFace:FB,fontSize:12,color:C.textMuted,align:"center"});
  s.addText("(사)원삼면지역발전협의회 · 원삼청년회  |  2026",{x:1,y:4.8,w:8,h:0.3,fontFace:FL,fontSize:11,color:C.pageNum,align:"center"});
}

await pptx.writeFile({fileName:"원삼청년매점_운영보고_v4.pptx"});
console.log("Done: 원삼청년매점_운영보고_v4.pptx");
