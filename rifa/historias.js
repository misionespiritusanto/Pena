/* Historias de Instagram del sorteo (1080x1920): video de cada premio con su ganador y video de presentación.
   Se arman en el celular/compu con canvas + WebCodecs (MP4). Usa funciones de index.html: cargarImg, lineas, rrect, cross, CFG, toast, esc, n4. */
const HV={W:1080,H:1920,FPS:30,F:"'Bricolage Grotesque',system-ui,sans-serif",C:{bg:"#e9dcc0",card:"#fbf5e6",ink:"#3b2614",brown:"#5a3b1d",mut:"#7a6450",tint:"#f1e4c6",red:"#9d171b",gold:"#d9a441",green:"#2e6b3a"}};
const hcl=(v,a=0,b=1)=>Math.min(b,Math.max(a,v)),hease=t=>1-Math.pow(1-hcl(t),3),hback=t=>{t=hcl(t);const c=1.9;return 1+(c+1)*Math.pow(t-1,3)+c*Math.pow(t-1,2)};
const hnom=n=>String(n||"").replace(/\s*\(sin vender\)\s*$/i,"").trim();
const hmarca=d=>/^@\S+$/.test(d||"")||/^(www\.)?[\w-]+(\.[a-z]{2,})+$/i.test(d||"")?d:"";
function hfont(x,w,s){x.font=`${w} ${s}px ${HV.F}`}
/* achica la letra hasta que entre en "max" renglones */
function hfit(x,t,w,peso,s,min,max){let L;for(;;){hfont(x,peso,s);L=lineas(x,t,w);if((L.length<=max&&L.every(l=>x.measureText(l).width<=w))||s<=min)return {L,s};s-=2}}
let HCR=null;
async function hprep(){try{await Promise.all([500,700,800].map(w=>document.fonts.load(w+" 60px 'Bricolage Grotesque'","ÑÁ¡0")))}catch(e){}
 if(!HCR){const i=new Image();i.src="data:image/svg+xml;charset=utf-8,"+encodeURIComponent(cross.replace("<svg ",'<svg xmlns="http://www.w3.org/2000/svg" width="862" height="1014" '));try{await i.decode();HCR=i}catch(e){}}}
function hrama(x,X,Y,rot,k){x.save();x.translate(X,Y);x.rotate(rot);x.scale(k,k);x.strokeStyle=HV.C.red;x.fillStyle=HV.C.red;x.lineWidth=5;x.lineCap="round";x.beginPath();x.moveTo(0,0);x.quadraticCurveTo(130,-22,270,0);x.stroke();
 for(let i=1;i<9;i++){const px=i*29,py=-Math.sin(i/9*Math.PI)*11;[-1,1].forEach(d=>{x.beginPath();x.moveTo(px,py);x.lineTo(px+30,py+d*30);x.stroke()});if(i%3===0){x.beginPath();x.arc(px+4,py-42,8,0,7);x.fill()}}x.restore()}
function hestr(x,X,Y,r,rot){x.save();x.translate(X,Y);x.rotate(rot);x.strokeStyle=HV.C.red;x.lineWidth=5;x.lineJoin="round";x.beginPath();for(let i=0;i<10;i++){const a=i*Math.PI/5-Math.PI/2,q=i%2?r*.45:r;x[i?"lineTo":"moveTo"](Math.cos(a)*q,Math.sin(a)*q)}x.closePath();x.stroke();x.restore()}
/* fondo fijo: se dibuja una sola vez */
function hfondo(prueba){const c=document.createElement("canvas");c.width=HV.W;c.height=HV.H;const x=c.getContext("2d"),C=HV.C;x.fillStyle=C.bg;x.fillRect(0,0,HV.W,HV.H);
 hrama(x,40,190,-.35,1.05);hrama(x,1040,1745,Math.PI-.35,1.05);hestr(x,930,130,36,.2);hestr(x,1010,200,22,-.2);hestr(x,120,1760,34,-.15);hestr(x,205,1820,20,.25);
 x.fillStyle=C.gold;rrect(x,72,262,960,1350,54);x.fill();x.fillStyle=C.card;x.strokeStyle=C.brown;x.lineWidth=7;rrect(x,60,246,960,1350,54);x.fill();x.stroke();
 x.textAlign="center";x.fillStyle=C.mut;hfont(x,700,28);x.fillText("GRUPO MISIONERO · PARROQUIA ESPÍRITU SANTO",540,318);
 x.fillStyle=C.brown;hfont(x,800,66);const w=x.measureText("RIFA NAVIDEÑA").width;x.fillText("RIFA NAVIDEÑA",514,392);if(HCR)x.drawImage(HCR,514+w/2+14,334,54,63);
 x.fillStyle=C.brown;hfont(x,700,34);x.fillText(CFG.ig||"@mision_espiritusanto",540,1672);
 if(prueba){x.save();x.fillStyle=C.red;rrect(x,250,170,580,64,32);x.fill();x.fillStyle="#fff";hfont(x,800,34);x.fillText("PRUEBA · NO VÁLIDO",540,214);x.restore()}
 return c}
function hfoto(x,im,cx,top,mw,mh){const k=Math.min(mw/im.width,mh/im.height),w=im.width*k,h=im.height*k,X=cx-w/2,Y=top+(mh-h)/2;x.drawImage(im,X,Y,w,h);x.strokeStyle=HV.C.brown;x.lineWidth=6;x.strokeRect(X,Y,w,h)}
function hconf(sem){let s=sem||7;const r=()=>(s=(s*16807)%2147483647)/2147483647,K=[HV.C.red,HV.C.gold,HV.C.green,"#5f93c4",HV.C.brown];return Array.from({length:90},(_,i)=>({x:r()*1080,y:-r()*900-30,v:520+r()*420,w:14+r()*16,h:20+r()*18,a:r()*6,g:(r()-.5)*7,o:r()*6,c:K[i%5]}))}
function hcae(x,P,t){P.forEach(p=>{const y=p.y+p.v*t;if(y<-40||y>1960)return;x.save();x.translate(p.x+Math.sin(t*2+p.o)*34,y);x.rotate(p.a+p.g*t);x.fillStyle=p.c;x.fillRect(-p.w/2,-p.h/2,p.w,p.h*Math.abs(Math.cos(t*4+p.o))+3);x.restore()})}

/* ---- video de un premio ---- */
async function hganador(g,prem,total,prueba){await hprep();const im=prem.img?await cargarImg(prem.img):null,fo=hfondo(prueba),C=HV.C,num=n4(g.num),nom=hnom(g.n),mar=hmarca(prem.d),K=hconf(g.num*31+g.pos),T0=2.2,LOCK=[3.7,4.5,5.3,6.2],TW=6.55,DUR=11.5;
 const fijo=document.createElement("canvas");fijo.width=HV.W;fijo.height=HV.H;{const x=fijo.getContext("2d");x.drawImage(fo,0,0);x.textAlign="center";
  x.fillStyle=C.red;const pt="PREMIO "+(g.k||g.pos)+(g.ex||"").toUpperCase();hfont(x,800,40);const pw=Math.max(400,x.measureText(pt).width+90);rrect(x,540-pw/2,430,pw,68,34);x.fill();x.fillStyle="#fff";x.fillText(pt,540,478);
  x.fillStyle=C.ink;const f=hfit(x,g.p,840,800,64,44,2),lh=f.s*1.06;let y=570;f.L.forEach(l=>{x.fillText(l,540,y);y+=lh});
  if(prem.d){x.fillStyle=C.mut;hfont(x,700,34);x.fillText(prem.d,540,y-8);y+=36}
  if(im)hfoto(x,im,540,y-12,780,1096-(y-12))}
 const pre=im?1140:900;
 return {DUR,fondo:im?null:"sinfoto",pinta(x,t){x.drawImage(fijo,0,0);x.textAlign="center";if(t>=TW)hcae(x,K,t-TW);
  const bw=150,gap=18,X0=540-(bw*4+gap*3)/2,win=t>=TW,p=win?1+.05*Math.sin(hcl((t-TW)/.5)*Math.PI):1;x.save();x.translate(540,pre+95);x.scale(p,p);x.translate(-540,-(pre+95));
  for(let i=0;i<4;i++){const X=X0+i*(bw+gap),fix=t>=LOCK[i];x.fillStyle=fix?C.brown:C.tint;x.strokeStyle=C.brown;x.lineWidth=6;rrect(x,X,pre,bw,190,24);x.fill();x.stroke();
   x.save();rrect(x,X+3,pre+3,bw-6,184,22);x.clip();hfont(x,800,150);
   if(fix){x.fillStyle="#fbf5e6";const d=hcl((t-LOCK[i])/.22);x.fillText(num[i],X+bw/2,pre+148-(1-hease(d))*60)}
   else if(t<T0){x.fillStyle=C.brown;x.fillText("?",X+bw/2,pre+148)}
   else{const q=(t-T0)*(13+i*1.7)+i*3,e=Math.floor(q),fr=q-e;x.fillStyle=C.brown;x.fillText(String(e%10),X+bw/2,pre+148+fr*190);x.fillText(String((e+1)%10),X+bw/2,pre+148+(fr-1)*190)}x.restore()}
  x.restore();
  if(!win){x.fillStyle=C.mut;hfont(x,700,46);x.fillText(t<T0?"¿Quién se lo lleva?":"Sorteando"+".".repeat(1+Math.floor(t*3)%3),540,pre+280)}
  else{const a=hback((t-TW)/.55);x.save();x.translate(540,pre+320);x.scale(Math.max(.01,a),Math.max(.01,a));x.fillStyle=C.red;hfont(x,800,46);let f=hfit(x,nom,860,800,82,60,1);if(f.L.length>1||x.measureText(f.L[0]).width>860)f=hfit(x,nom,860,800,62,34,2);const dos=f.L.length>1;hfont(x,800,46);x.fillText("¡Felicitaciones!",0,dos?-62:-46);x.fillStyle=C.ink;hfont(x,800,f.s);f.L.forEach((l,i)=>x.fillText(l,0,dos?8+i*f.s*1.06:f.s*.72+8));x.restore()}}}}

/* ---- video de presentación ---- */
async function hintro(){await hprep();const C=HV.C,L=PREM.map(premT).slice().reverse();const [gr,...ims]=await Promise.all([fetch("grupo.jpg").then(r=>r.blob()).then(createImageBitmap).catch(()=>null),...L.map(p=>p.img?cargarImg(p.img):null)]);
 const fo=hfondo(false),n=L.length,nu=new Set(L.map(p=>p.t)).size,A=4.2,PASO=.42,B=A+n*PASO,DUR=B+4.2,K=hconf(77),x0=document.createElement("canvas").getContext("2d");
 const pop=(x,t,t0,y,fn)=>{if(t<t0)return;const a=hback((t-t0)/.5);x.save();x.translate(540,y);x.scale(Math.max(.01,a),Math.max(.01,a));fn();x.restore()};
 return {DUR,pinta(x,t){x.drawImage(fo,0,0);x.textAlign="center";
  if(t<A){pop(x,t,-.5,530,()=>{x.fillStyle=C.red;hfont(x,800,112);x.fillText("¡Hoy sorteamos!",0,30)});
   if(gr)pop(x,t,.4,900,()=>{const w=880,h=w*gr.height/gr.width;x.save();rrect(x,-w/2,-h/2,w,h,28);x.clip();x.drawImage(gr,-w/2,-h/2,w,h);x.restore();x.strokeStyle=C.brown;x.lineWidth=6;rrect(x,-w/2,-h/2,w,h,28);x.stroke()});
   pop(x,t,1.1,1270,()=>{x.fillStyle=C.brown;hfont(x,800,150);x.fillText(nu+" premios",0,50)});
   pop(x,t,1.7,1430,()=>{x.fillStyle=C.ink;hfont(x,700,50);x.fillText("uno por uno, acá en historias",0,0)})}
  else if(t<B){const i=Math.min(n-1,Math.floor((t-A)/PASO)),f=(t-A)/PASO-i,p=L[i];x.fillStyle=C.red;hfont(x,800,60);x.fillText("Se sortean:",540,510);
   x.save();const s=.94+.06*hease(f*2.5);x.translate(540,860);x.scale(s,s);if(ims[i])hfoto(x,ims[i],0,-300,800,600);x.restore();x.fillStyle=C.ink;const g=hfit(x,p.t,860,800,72,48,3);g.L.forEach((l,k)=>x.fillText(l,540,1260+k*g.s*1.06));
   x.fillStyle=C.tint;rrect(x,160,1500,760,18,9);x.fill();x.fillStyle=C.red;rrect(x,160,1500,Math.max(18,760*(t-A)/(B-A)),18,9);x.fill()}
  else{const u=t-B;hcae(x,K,u);pop(x,u,0,640,()=>{x.fillStyle=C.red;hfont(x,800,104);x.fillText("¡Arrancamos!",0,0)});
   pop(x,u,.4,830,()=>{x.fillStyle=C.ink;hfont(x,800,64);x.fillText("Vamos del último premio",0,0);x.fillText("al primero",0,74)});
   pop(x,u,.9,1090,()=>{x.fillStyle=C.brown;hfont(x,700,52);x.fillText("Tené tus números a mano",0,0);x.fillText("y seguí las historias",0,64)});
   pop(x,u,1.4,1390,()=>{x.fillStyle=C.mut;hfont(x,700,42);x.fillText("¡Gracias por ayudarnos",0,0);x.fillText("a misionar!",0,52)})}}}}

/* ---- codificación ---- */
function hscript(u){return new Promise((k,e)=>{const s=document.createElement("script");s.src=u;s.onload=k;s.onerror=()=>e(new Error("script"));document.head.appendChild(s)})}
async function hcodec(){if(!window.VideoEncoder)return null;for(const c of ["avc1.640028","avc1.4d0028","avc1.42e028","avc1.640033","avc1.42e033"]){const o={codec:c,width:HV.W,height:HV.H,bitrate:7e6,framerate:HV.FPS,avc:{format:"avc"}};try{if((await VideoEncoder.isConfigSupported(o)).supported)return o}catch(e){}}return null}
async function hvideo(S,prog,sigue){const cv=document.createElement("canvas");cv.width=HV.W;cv.height=HV.H;const x=cv.getContext("2d",{alpha:false}),N=Math.round(S.DUR*HV.FPS),cfg=await hcodec();
 if(cfg){try{if(!window.Mp4Muxer)await hscript("mp4-muxer.js");const M=new Mp4Muxer.Muxer({target:new Mp4Muxer.ArrayBufferTarget(),video:{codec:"avc",width:HV.W,height:HV.H,frameRate:HV.FPS},fastStart:"in-memory"});let er=null;const E=new VideoEncoder({output:(c,m)=>M.addVideoChunk(c,m),error:e=>{er=e}});E.configure(cfg);
   for(let i=0;i<N;i++){if(er)throw er;if(!sigue()){E.close();return null}S.pinta(x,i/HV.FPS);const f=new VideoFrame(cv,{timestamp:Math.round(i*1e6/HV.FPS),duration:Math.round(1e6/HV.FPS)});E.encode(f,{keyFrame:i%60===0});f.close();while(E.encodeQueueSize>6&&!er)await new Promise(k=>setTimeout(k,4));if(i%6===0){prog(i/N);await new Promise(k=>setTimeout(k))}}
   await E.flush();if(er)throw er;E.close();M.finalize();return new Blob([M.target.buffer],{type:"video/mp4"})}catch(e){console.warn("WebCodecs",e)}}
 /* plan B: grabar en tiempo real */
 if(!window.MediaRecorder||!cv.captureStream)throw new Error("Este navegador no puede armar videos. Probá con Chrome o Safari actualizado.");
 const ty=["video/mp4;codecs=avc1.640028","video/mp4","video/webm;codecs=vp9","video/webm"].find(t=>MediaRecorder.isTypeSupported(t));S.pinta(x,0);const R=new MediaRecorder(cv.captureStream(HV.FPS),{mimeType:ty,videoBitsPerSecond:7e6}),P=[];R.ondataavailable=e=>e.data.size&&P.push(e.data);const fin=new Promise(k=>R.onstop=k);R.start(500);const t0=performance.now();
 await new Promise(k=>{(function f(){const t=(performance.now()-t0)/1e3;if(t>=S.DUR||!sigue())return k();S.pinta(x,t);prog(t/S.DUR);requestAnimationFrame(f)})()});R.stop();await fin;return sigue()?new Blob(P,{type:ty.split(";")[0]}):null}

/* ---- textos ---- */
function htexto(g,prem){const m=hmarca(prem.d);return `🎁 Premio ${g.k}: ${g.p}${g.ex}${m?"\n"+m:""}\n\n🎟️ Número ganador: ${n4(g.num)}\n🎉 ¡Felicitaciones, ${hnom(g.n)}!\n\n${g.i<g.de?"👉 Ahora sorteamos el otro: van a ser dos ganadores":g.k>1?`👉 Ahora va el premio ${g.k-1}`:"💛 ¡Ese fue el último premio! Gracias a todos por ayudarnos a misionar"}`}
function htextoIntro(){return `🎄 ¡Hoy sorteamos la Rifa Navideña!\n\n🎁 ${new Set(PREM.map(p=>premT(p).t)).size} premios, uno por uno, del último al primero\n🎟️ Tené tus números a mano y seguí las historias\n\n💛 ¡Gracias por ayudarnos a misionar!`}

/* ---- ventana ---- */
let HTOK=0,HURL=null;const HCACHE={};
function hcerrar(){HTOK++;const d=document.getElementById("hv");if(d)d.remove();if(HURL){URL.revokeObjectURL(HURL);HURL=null}document.body.style.overflow=""}
async function habrir(tit,clave,archivo,texto,armar){hcerrar();const yo=++HTOK,d=document.createElement("div");d.id="hv";d.setAttribute("role","dialog");d.setAttribute("aria-label",tit);d.style.cssText="position:fixed;inset:0;z-index:99;background:rgba(30,20,10,.8);overflow:auto;padding:14px";
 d.innerHTML=`<div style="max-width:420px;margin:0 auto;background:var(--card);color:var(--ink);border:3px solid var(--brown);border-radius:22px;padding:16px"><h2 style="margin:0 0 10px;text-align:center">${esc(tit)}</h2><div id="hvb"><p style="text-align:center;margin:18px 0 8px" id="hvp">Armando el video… 0%</p><div class="prog"><b id="hvg" style="width:0"></b></div><p class="mut" style="font-size:.85rem;text-align:center">Dejá esta pantalla abierta.</p></div><label for="hvt">Texto para la historia</label><textarea id="hvt" rows="8" style="width:100%;box-sizing:border-box;font:500 1rem system-ui,sans-serif;padding:10px;border:2px solid var(--line);border-radius:14px;background:var(--inp);color:var(--ink)"></textarea><button class="btn" id="hvc">📋 Copiar texto</button><button class="btn o" onclick="hcerrar()">Cerrar</button></div>`;
 document.body.appendChild(d);document.body.style.overflow="hidden";const T=d.querySelector("#hvt");T.value=texto;d.querySelector("#hvc").onclick=async()=>{try{await navigator.clipboard.writeText(T.value)}catch(e){T.select();document.execCommand("copy")}d.querySelector("#hvc").textContent="✔ Texto copiado"};
 const vivo=()=>yo===HTOK;let r;try{r=HCACHE[clave]||await (async()=>{const S=await armar();return vivo()?{b:await hvideo(S,p=>{const a=document.getElementById("hvp"),g=document.getElementById("hvg");if(vivo()&&a){a.textContent=`Armando el video… ${Math.round(p*100)}%`;g.style.width=p*100+"%"}},vivo),sf:S.fondo==="sinfoto"}:null})()}catch(e){if(vivo())d.querySelector("#hvb").innerHTML=`<p class="err" style="text-align:center">${esc(e.message||"No se pudo armar el video.")}</p>`;return}
 if(!vivo()||!r||!r.b)return;Object.keys(HCACHE).slice(0,-2).forEach(k=>delete HCACHE[k]);if(!r.sf)HCACHE[clave]=r;const mp4=/mp4/.test(r.b.type),file=new File([r.b],archivo+(mp4?".mp4":".webm"),{type:r.b.type});HURL=URL.createObjectURL(r.b);
 const comp=navigator.canShare&&navigator.canShare({files:[file]});
 d.querySelector("#hvb").innerHTML=`<video src="${HURL}" controls playsinline muted autoplay loop style="display:block;margin:0 auto;height:min(52vh,480px);aspect-ratio:9/16;border-radius:14px;background:#000"></video>${r.sf?`<p class="err" style="text-align:center">No se pudo cargar la foto del premio: el video salió sin foto. Cerrá y probá de nuevo.</p>`:""}${mp4?"":`<p class="err" style="text-align:center">Este navegador lo guardó en formato WebM, que Instagram puede rechazar. Mejor hacelo desde Chrome o Safari actualizado.</p>`}${comp?`<button class="btn pri" id="hvs">📲 Compartir o guardar el video</button>`:""}<a class="btn ${comp?"o":"pri"}" href="${HURL}" download="${esc(file.name)}" style="text-align:center;text-decoration:none;box-sizing:border-box">⬇ Descargar el video</a>`;
 if(comp)d.querySelector("#hvs").onclick=()=>navigator.share({files:[file]}).catch(e=>{if(e&&e.name!=="AbortError")toast("No se pudo compartir. Usá Descargar.")})}
function histGanador(num,modo){const g0=SE&&SE.modo===modo&&SE.gan.find(z=>z.num===num),g=g0&&Object.assign({},g0,pinfo(g0.p,g0.num,g0.pos)),pos=g&&g.k;if(!g)return toast("No encontramos ese ganador.");const P=SE.premios.map(premT),prem=P.find(p=>p.t===g.p)||P[pos-1]||{t:g.p,d:"",img:""},pr=modo!=="oficial";
 habrir(`Historia · Premio ${pos}${g.ex}`,`${modo}-${pos}-${g.num}`,`${pr?"PRUEBA ":""}Rifa Navidena premio ${String(pos).padStart(2,"0")}${g.de>1?"-"+g.i:""}`,htexto(g,prem),()=>hganador(g,prem,P.length,pr))}
function histIntro(){habrir("Historia de presentación","intro","Rifa Navidena presentacion",htextoIntro(),hintro)}
