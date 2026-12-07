// V0.9: verified, uncompressed DOCX recipe template. No third-party library.
const enc=new TextEncoder(), dec=new TextDecoder("utf-8",{fatal:true});
const HASH="f96be35b0bfe54a5e1d44bcae6a1d82729266275ec6b5e7c98a8cdf06c3edf64";
const keys=["Etablissement","AdresseEtablissement","TelephoneEtablissement","CiviliteChef","ChefEtablissement","Civilite","Nom","Prenom","DateNaissance","Terminale","Telephone","Email","DateImmersion","IntituleFormation","DateRedaction"];
const xmlEscape=v=>String(v).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g,"").replace(/[\r\n\t]+/g," ").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&apos;"}[c]));
const table=Uint32Array.from({length:256},(_,n)=>{for(let i=0;i<8;i++)n=(n>>>1)^((n&1)?0xedb88320:0);return n>>>0;});
function crc32(data){let c=0xffffffff;for(const byte of data)c=(c>>>8)^table[(c^byte)&255];return (c^0xffffffff)>>>0;}
const buffer=n=>{const a=new Uint8Array(n);return [a,new DataView(a.buffer)];};
function concat(parts){const out=new Uint8Array(parts.reduce((n,p)=>n+p.length,0));let at=0;for(const p of parts){out.set(p,at);at+=p.length;}return out;}
const CTM_HASH="12f5c97495086db71b127243b5b287b3be6235302813f7ce134c59bcd6908d6f";
// Reflow the verified templates without changing stored model bytes.
const SIGNED_HASH="22ec105709ccf4d1bc402147fcf8755e3c57283ef2e2dee0a2c4e99184e2939e";
const SIGNED_CTM_HASH="b12467abc31a430b13dbfd38d83a5bfc32fc94af81eaad071be37d84ef2b2369";
function cleanLayout(xml,ctm,signed=false){
 const pRe=/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/g;
 const textOf=p=>Array.from(p.matchAll(/<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g),m=>m[1]).join("");
 const run=(t,bold=false)=>'<w:r><w:rPr>'+(bold?'<w:b/><w:bCs/>':'')+'<w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t xml:space="preserve">'+t+'</w:t></w:r>';
 const para=(runs,after=0)=>'<w:p><w:pPr><w:pStyle w:val="Corpsdetexte"/><w:spacing w:before="0" w:after="'+after+'" w:line="260" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:jc w:val="left"/></w:pPr>'+runs+'</w:p>';
 const field=(label,key)=>para(run(label+" : ",true)+run("[["+key+"]]"));
 let counts={civil:0,nom:0,prenom:0,date:0,sign:0,head:0,rep:0};
 const place=ctm?"Centre Tezenas Du Montcel Formation":"lycée Tezenas du Montcel";
 const rep=ctm?"Christelle VALLA, directrice d’établissement":"Yoann QUITAUD, directeur d’établissement";
 const out=xml.replace(pRe,p=>{
   const t=textOf(p);
   if(t.includes("[[Civilite]]")){counts.civil++;return field("Civilité","Civilite");}
   if(t.includes("[[Nom]]")){counts.nom++;return field("Nom","Nom");}
   if(t.includes("[[Prenom]]")){counts.prenom++;return field("Prénom","Prenom");}
   if(t.includes("[[DateRedaction]]")){counts.date++;return para(run("Fait à Saint-Étienne, le ",true)+run("[[DateRedaction]]",true),160);}
   if(t.startsWith("Le chef d’établissement du ")&&t.includes("Le proviseur/")){counts.sign++;return ""; }
   if(t.startsWith("Pascal PUGNET")&&t.includes("cheffe")){counts.head++;return "";}
   if(t.startsWith("Pour Ordre,")&&t.includes(rep)){
      counts.rep++;
      const drawings=Array.from(p.matchAll(/<w:r(?:\s[^>]*)?>[\s\S]*?<\/w:r>/g),m=>m[0]).filter(r=>r.includes("TamponSignaturePugnet")&&r.includes("<w:drawing>"));
      if(signed&&drawings.length!==1)throw Error("template_fields");
      const image=signed?para(drawings[0].replace(/\b(cx|cy)="(\d+)"/g,(_,axis,n)=>axis+'="'+Math.round(Number(n)*1.35)+'"').replace(/<w:br\s*\/>/g,""),100):"";
      const cell=(lines,stamp="")=>'<w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/><w:vAlign w:val="top"/></w:tcPr>'+lines.map((l,i)=>para(run(l,i===0),i===lines.length-1?(stamp?0:900):0)).join("")+stamp+'</w:tc>';
      return '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:tblLayout w:type="fixed"/><w:tblBorders><w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="nil"/><w:right w:val="nil"/><w:insideH w:val="nil"/><w:insideV w:val="nil"/></w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="5000"/><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:trPr><w:cantSplit/></w:trPr>'+cell(["Le chef d’établissement","du "+place,"Pascal PUGNET",...(ctm?["Pour Ordre, "+rep]:[])],image)+cell(["Le proviseur / la proviseure du lycée","Le chef / La cheffe d’établissement"])+'</w:tr></w:tbl>';
   }
   return p;
 });
 if(Object.values(counts).some(n=>n!==1))throw Error("template_fields");
 return out;
}

export async function fillStoredDocx(input,values,ctm=false){
 const bytes=new Uint8Array(input);
 const hash=Array.from(new Uint8Array(await crypto.subtle.digest("SHA-256",bytes)),b=>b.toString(16).padStart(2,"0")).join("");
 const signed=hash===(ctm?SIGNED_CTM_HASH:SIGNED_HASH);
 if(!signed&&hash!==(ctm?CTM_HASH:HASH))throw Error("template_integrity_"+bytes.length+"_"+hash+"_"+(bytes[0]===80&&bytes[1]===75?"zip":"nonzip"));
 const v=new DataView(bytes.buffer,bytes.byteOffset,bytes.byteLength),entries=[];
 let p=0,filled=0;
 while(p+30<=bytes.length&&v.getUint32(p,true)===0x04034b50){
   const flags=v.getUint16(p+6,true),method=v.getUint16(p+8,true),crc=v.getUint32(p+14,true),size=v.getUint32(p+18,true),plain=v.getUint32(p+22,true),nl=v.getUint16(p+26,true),xl=v.getUint16(p+28,true);
   if(flags!==0||method!==0||plain!==size||p+30+nl+xl+size>bytes.length)throw Error("template_zip");
   const name=bytes.slice(p+30,p+30+nl),start=p+30+nl+xl;let data=bytes.slice(start,start+size),checksum=crc;
   if(dec.decode(name)==="word/document.xml"){
     const source=dec.decode(data),seen=new Set();
     const oldRepresentative="Jérôme LEVET, directeur Campus supérieur";
     if(source.split(oldRepresentative).length!==2)throw Error("template_fields");
     let original=source.replace(oldRepresentative,ctm?"Christelle VALLA, directrice d’établissement":"Yoann QUITAUD, directeur d’établissement");
     if(ctm){
       for(const [before,after] of [
         ["LYCÉE GÉNÉRAL ET TECHNOLOGIQUE PRIVÉ TEZENAS DU MONTCEL","CENTRE TEZENAS DU MONTCEL FORMATION"],
         [" du lycée Tezenas du Montcel"," du Centre Tezenas Du Montcel Formation"]
       ]){
         if(original.split(before).length!==2)throw Error("template_fields");
         original=original.replace(before,after);
       }
     }
     const xml=cleanLayout(original,ctm,signed).replace(/CONVENTION\s*[—–-]\s*RECETTE\s*\/\s*NON SIGNÉE/g,"CONVENTION — NON SIGNÉE").replace(/\[\[([A-Za-z]+)\]\]/g,(_,k)=>{
       if(!keys.includes(k)||seen.has(k)||typeof values[k]!=="string"||!values[k].trim())throw Error("template_fields");
       seen.add(k);return xmlEscape(values[k]);
     });
     if(seen.size!==keys.length)throw Error("template_fields");
     data=enc.encode(xml);checksum=crc32(data);filled++;
   }
   entries.push({name,data,crc:checksum});p=start+size;
 }
 if(filled!==1||entries.length!==((ctm?31:19)+(signed?1:0))||v.getUint32(p,true)!==0x02014b50)throw Error("template_zip");
 const local=[],central=[];let offset=0,centralSize=0;
 for(const e of entries){
   const [h,d]=buffer(30);
   d.setUint32(0,0x04034b50,true);d.setUint16(4,20,true);d.setUint16(12,33,true);d.setUint32(14,e.crc,true);d.setUint32(18,e.data.length,true);d.setUint32(22,e.data.length,true);d.setUint16(26,e.name.length,true);
   local.push(h,e.name,e.data);
   const [c,cv]=buffer(46);
   cv.setUint32(0,0x02014b50,true);cv.setUint16(4,20,true);cv.setUint16(6,20,true);cv.setUint16(14,33,true);cv.setUint32(16,e.crc,true);cv.setUint32(20,e.data.length,true);cv.setUint32(24,e.data.length,true);cv.setUint16(28,e.name.length,true);cv.setUint32(42,offset,true);
   central.push(c,e.name);centralSize+=46+e.name.length;offset+=30+e.name.length+e.data.length;
 }
 const [end,ev]=buffer(22);ev.setUint32(0,0x06054b50,true);ev.setUint16(8,entries.length,true);ev.setUint16(10,entries.length,true);ev.setUint32(12,centralSize,true);ev.setUint32(16,offset,true);
 return concat([...local,...central,end]);
}
function base(env){return "https://graph.microsoft.com/v1.0/sites/"+encodeURIComponent(env.SP_SITE_ID)+"/drive";}
const headers=token=>({Authorization:"Bearer "+token});
async function readBytes(url,token,stage){
 let r;
 try{r=await fetch(url,{headers:{...headers(token),"Accept":"application/octet-stream","Cache-Control":"no-cache"},redirect:"manual"});}catch{throw Error(stage+"_graph_fetch");}
 for(let n=0;[301,302,303,307,308].includes(r.status);n++){
   if(n>=5)throw Error(stage+"_redirect_limit");
   const loc=r.headers.get("Location");let target;
   try{target=new URL(loc,url);}catch{throw Error(stage+"_redirect");}
   if(!loc||target.protocol!=="https:"||target.username||target.password)throw Error(stage+"_redirect");
   // Graph supplies a preauthenticated URL. Never forward its bearer token.
   try{r=await fetch(target.toString(),{headers:{"Accept":"application/octet-stream","Cache-Control":"no-cache"},redirect:"manual"});}catch{throw Error(stage+"_redirect_fetch");}
   url=target.toString();
 }
 if(!r.ok)throw Error(stage+"_http_"+r.status);
 let bytes;try{bytes=await r.arrayBuffer();}catch{throw Error(stage+"_body");}
 if(bytes.byteLength===0||bytes.byteLength>10000000)throw Error(stage+"_size");
 return bytes;
}
const idOK=id=>typeof id==="string"&&/^IMM-[a-f0-9-]{36}$/.test(id);
const name=(id,ext)=>id+"."+ext;
const friendlyName=row=>{
 const clean=(v,n)=>String(v||"").normalize("NFD").replace(/[\u0300-\u036f]/g,"").replace(/[^a-zA-Z0-9-]+/g,"_").replace(/^_+|_+$/g,"").slice(0,n)||"Inconnu";
 return "Convention_"+(row.Voie==="Apprentissage"?"CTM_":"Initial_")+clean(row.Nom,35).toUpperCase()+"_"+clean(row.Prenom,25)+"_"+clean(String(row.IntituleFormation||"").replace(/^BTS\s+/i,""),35)+"_"+clean(row.DateImmersion,10)+".pdf";
};
const path=(env,folder,filename)=>base(env)+"/root:/"+folder+"/"+encodeURIComponent(filename)+":/content";
async function upload(env,token,filename,bytes,contentType){
 let r;try{r=await fetch(path(env,"Conventions",filename),{method:"PUT",headers:{...headers(token),"Content-Type":contentType},body:bytes,redirect:"manual"});}catch{throw Error("upload_"+(filename.endsWith(".pdf")?"pdf":"docx")+"_fetch");}
 if(!r.ok)throw Error("upload_http_"+r.status);
 let item;try{item=await r.json();}catch{throw Error("upload_json");}if(typeof item.id!=="string"||!item.id)throw Error("upload_id");return item;
}
const formatDate=d=>{if(typeof d!=="string"||!/^\d{4}-\d{2}-\d{2}$/.test(d))throw Error("date_invalid");return d.split("-").reverse().join("/");};
export async function generateRecipe(env,g,row){
 if(!idOK(row.ReservationID)||!["Voie scolaire","Apprentissage"].includes(row.Voie)||row.Statut!=="Validee"||row.VersionAcceptation!=="V1.0")throw Error("recipe_only");
 const values=Object.fromEntries(keys.filter(k=>!["DateNaissance","DateImmersion","DateRedaction"].includes(k)).map(k=>[k,row[k]]));
 values.DateNaissance=formatDate(row.DateNaissance);values.DateImmersion=formatDate(row.DateImmersion);
 values.DateRedaction=new Intl.DateTimeFormat("fr-FR",{timeZone:"Europe/Paris",day:"numeric",month:"long",year:"numeric"}).format(new Date());
 const ctm=row.Voie==="Apprentissage";
 const template=await readBytes(path(env,"Modeles",ctm?"Convention-CTM-Modele-Recette.bin":"Convention-Initial-Modele-Recette.bin"),g.token,"template");
 let docx;try{docx=await fillStoredDocx(template,values,ctm);}catch(e){if(/^template_(integrity_\d+_[a-f0-9]{64}_(zip|nonzip)|zip|fields)$/.test(e?.message||""))throw e;throw Error("template_fill_exception");}
 const doc=await upload(env,g.token,name(row.ReservationID,"docx"),docx,"application/vnd.openxmlformats-officedocument.wordprocessingml.document");
 const pdf=await readBytes(base(env)+"/items/"+encodeURIComponent(doc.id)+"/content?format=pdf",g.token,"conversion");
 if(new TextDecoder().decode(new Uint8Array(pdf,0,Math.min(5,pdf.byteLength)))!=="%PDF-")throw Error("conversion_not_pdf");
 const saved=await upload(env,g.token,name(row.ReservationID,"pdf"),pdf,"application/pdf");
 return {id:saved.id,filename:friendlyName(row)};
}
export async function downloadRecipe(env,g,row){
 if(!idOK(row.ReservationID)||row.VersionAcceptation!=="V1.0"||!row.ConventionID||!["Generee","PDF accepte Graph","PDF envoi incertain","PDF echec"].includes(row.StatutConvention))throw Error("not_generated");
 const pdf=await readBytes(base(env)+"/items/"+encodeURIComponent(row.ConventionID)+"/content",g.token,"download");
 if(new TextDecoder().decode(new Uint8Array(pdf,0,Math.min(5,pdf.byteLength)))!=="%PDF-")throw Error("download_not_pdf");
 return {pdf,filename:friendlyName(row)};
}

// Authenticated diagnostic: fixed fictitious data, no reservation or mail.
export async function previewConvention(env,g,ctm){
 const values={Etablissement:"ETABLISSEMENT FICTIF - RECETTE",AdresseEtablissement:"Adresse fictive",TelephoneEtablissement:"0000000000",CiviliteChef:"Madame",ChefEtablissement:"TEST",Civilite:"Madame",Nom:"RECETTE",Prenom:"Camille",DateNaissance:"01/01/2008",Terminale:"Terminale générale",Telephone:"0000000000",Email:"recette@example.invalid",DateImmersion:"15/01/2027",IntituleFormation:ctm?"BTS MCO - TEST":"BTS Tourisme - TEST",DateRedaction:"07/12/2026 - RECETTE"};
 const template=await readBytes(path(env,"Modeles",ctm?"Convention-CTM-Modele-Recette.bin":"Convention-Initial-Modele-Recette.bin"),g.token,"template");
 const docx=await fillStoredDocx(template,values,ctm);
 const filename="RECETTE-"+crypto.randomUUID()+".docx";
 const item=await upload(env,g.token,filename,docx,"application/vnd.openxmlformats-officedocument.wordprocessingml.document");
 try{
 const pdf=await readBytes(base(env)+"/items/"+encodeURIComponent(item.id)+"/content?format=pdf",g.token,"conversion");
 if(new TextDecoder().decode(new Uint8Array(pdf,0,Math.min(5,pdf.byteLength)))!=="%PDF-")throw Error("conversion_not_pdf");
 return pdf;
 }finally{
 const deleted=await fetch(base(env)+"/items/"+encodeURIComponent(item.id),{method:"DELETE",headers:headers(g.token),redirect:"manual"});
 if(!deleted.ok)throw Error("recipe_cleanup_failed");
 }
}
