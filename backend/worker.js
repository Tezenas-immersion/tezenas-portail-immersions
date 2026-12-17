import { generateRecipe, downloadRecipe, previewConvention } from "./conventions.js";
const CLASS_SEED=[["CG1","CG 1","BTS Comptabilité et Gestion","2026-12-10 2027-01-07 2027-01-14 2027-01-21 2027-01-28 2027-02-04 2027-02-11 2027-02-18 2027-02-25 2027-03-04 2027-03-11"],["SAM1","SAM 1","BTS AMRH (ex-SAM)","2026-12-11 2026-12-18 2027-01-08 2027-01-15 2027-01-22 2027-01-29 2027-02-05 2027-02-12 2027-02-19 2027-02-26 2027-03-05"],["MCO1","MCO 1","BTS MCO","2026-12-15 2027-01-05 2027-01-12 2027-02-02 2027-02-09 2027-02-16 2027-02-23 2027-03-02 2027-03-09"],["NDRC1","NDRC 1","BTS NDRC","2027-01-06 2027-01-13 2027-01-20 2027-02-03 2027-02-10 2027-02-17 2027-02-24 2027-03-03 2027-03-10"],["TOA1","TOA 1","BTS Tourisme","2026-12-18 2027-01-15 2027-01-22 2027-01-29 2027-02-05 2027-02-12 2027-02-19 2027-02-26 2027-03-05"],["TOB1","TOB 1","BTS Tourisme","2026-12-18 2027-01-15 2027-01-22 2027-01-29 2027-02-05 2027-02-12 2027-02-19 2027-02-26 2027-03-05"]];
// The institution has approved opening; the environment flag remains the emergency stop.
const PRIVACY_REVIEW_LOCK=false;
const publicOpen=env=>!PRIVACY_REVIEW_LOCK&&env.PUBLIC_BOOKING_ENABLED==="true"&&!!env.TURNSTILE_SECRET_KEY&&!!env.TURNSTILE_SITE_KEY;
const LIST_IDS={Formations:"76ea6394-cee3-405d-b67c-92fcfbb0c718",Disponibilites:"b92a4618-af9f-4e19-aae9-d68f8b0730f9",Reservations:"9da020ad-1265-43bd-b611-6e8c209908a4"};
async function businessGraph(env){
 const response=await fetch("https://login.microsoftonline.com/"+encodeURIComponent(env.MS_TENANT_ID)+"/oauth2/v2.0/token",{method:"POST",body:new URLSearchParams({client_id:env.MS_CLIENT_ID,client_secret:env.MS_CLIENT_SECRET,scope:"https://graph.microsoft.com/.default",grant_type:"client_credentials"})});
 if(!response.ok)throw Error("graph_token");
 const token=(await response.json()).access_token;if(!token)throw Error("graph_token");
 const base="https://graph.microsoft.com/v1.0/sites/"+encodeURIComponent(env.SP_SITE_ID)+"/lists/";
 const headers={Authorization:"Bearer "+token,"Content-Type":"application/json"};
 return {token,async read(list,fields){let next=base+LIST_IDS[list]+"/items?$expand=fields($select="+fields.join(",")+")&$top=100";const out=[];while(next){if(new URL(next).origin!=="https://graph.microsoft.com")throw Error("pagination");const r=await fetch(next,{headers});if(!r.ok)throw Error("graph_read");const j=await r.json();for(const item of j.value||[])out.push({...item.fields,_itemId:item.id,_etag:item.eTag});next=j["@odata.nextLink"]; }return out;},async add(list,fields){const r=await fetch(base+LIST_IDS[list]+"/items",{method:"POST",headers,body:JSON.stringify({fields})});if(!r.ok)throw Error("graph_write");await r.json();},async remove(list,item){if(!item._etag||!/^\d+$/.test(item._itemId))throw Error("missing_version");const r=await fetch(base+LIST_IDS[list]+"/items/"+item._itemId,{method:"DELETE",headers:{...headers,"If-Match":item._etag}});if(r.status===412)throw Error("conflict");if(!r.ok)throw Error("graph_delete");},async patch(list,item,fields){if(!item._etag||!/^\d+$/.test(item._itemId))throw Error("missing_version");const r=await fetch(base+LIST_IDS[list]+"/items/"+item._itemId+"/fields",{method:"PATCH",headers:{...headers,"If-Match":item._etag},body:JSON.stringify(fields)});if(r.status===412)throw Error("conflict");if(!r.ok)throw Error("graph_write");}};
}
const classFields=["FormationID","Intitule","Voie","Niveau","Description","Actif","Ordre"];
const slotFields=["DisponibiliteID","FormationID","AnneeID","DateImmersion","Capacite","Ouvert"];
function cutoff(){const d=new Date(new Intl.DateTimeFormat("en-CA",{timeZone:"Europe/Paris",year:"numeric",month:"2-digit",day:"2-digit"}).format(new Date())+"T00:00:00Z");d.setUTCDate(d.getUTCDate()+7);return d.toISOString().slice(0,10);}

const bookingFields=["ReservationID","DisponibiliteID","FormationID","AnneeID","IntituleFormation","Voie","DateImmersion","Nom","Prenom","Email","Telephone","Etablissement","Statut","ConventionID","StatutConvention","StatutMail","DateReservation","Civilite","DateNaissance","VilleResidence","CodePostalResidence","Terminale","SpecialitesBac","AdresseEtablissement","EmailEtablissement","TelephoneEtablissement","CiviliteChef","ChefEtablissement","Acceptation","DateAcceptation","VersionAcceptation","PlaceUnique","DemandeUnique"];
const cancelled=r=>["annule","annulee","annulé","annulée","cancelled"].includes(String(r.Statut||"").toLowerCase());
const isRecipe=r=>r.DisponibiliteID==="RECETTE-V06";
function validateCandidate(b){
 if(!b||typeof b!=="object"||Array.isArray(b))return null;
 const lengths={Nom:100,Prenom:100,Email:254,Telephone:30,Etablissement:200,Civilite:20,DateNaissance:10,VilleResidence:120,CodePostalResidence:5,Terminale:30,SpecialitesBac:200,AdresseEtablissement:400,EmailEtablissement:254,TelephoneEtablissement:30,CiviliteChef:20,ChefEtablissement:200};
 const out={};
 for(const [k,max] of Object.entries(lengths)){if(typeof b[k]!=="string"||!b[k].trim()||b[k].trim().length>max)return null;out[k]=b[k].trim();}
 if(!["Madame","Monsieur"].includes(out.Civilite)||!["Madame","Monsieur"].includes(out.CiviliteChef)||!["Professionnelle","Technologique","Générale"].includes(out.Terminale))return null;
 if(!/^\d{5}$/.test(out.CodePostalResidence)||![out.Email,out.EmailEtablissement].every(e=>/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(e))||![out.Telephone,out.TelephoneEtablissement].every(t=>/^[+0-9().\s-]{6,30}$/.test(t)&&t.replace(/\D/g,"").length>=6))return null;
 const d=new Date(out.DateNaissance+"T12:00:00Z");if(!/^\d{4}-\d{2}-\d{2}$/.test(out.DateNaissance)||!Number.isFinite(d.getTime())||d.toISOString().slice(0,10)!==out.DateNaissance||out.DateNaissance<"1900-01-01"||d>new Date())return null;
 if(b.Acceptation!==true||b.PrivacyConsent!==true)return null;return {...out,Acceptation:true};
}
function remaining(slot,rows){return Math.max(0,Number(slot.Capacite)-rows.filter(r=>r.DisponibiliteID===slot.DisponibiliteID&&!cancelled(r)).length);}

const TENANT="a7f315c0-79f6-4c05-92b6-c9396003e258";
const API_ID="281e44b3-c333-4048-96e8-9765b2e6e30f";
const SPA_ID="1cbae7de-d9fc-4659-a7da-c0623c96e789";
const issuer="https://login.microsoftonline.com/"+TENANT+"/v2.0";
function decode(s){if(!/^[A-Za-z0-9_-]+$/.test(s))throw Error("encoding");return Uint8Array.from(atob(s.replace(/-/g,"+").replace(/_/g,"/").padEnd(Math.ceil(s.length/4)*4,"=")),c=>c.charCodeAt(0));}
function object(s){return JSON.parse(new TextDecoder().decode(decode(s)));}
let keysCache=null, keysUntil=0;
async function keys(force=false){
  if(!force&&keysCache&&Date.now()<keysUntil)return keysCache;
  const response=await fetch("https://login.microsoftonline.com/"+TENANT+"/discovery/v2.0/keys",{redirect:"manual"});
  if(!response.ok)throw Error("jwks_http_"+response.status);
  const data=await response.json();if(!Array.isArray(data.keys))throw Error("keys");
  keysCache=data.keys;keysUntil=Date.now()+3600000;return keysCache;
}
async function authorize(request){
  const deny=reason=>{console.warn("admin_auth_rejected",reason);return 401;};
  const value=request.headers.get("Authorization")||"";
  if(!value.startsWith("Bearer ")||value.length>20000)return deny("bearer");
  let stage="decode";
  try{
    const parts=value.slice(7).split(".");if(parts.length!==3)return deny("format");
    const h=object(parts[0]), p=object(parts[1]);
    if(h.alg!=="RS256"||typeof h.kid!=="string")return deny("algorithm");
    const now=Math.floor(Date.now()/1000);
    if(p.ver!=="2.0")return deny("token_version");
    if(p.iss!==issuer)return deny("issuer");
    if(p.tid!==TENANT)return deny("tenant");
    if(p.aud!==API_ID)return deny("audience");
    if(p.azp!==SPA_ID)return deny("client");
    if(typeof p.oid!=="string")return deny("identity");
    if(!Number.isFinite(p.exp)||!Number.isFinite(p.nbf)||p.exp<=now||p.nbf>now+60)return deny("validity");
    const match=k=>k.kid===h.kid&&k.kty==="RSA"&&(!k.use||k.use==="sig");
    stage="jwks_fetch";
    let jwk=(await keys()).find(match);if(!jwk)jwk=(await keys(true)).find(match);if(!jwk)return deny("signing_key");
    stage="jwks_issuer";
    if(jwk.issuer&&jwk.issuer.replace("{tenantid}",TENANT)!==issuer)return deny("key_issuer");
    stage="key_import";
    const key=await crypto.subtle.importKey("jwk",{kty:"RSA",n:jwk.n,e:jwk.e,alg:"RS256",ext:true},{name:"RSASSA-PKCS1-v1_5",hash:"SHA-256"},false,["verify"]);
    stage="signature_verify";
    if(!await crypto.subtle.verify("RSASSA-PKCS1-v1_5",key,decode(parts[2]),new TextEncoder().encode(parts[0]+"."+parts[1])))return deny("signature");
    if(typeof p.scp!=="string"||!p.scp.split(" ").includes("access_as_user")||!Array.isArray(p.roles)||!p.roles.includes("Immersions.Admin"))return 403;
    return 200;
  }catch(e){
    const type=["TypeError","DataError","OperationError","NotSupportedError","InvalidAccessError","SyntaxError","Error"].includes(e?.name)?e.name:"UnknownError";
    const code=/^jwks_http_[0-9]{3}$/.test(e?.message||"")?e.message:"";
    return deny("verification_exception_"+stage+"_"+type+(code?"_"+code:""));
  }
}


const COMM_DEFAULT={replyBTS:"secretariatbts@tezenas.org",replyCTM:"secretariatalternance@tezenas.org",copiesBTS:"y.quitaud@tezenas.org; secretariatbts@tezenas.org; educbts@groupetezenas.org",copiesCTM:"c.valla@groupetezenas.org",welcome:"",confirmationSubject:"Immers’Tez — Confirmation de votre inscription",confirmationBody:"Bonjour {{prenom}},\n\nNous vous confirmons votre inscription à une journée d’immersion.\nFormation : {{formation}}\nCampus : {{campus}}\nAdresse : {{adresse}}\nTéléphone : {{telephone}}\nDate : {{date}}\n\nVotre convention vous sera adressée dans un second mail après validation de votre dossier par notre équipe. Les horaires précis vous seront communiqués par la vie scolaire.\n\nCordialement,\nL’équipe Immers’Tez",conventionSubject:"Immers’Tez — Votre convention — {{nom}} {{prenom}}",conventionBody:"Bonjour,\n\nVeuillez trouver en pièce jointe la convention d’immersion de {{prenom}} {{nom}}. Merci de la faire signer par votre établissement scolaire et de la rapporter le jour de votre immersion.\nFormation : {{formation}}\nCampus : {{campus}}\nAdresse : {{adresse}}\nTéléphone : {{telephone}}\nDate : {{date}}\nRéférence : {{reference}}\n\nCordialement,\nL’équipe Immers’Tez"};
const commKeys=Object.keys(COMM_DEFAULT);
const variables=["prenom","nom","formation","campus","date","reference","classe","adresse","telephone"];
function checkComm(v){
 if(!v||typeof v!=="object"||Array.isArray(v))throw Error("communication_invalid");
 const out={};
 for(const k of commKeys){
   const x=v[k]??((k.startsWith("copies")||k.startsWith("reply"))?COMM_DEFAULT[k]:undefined),subject=k.endsWith("Subject");
   if(k.startsWith("reply")){if(typeof x!=="string"||x.length>254||!/^[a-z0-9.!#$%&'*+/=?^_+-]+@(tezenas\.org|groupetezenas\.org)$/i.test(x.trim()))throw Error("communication_addresses");out[k]=x.trim().toLowerCase();continue;}
   if(k.startsWith("copies")){if(typeof x!=="string"||x.length>4000)throw Error("communication_invalid");const addresses=parseCopies(x);out[k]=addresses.join("; ");continue;}
   if(typeof x!=="string"||x.length>(subject?180:4000)||(!["welcome"].includes(k)&&!x.trim())||(subject&&/[\r\n]/.test(x)))throw Error("communication_invalid");
   if(k!=="welcome"&&[...x.matchAll(/\{\{([^{}]+)\}\}/g)].some(m=>!variables.includes(m[1])))throw Error("communication_variable");
   out[k]=x;
 }
 return out;
}
const commPath=env=>"https://graph.microsoft.com/v1.0/sites/"+encodeURIComponent(env.SP_SITE_ID)+"/drive/root:/Modeles/Communication-ImmersTez.json:/content";
async function getComm(env,g){
 let r=await fetch(commPath(env),{headers:{Authorization:"Bearer "+g.token},redirect:"manual"});
 if(r.status===404)return {...COMM_DEFAULT};
 for(let i=0;[301,302,303,307,308].includes(r.status);i++){
   const loc=r.headers.get("Location");if(!loc||i>=5)throw Error("communication_read");
   const u=new URL(loc);if(u.protocol!=="https:"||u.username||u.password)throw Error("communication_read");
   r=await fetch(u.toString(),{redirect:"manual"});
 }
 if(!r.ok)throw Error("communication_read");
 const raw=await r.text();if(raw.length>25000)throw Error("communication_read");
 return checkComm(JSON.parse(raw));
}
async function saveComm(env,g,v){
 const settings=checkComm(v);
 const r=await fetch(commPath(env),{method:"PUT",headers:{Authorization:"Bearer "+g.token,"Content-Type":"application/json"},body:JSON.stringify(settings),redirect:"manual"});
 if(!r.ok)throw Error("communication_write");return settings;
}
async function commRevision(settings){const bytes=new TextEncoder().encode(JSON.stringify(settings));return Array.from(new Uint8Array(await crypto.subtle.digest("SHA-256",bytes)),b=>b.toString(16).padStart(2,"0")).join("");}
function parseCopies(value){
 const addresses=[...new Set(value.split(/[;,\s]+/).filter(Boolean).map(x=>x.toLowerCase()))];
 if(addresses.length>20||addresses.some(x=>x.length>254||!/^[a-z0-9.!#$%&'*+/=?^_+-]+@[a-z0-9-]+(?:\.[a-z0-9-]+)+$/i.test(x)))throw Error("communication_addresses");
 return addresses;
}
function staffCopies(settings,way,recipient){
 return parseCopies(settings[way==="Apprentissage"?"copiesCTM":"copiesBTS"]).filter(x=>x!==String(recipient).toLowerCase()).map(address=>({emailAddress:{address}}));
}
function reservationState(row){
 if(cancelled(row))return "Annulee";
 if(row.Statut==="Validee"||(row.Statut==="Confirmee"&&row.StatutConvention==="PDF accepte Graph"))return "Validee";
 return "En attente";
}
function mailText(settings,type,row){
 const campus=row.Voie==="Apprentissage"?"Campus Alternance":"Campus Initial";
 const date=String(row.DateImmersion||"").split("-").reverse().join("/");
 const values={adresse:row.Voie==="Apprentissage"?"31 boulevard Alfred de Musset, Saint-Étienne":"5 rue Lamartine, 42000 Saint-Étienne",telephone:row.Voie==="Apprentissage"?"04 77 79 14 08":"04 77 92 36 27",prenom:row.Prenom,nom:row.Nom,formation:row.IntituleFormation,campus,date,reference:row.ReservationID,classe:row.FormationID};
 const render=t=>t.replace(/\{\{([^{}]+)\}\}/g,(_,k)=>String(values[k]??""));
 const esc=t=>String(t).replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
 const title=type==="confirmation"?"Confirmation de votre inscription":"Votre convention d’immersion";
 const body=esc(render(settings[type+"Body"])).replace(/\r\n?/g,"\n").split(/\n{2,}/).map(p=>'<p style="margin:0 0 16px;line-height:1.55;overflow-wrap:anywhere">'+p.replace(/\n/g,"<br>")+'</p>').join("");
 const html='<html><body style="margin:0;background:#f3f6fa;font-family:Arial,sans-serif;color:#102c6b"><table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="background:#f3f6fa"><tr><td align="center" style="padding:24px 12px"><table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="max-width:640px;background:#ffffff;border:1px solid #dce5ed"><tr><td bgcolor="#102c6b" style="padding:24px;color:#ffffff;border-bottom:5px solid #a5cf38"><div style="font-size:30px;font-weight:bold;color:#ffffff">Immers’Tez</div><div style="font-size:17px;color:#ffffff;margin-top:8px">'+title+'</div></td></tr><tr><td style="padding:24px;font-size:15px;color:#24374a">'+body+'</td></tr><tr><td bgcolor="#edf3fa" style="padding:16px 24px;font-size:12px;color:#526579">Groupe Tézenas du Montcel · '+esc(campus)+'<br><a href="https://tezenas.org/" style="color:#102c6b">Site officiel</a></td></tr></table></td></tr></table></body></html>';
 return {replyTo:[{emailAddress:{address:settings[row.Voie==="Apprentissage"?"replyCTM":"replyBTS"]}}],subject:render(settings[type+"Subject"]).replace(/[\r\n]/g," ").slice(0,240),body:{contentType:"HTML",content:html}};
}

function allowedRecipeEmail(email){return typeof email==="string"&&email.length<=254&&(/^[a-z0-9.!#$%&'*+/=?^_+-]+@(groupetezenas\.org|tezenas\.org)$/.test(email)||email==="ludovic.lorito@trustteam.fr");}
async function recipeConventionPipeline(env,g,id){
 let row=(await g.read("Reservations",bookingFields)).find(x=>x.ReservationID===id);
 if(!row||row.Statut!=="Validee"||row.VersionAcceptation!=="V1.0"||!["Voie scolaire","Apprentissage"].includes(row.Voie)||!/^IMM-[a-f0-9-]{36}$/.test(id))throw Error("recipe_only");
 if(!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(row.Email))throw Error("invalid_email");
 if(!row.ConventionID){
   const saved=await generateRecipe(env,g,row);
   await g.patch("Reservations",row,{ConventionID:saved.id,StatutConvention:"Generee"});
   row=(await g.read("Reservations",bookingFields)).find(x=>x.ReservationID===id);
 }
 if(!row)throw Error("graph_read");
 if(["PDF accepte Graph","PDF envoi incertain"].includes(row.StatutConvention))return row.StatutConvention;
 if(row.StatutMail!=="Accepte Graph")return "Convention generee — confirmation non acceptee";
 if(!["Generee","PDF echec"].includes(row.StatutConvention))throw Error("convention_state");
 const {pdf,filename}=await downloadRecipe(env,g,{...row,StatutConvention:"Generee"});
 if(pdf.byteLength>2500000)throw Error("attachment_too_large");
 let binary="";const bytes=new Uint8Array(pdf);
 for(let i=0;i<bytes.length;i+=8192)binary+=String.fromCharCode(...bytes.subarray(i,i+8192));
 const contentBytes=btoa(binary);
 const settings=await getComm(env,g);
 // Persist an uncertain state BEFORE sending; never auto-retry an ambiguous submission.
 await g.patch("Reservations",row,{StatutConvention:"PDF envoi incertain"});
 let status="PDF envoi incertain";
 try{
   const response=await fetch("https://graph.microsoft.com/v1.0/users/"+encodeURIComponent("Tezenas-immersion@tezenas.org")+"/sendMail",{method:"POST",headers:{Authorization:"Bearer "+g.token,"Content-Type":"application/json"},body:JSON.stringify({message:{...mailText(settings,"convention",row),toRecipients:[{emailAddress:{address:row.Email}}],bccRecipients:staffCopies(settings,row.Voie,row.Email),attachments:[{"@odata.type":"#microsoft.graph.fileAttachment",name:filename,contentType:"application/pdf",contentBytes}]},saveToSentItems:true})});
   status=response.status===202?"PDF accepte Graph":[400,401,403,404,413,415,429].includes(response.status)?"PDF echec":"PDF envoi incertain";
 }catch{}
 if(status!=="PDF envoi incertain"){
   const current=(await g.read("Reservations",bookingFields)).find(x=>x.ReservationID===id);
   if(!current)throw Error("graph_read");
   await g.patch("Reservations",current,{StatutConvention:status});
 }
 return status;
}

const handler = {
  async fetch(request, env) {
    const url = new URL(request.url);
    const origin = request.headers.get("Origin");
    const headers = new Headers({"Content-Type":"application/json; charset=utf-8","Cache-Control":"no-store","X-Content-Type-Options":"nosniff","Vary":"Origin"});
    if(origin === "https://tezenas-immersion.github.io") {
      headers.set("Access-Control-Allow-Origin",origin);
      headers.set("Access-Control-Allow-Methods","GET, POST, OPTIONS");
      headers.set("Access-Control-Allow-Headers","Authorization, Content-Type");
    }
    const json=(data,status=200)=>new Response(JSON.stringify(data),{status,headers});
    if(["/admin/mail-test","/admin/booking-create","/admin/booking-preview","/admin/convention-send-test","/admin/import-ctm","/admin/rename-ctm","/diagnostic/graph"].includes(url.pathname))return json({error:"disabled"},404);
    if(url.pathname==="/public/communication"||url.pathname==="/admin/communication"){
      if(request.method==="OPTIONS")return new Response(null,{status:204,headers});
      const admin=url.pathname.startsWith("/admin/");
      if(admin){const auth=await authorize(request);if(auth!==200)return json({error:auth===403?"forbidden":"unauthorized"},auth);}
      if(request.method!=="GET"&&!(admin&&request.method==="POST"))return json({error:"method_not_allowed"},405);
      try{
        const g=await businessGraph(env);
        let settings=await getComm(env,g);
        if(request.method==="POST"){
          const raw=await request.text();if(raw.length>25000)return json({error:"communication_invalid"},400);
          let b;try{b=JSON.parse(raw);}catch{return json({error:"communication_invalid"},400);}
          if(b?.revision!==await commRevision(settings))return json({error:"conflict"},409);
          settings=await saveComm(env,g,b.settings);
        }
        return json(admin?{status:"ok",settings,revision:await commRevision(settings)}:{status:"ok",welcome:settings.welcome});
      }catch(e){const error=String(e?.message||"");return json({error:["communication_invalid","communication_variable","communication_addresses","communication_read","communication_write"].includes(error)?error:"communication_failed"},["communication_invalid","communication_variable","communication_addresses"].includes(error)?400:502);}
    }
    if(url.pathname === "/admin/mail-test"){
      if(request.method==="OPTIONS")return new Response(null,{status:204,headers});
      if(request.method!=="POST")return json({error:"method_not_allowed"},405);
      const auth=await authorize(request);if(auth!==200)return json({error:auth===403?"forbidden":"unauthorized"},auth);
      try{
        const raw=await request.text();if(raw.length>1000)return json({error:"invalid_input"},400);
        let b;try{b=JSON.parse(raw);}catch{return json({error:"invalid_input"},400);}
        const to=typeof b?.email==="string"?b.email.trim().toLowerCase():"";
        if(to.length>254||(!/^[a-z0-9.!#$%&'*+/=?^_`{|}~-]+@(groupetezenas\.org|tezenas\.org)$/.test(to)&&to!=="ludovic.lorito@trustteam.fr"))return json({error:"test_address_not_allowed"},400);
        const tokenResponse=await fetch("https://login.microsoftonline.com/"+encodeURIComponent(env.MS_TENANT_ID)+"/oauth2/v2.0/token",{method:"POST",body:new URLSearchParams({client_id:env.MS_CLIENT_ID,client_secret:env.MS_CLIENT_SECRET,scope:"https://graph.microsoft.com/.default",grant_type:"client_credentials"})});
        if(!tokenResponse.ok)return json({error:"graph_token",graphHttp:tokenResponse.status},502);
        const token=(await tokenResponse.json()).access_token;if(!token)return json({error:"graph_token"},502);
        const sender="Tezenas-immersion@tezenas.org";
        const result=await fetch("https://graph.microsoft.com/v1.0/users/"+encodeURIComponent(sender)+"/sendMail",{method:"POST",headers:{Authorization:"Bearer "+token,"Content-Type":"application/json"},body:JSON.stringify({message:{subject:"[RECETTE] Immers’Tez — confirmation de test",body:{contentType:"Text",content:"Bonjour,\n\nCeci est un test technique du portail Immers’Tez. Aucune inscription réelle n’a été créée.\n\nExemple : BTS Tourisme — journée entière, horaires à confirmer.\n\nL’équipe Immers’Tez\nGroupe Tézenas du Montcel"},toRecipients:[{emailAddress:{address:to}}]},saveToSentItems:true})});
        if(result.status!==202)return json({error:result.status===403?"mail_permission_denied":"mail_send_failed",graphHttp:result.status},502);
        return json({status:"accepted",graphHttp:202,sender,recipient:to,test:true,reservationCreated:false},202);
      }catch{return json({error:"mail_test_failed"},502);}
    }
    if(url.pathname === "/public/planning") {
      if(request.method==="OPTIONS")return new Response(null,{status:204,headers});
      if(request.method!=="GET")return json({error:"method_not_allowed"},405);
      try {
        const g=await businessGraph(env);
        const [classes,slots,rows]=await Promise.all([g.read("Formations",classFields),g.read("Disponibilites",slotFields),g.read("Reservations",["DisponibiliteID","Statut"])]);
        const limit=cutoff();
        const active=classes.filter(c=>c.Actif===true&&["Voie scolaire","Apprentissage"].includes(c.Voie));
        const allowed=new Set(active.map(c=>c.FormationID));
        return json({status:"ok",reservations:publicOpen(env),siteKey:publicOpen(env)?env.TURNSTILE_SITE_KEY:null,classes:active.map(c=>({id:c.FormationID,title:c.Intitule,label:c.Niveau,order:c.Ordre,way:c.Voie})),slots:slots.filter(s=>allowed.has(s.FormationID)&&s.Ouvert===true&&/^\d{4}-\d{2}-\d{2}$/.test(s.DateImmersion)&&s.DateImmersion>limit&&Number.isInteger(s.Capacite)&&s.Capacite>0).map(s=>({classId:s.FormationID,date:s.DateImmersion,capacity:s.Capacite,remaining:remaining(s,rows)}))});
      }catch{return json({error:"planning_unavailable"},502);}
    }
    if(url.pathname==="/admin/mail-preview"){
      if(request.method==="OPTIONS")return new Response(null,{status:204,headers});
      if(request.method!=="POST")return json({error:"method_not_allowed"},405);
      const auth=await authorize(request);if(auth!==200)return json({error:"forbidden"},auth);
      let accepted=0;
      try{
        const raw=await request.text();if(raw.length>100)return json({error:"invalid_input"},400);
        let b;try{b=JSON.parse(raw);}catch{return json({error:"invalid_input"},400);}
        if(!["BTS","CTM"].includes(b?.campus))return json({error:"invalid_input"},400);
        const ctm=b.campus==="CTM",to=ctm?"c.valla@groupetezenas.org":"y.quitaud@tezenas.org";
        const g=await businessGraph(env),settings=await getComm(env,g);
        const row={Voie:ctm?"Apprentissage":"Voie scolaire",Prenom:"Camille",Nom:"RECETTE",IntituleFormation:ctm?"BTS MCO - TEST":"BTS Tourisme - TEST",FormationID:ctm?"ALT - MCO":"TOA 1",DateImmersion:"2027-01-15",ReservationID:"DEMONSTRATION"};
        const pdf=await previewConvention(env,g,ctm);
        if(pdf.byteLength>2500000)throw Error("attachment_too_large");
        let binary="";const bytes=new Uint8Array(pdf);for(let i=0;i<bytes.length;i+=8192)binary+=String.fromCharCode(...bytes.subarray(i,i+8192));
        for(const type of ["confirmation","convention"]){
          const mail=mailText(settings,type,row);
          mail.subject="[DEMONSTRATION] "+mail.subject;
          const response=await fetch("https://graph.microsoft.com/v1.0/users/"+encodeURIComponent("Tezenas-immersion@tezenas.org")+"/sendMail",{method:"POST",headers:{Authorization:"Bearer "+g.token,"Content-Type":"application/json"},body:JSON.stringify({message:{...mail,toRecipients:[{emailAddress:{address:to}}],...(type==="convention"?{attachments:[{"@odata.type":"#microsoft.graph.fileAttachment",name:"DEMONSTRATION-"+b.campus+".pdf",contentType:"application/pdf",contentBytes:btoa(binary)}]}:{})},saveToSentItems:true})});
          if(response.status!==202)return json({error:"mail_preview_failed",accepted,graphHttp:response.status},502);
          accepted++;
        }
        return json({status:"ok",accepted,recipient:to});
      }catch(e){return json({error:"mail_preview_uncertain",accepted},502);}
    }
    if(["/admin/candidate","/admin/convention-generate","/admin/convention-download"].includes(url.pathname)){
      if(request.method==="OPTIONS")return new Response(null,{status:204,headers});
      const auth=await authorize(request);if(auth!==200)return json({error:auth===403?"forbidden":"unauthorized"},auth);
      const generate=url.pathname==="/admin/convention-generate";
      if(request.method!==(generate?"POST":"GET"))return json({error:"method_not_allowed"},405);
      try{
        let id=url.searchParams.get("id");
        if(generate){const raw=await request.text();if(raw.length>500)return json({error:"invalid_input"},400);let b;try{b=JSON.parse(raw);}catch{return json({error:"invalid_input"},400);}id=b?.id;}
        if(typeof id!=="string"||!id||id.length>100)return json({error:"invalid_input"},400);
        const g=await businessGraph(env);
        const rows=await g.read("Reservations",bookingFields);
        const row=rows.find(x=>x.ReservationID===id&&!isRecipe(x));if(!row)return json({error:"not_found"},404);
        if(url.pathname==="/admin/candidate"){
          const fields=bookingFields.filter(x=>!["PlaceUnique","DemandeUnique","ConventionID"].includes(x));
          return json({status:"ok",candidate:Object.fromEntries(fields.map(k=>[k,row[k]??null]))});
        }
        if(generate){
          if(cancelled(row))return json({error:"reservation_cancelled"},409);
          if(row.Statut!=="Validee"||row.VersionAcceptation!=="V1.0"||!["Voie scolaire","Apprentissage"].includes(row.Voie))return json({error:"recipe_only"},403);
          if(row.ConventionID&&["Generee","PDF accepte Graph","PDF envoi incertain","PDF echec"].includes(row.StatutConvention))return json({status:"ok",already:true,generated:true});
          const saved=await generateRecipe(env,g,row);
          await g.patch("Reservations",row,{ConventionID:saved.id,StatutConvention:"Generee"});
          return json({status:"ok",generated:true,filename:saved.filename,mailSent:false});
        }
        const {pdf,filename}=await downloadRecipe(env,g,row);
        const downloadHeaders=new Headers(headers);downloadHeaders.set("Content-Type","application/pdf");downloadHeaders.set("Access-Control-Expose-Headers","Content-Disposition");downloadHeaders.set("Content-Disposition",'attachment; filename="'+filename+'"');
        return new Response(pdf,{status:200,headers:downloadHeaders});
      }catch(e){
        const detail=String(e?.message||"");
        const safe=/^(template_(integrity|integrity_\d+_[a-f0-9]{64}_(zip|nonzip)|zip|fields|fill_exception|size|redirect|redirect_limit|redirect_fetch|graph_fetch|body|http_\d{3})|conversion_(size|redirect|redirect_limit|redirect_fetch|graph_fetch|body|http_\d{3}|not_pdf)|upload_(http_\d{3}|id|json|pdf_fetch|docx_fetch)|download_(size|redirect|redirect_limit|redirect_fetch|graph_fetch|body|http_\d{3}|not_pdf)|date_invalid|recipe_only|not_generated|graph_read|graph_write|graph_token|conflict|missing_version)$/.test(detail)?detail:"convention_failed";
        return json({error:safe},safe==="conflict"?409:safe==="not_generated"?404:502);
      }
    }
    if(url.pathname === "/admin/convention-retry"){
      if(request.method==="OPTIONS")return new Response(null,{status:204,headers});
      if(request.method!=="POST")return json({error:"method_not_allowed"},405);
      const auth=await authorize(request);if(auth!==200)return json({error:auth===403?"forbidden":"unauthorized"},auth);
      try{const raw=await request.text();if(raw.length>500)return json({error:"invalid_input"},400);let b;try{b=JSON.parse(raw);}catch{return json({error:"invalid_input"},400);}
        if(typeof b?.id!=="string"||!/^IMM-[a-f0-9-]{36}$/.test(b.id))return json({error:"invalid_input"},400);
        const g=await businessGraph(env);return json({status:"ok",convention:await recipeConventionPipeline(env,g,b.id)});
      }catch(e){const msg=String(e?.message||"");return json({error:/^(recipe_only|convention_state|attachment_too_large|graph_read|graph_write|conflict|template_[a-z_0-9]+|conversion_[a-z_0-9]+|upload_[a-z_0-9]+|download_[a-z_0-9]+)$/.test(msg)?msg:"pipeline_failed"},502);}
    }
    if(url.pathname === "/public/booking"){
      if(request.method==="OPTIONS")return new Response(null,{status:204,headers});
      if(request.method!=="POST")return json({error:"method_not_allowed"},405);
      if(!publicOpen(env))return json({error:"registration_closed"},503);
      try{
        const raw=await request.text();if(raw.length>12000)return json({error:"invalid_input"},400);
        let b;try{b=JSON.parse(raw);}catch{return json({error:"invalid_input"},400);}
        if(!b||typeof b.requestId!=="string"||!/^imm-[a-f0-9]{32}$/.test(b.requestId)||typeof b.title!=="string"||!["Voie scolaire","Apprentissage"].includes(b.way)||typeof b.date!=="string"||!/^\d{4}-\d{2}-\d{2}$/.test(b.date))return json({error:"invalid_input"},400);
        const candidate=validateCandidate(b.candidate);
        const email=candidate?.Email;
        if(!candidate||typeof b.turnstileToken!=="string"||b.turnstileToken.length>2048)return json({error:"invalid_input"},400);
        const verification=await fetch("https://challenges.cloudflare.com/turnstile/v0/siteverify",{method:"POST",body:new URLSearchParams({secret:env.TURNSTILE_SECRET_KEY,response:b.turnstileToken})});
        const checked=await verification.json();
        if(!verification.ok||checked.success!==true||checked.hostname!=="tezenas-immersion.github.io"||checked.action!=="immersion_booking")return json({error:"verification_failed"},403);
        if(!candidate)return json({error:"invalid_input"},400);
        const g=await businessGraph(env);
        const rows=await g.read("Reservations",bookingFields);
        const prior=rows.find(r=>r.DemandeUnique===b.requestId);
        if(prior){if(prior.Email!==email||prior.Nom!==candidate.Nom||prior.Prenom!==candidate.Prenom||prior.DateImmersion!==b.date||prior.IntituleFormation!==b.title||prior.Voie!==b.way)return json({error:"conflict"},409);return json({status:"ok",saved:true,replayed:true});}
        if(rows.some(r=>!cancelled(r)&&r.VersionAcceptation==="V1.0"&&String(r.Email).toLowerCase()===email.toLowerCase()&&r.DateImmersion===b.date&&String(r.Nom).toLowerCase()===candidate.Nom.toLowerCase()&&String(r.Prenom).toLowerCase()===candidate.Prenom.toLowerCase()))return json({error:"duplicate_booking"},409);
        if(rows.filter(r=>r.VersionAcceptation==="V1.0"&&String(r.Email).toLowerCase()===email.toLowerCase()&&Date.parse(r.DateReservation)>Date.now()-86400000).length>=5)return json({error:"rate_limit"},429);
        if(b.date<=cutoff())return json({error:"deadline"},409);
        const [classes,slots]=await Promise.all([g.read("Formations",classFields),g.read("Disponibilites",slotFields)]);
        const eligible=classes.filter(c=>c.Actif===true&&c.Voie===b.way&&c.Intitule===b.title);
        const choices=slots.filter(s=>s.Ouvert===true&&s.DateImmersion===b.date&&eligible.some(c=>c.FormationID===s.FormationID)&&Number.isInteger(s.Capacite)&&s.Capacite>0&&s.Capacite<=30&&remaining(s,rows)>0).sort((a,b)=>remaining(b,rows)-remaining(a,rows)||String(a.FormationID).localeCompare(String(b.FormationID)));
        if(!choices.length)return json({error:"full_or_closed"},409);
        const used=new Set(rows.map(r=>r.PlaceUnique));
        for(const slot of choices){
          if(slots.filter(x=>x.FormationID===slot.FormationID&&x.DateImmersion===slot.DateImmersion).length!==1)return json({error:"duplicate_slot"},409);
          const cls=eligible.find(c=>c.FormationID===slot.FormationID);
          for(let i=1;i<=slot.Capacite;i++){
            const place=slot.DisponibiliteID+"#"+i;if(used.has(place))continue;
            const id="IMM-"+crypto.randomUUID(),now=new Date().toISOString();
            try{await g.add("Reservations",{...candidate,Title:id,ReservationID:id,DisponibiliteID:slot.DisponibiliteID,FormationID:cls.FormationID,AnneeID:slot.AnneeID,IntituleFormation:cls.Intitule,Voie:cls.Voie,DateImmersion:slot.DateImmersion,Statut:"En attente",StatutConvention:"En attente",StatutMail:"Incertain",DateReservation:now,DateAcceptation:now,VersionAcceptation:"V1.0",PlaceUnique:place,DemandeUnique:b.requestId});}
            catch{return json({error:"write_uncertain",requestId:b.requestId},502);}
            let mail="Incertain";
            try{
              const settings=await getComm(env,g);
              const graph=await fetch("https://graph.microsoft.com/v1.0/users/"+encodeURIComponent("Tezenas-immersion@tezenas.org")+"/sendMail",{method:"POST",headers:{Authorization:"Bearer "+g.token,"Content-Type":"application/json"},body:JSON.stringify({message:{...mailText(settings,"confirmation",{...candidate,IntituleFormation:cls.Intitule,Voie:cls.Voie,DateImmersion:slot.DateImmersion,ReservationID:id,FormationID:cls.Niveau}),toRecipients:[{emailAddress:{address:email}}],bccRecipients:staffCopies(settings,cls.Voie,email)},saveToSentItems:true})});
              mail=graph.status===202?"Accepte Graph":graph.status>=500?"Incertain":"Echec";
            }catch{}
            try{const saved=(await g.read("Reservations",["ReservationID","StatutMail"])).find(x=>x.ReservationID===id);if(saved)await g.patch("Reservations",saved,{StatutMail:mail});else mail="Incertain";}catch{mail="Incertain";}
            // Human approval is required; the public route never generates or sends a convention.
            return json({status:"ok",saved:true},201);
          }
        }
        return json({error:"full_or_closed"},409);
      }catch{return json({error:"operation_failed"},502);}
    }
    if(url.pathname==="/admin/cleanup-tests"){
      if(request.method==="OPTIONS")return new Response(null,{status:204,headers});
      if(request.method!=="POST")return json({error:"method_not_allowed"},405);
      const auth=await authorize(request);if(auth!==200)return json({error:"forbidden"},auth);
      try{
        const g=await businessGraph(env),rows=await g.read("Reservations",bookingFields);
        const tests=rows.filter(r=>/^TEST-V08-[a-f0-9-]{36}$/.test(r.ReservationID)&&["RECETTE-V08","RECETTE-CONCURRENCY"].includes(r.VersionAcceptation)||isRecipe(r)&&/^TEST-[a-f0-9-]{36}$/.test(r.ReservationID));
        const b=await request.json();if(b.confirm!==true)return json({status:"ok",count:tests.length});
        let removed=0,files=0;
        for(const row of tests){
          if(/^TEST-V08-[a-f0-9-]{36}$/.test(row.ReservationID)){
            for(const ext of ["docx","pdf"]){
              const p="https://graph.microsoft.com/v1.0/sites/"+encodeURIComponent(env.SP_SITE_ID)+"/drive/root:/Conventions/"+encodeURIComponent("RECETTE-"+row.ReservationID+"."+ext);
              const del=await fetch(p,{method:"DELETE",headers:{Authorization:"Bearer "+g.token}});
              if(del.ok)files++;else if(del.status!==404)throw Error("cleanup_file");
            }
          }
          await g.remove("Reservations",row);removed++;
        }
        return json({status:"ok",removed,files});
      }catch{return json({error:"cleanup_failed"},502);}
    }
    if(url.pathname === "/admin/reservations" || url.pathname === "/admin/reservation-change" || url.pathname === "/admin/booking-preview"){
      if(request.method==="OPTIONS")return new Response(null,{status:204,headers});
      const auth=await authorize(request);if(auth!==200)return json({error:auth===403?"forbidden":"unauthorized"},auth);
      try{
        const g=await businessGraph(env);
        if(url.pathname==="/admin/reservations"){
          if(request.method!=="GET")return json({error:"method_not_allowed"},405);
          const rows=await g.read("Reservations",bookingFields);
          return json({status:"ok",rows:rows.filter(r=>!isRecipe(r)).map(r=>({id:r.ReservationID,nom:r.Nom,prenom:r.Prenom,formation:r.IntituleFormation,classe:r.FormationID,date:r.DateImmersion,statut:reservationState(r),email:r.Email,convention:r.StatutConvention,mail:r.StatutMail,etag:r._etag,way:r.Voie,year:r.AnneeID,slot:r.DisponibiliteID,test:/^TEST-/.test(r.ReservationID)||String(r.VersionAcceptation||"").startsWith("RECETTE"),hasPdf:!!r.ConventionID})),recipeCount:rows.filter(isRecipe).length});
        }
        if(request.method!=="POST")return json({error:"method_not_allowed"},405);
        const raw=await request.text();if(raw.length>12000)return json({error:"invalid_input"},400);
        let b;try{b=JSON.parse(raw);}catch{return json({error:"invalid_input"},400);}
        if(!b||typeof b!=="object")return json({error:"invalid_input"},400);
        if(url.pathname==="/admin/reservation-change"){
          const rows=await g.read("Reservations",bookingFields);
          if(b.action==="approve"){
            let row=rows.find(r=>r.ReservationID===b.id&&r.VersionAcceptation==="V1.0"&&/^IMM-[a-f0-9-]{36}$/.test(r.ReservationID));
            if(!row)return json({error:"not_found"},404);
            if(cancelled(row))return json({error:"reservation_cancelled"},409);
            if(row._etag!==b.etag)return json({error:"conflict"},409);
            if(reservationState(row)==="Validee"&&row.StatutConvention==="PDF accepte Graph")return json({status:"ok",convention:row.StatutConvention});
            if(row.StatutConvention==="PDF envoi incertain")return json({error:"send_uncertain"},409);
            if(row.StatutMail!=="Accepte Graph")return json({error:"confirmation_not_accepted"},409);
            if(row.Statut!=="Validee")await g.patch("Reservations",row,{Statut:"Validee"});
            try{const convention=await recipeConventionPipeline(env,g,row.ReservationID);return json({status:"ok",validated:true,convention});}
            catch{return json({status:"ok",validated:true,convention:"Echec de generation ou traitement a verifier"});}
          }
          if(b.action==="cancel"){
            const row=rows.find(r=>r.ReservationID===b.id&&!isRecipe(r));if(!row)return json({error:"not_found"},404);
            if(cancelled(row))return json({status:"ok",already:true});
            if(row._etag!==b.etag)return json({error:"conflict"},409);
            await g.patch("Reservations",row,{Statut:"Annulee",PlaceUnique:"ANNULEE-"+row.ReservationID});
            return json({status:"ok"});
          }
          if(b.action==="cleanup-v06"){
            const tests=rows.filter(r=>isRecipe(r)&&r.FormationID==="RECETTE"&&r.Statut==="Test"&&/^TEST-[0-9a-f-]{36}$/.test(r.ReservationID)&&/^RECETTE-V06-[12]$/.test(r.PlaceUnique)&&/^test-[a-f0-9]{32}$/.test(r.DemandeUnique));
            let removed=0;for(const row of tests){await g.remove("Reservations",row);removed++;}
            return json({status:"ok",removed});
          }
          return json({error:"invalid_input"},400);
        }
        const candidate=validateCandidate(b.candidate);
        if(!candidate||typeof b.title!=="string"||!["Voie scolaire","Apprentissage"].includes(b.way)||typeof b.date!=="string"||!/^\d{4}-\d{2}-\d{2}$/.test(b.date))return json({error:"invalid_input"},400);
        if(b.date<=cutoff())return json({error:"deadline"},409);
        const [classes,slots,rows]=await Promise.all([g.read("Formations",classFields),g.read("Disponibilites",slotFields),g.read("Reservations",["DisponibiliteID","Statut"])]);
        const eligible=classes.filter(c=>c.Actif===true&&c.Voie===b.way&&c.Intitule===b.title);
        const choices=slots.filter(s=>s.Ouvert===true&&s.DateImmersion===b.date&&eligible.some(c=>c.FormationID===s.FormationID)&&Number.isInteger(s.Capacite)&&remaining(s,rows)>0).sort((a,b)=>remaining(b,rows)-remaining(a,rows)||String(a.FormationID).localeCompare(String(b.FormationID)));
        if(!choices.length)return json({error:"full_or_closed"},409);
        const slot=choices[0],cls=eligible.find(c=>c.FormationID===slot.FormationID);
        return json({status:"ok",preview:true,saved:false,classe:cls.Niveau,formation:cls.Intitule,date:slot.DateImmersion,remaining:remaining(slot,rows)});
      }catch(e){return json({error:e?.message==="conflict"?"conflict":"operation_failed"},e?.message==="conflict"?409:502);}
    }
    if(url.pathname === "/admin/rename-ctm"){
      if(request.method==="OPTIONS")return new Response(null,{status:204,headers});
      if(request.method!=="POST")return json({error:"method_not_allowed"},405);
      const auth=await authorize(request);if(auth!==200)return json({error:auth===403?"forbidden":"unauthorized"},auth);
      try{
        const g=await businessGraph(env),classes=await g.read("Formations",classFields);
        const codes=["GPME","NDRC","MCO","CG","PI"],targets=[];
        for(const code of codes){
          const matches=classes.filter(c=>c.FormationID==="ALT-"+code);
          if(matches.length!==1||matches[0].Voie!=="Apprentissage")return json({error:"ctm_class_missing_or_duplicate",code},409);
          targets.push({row:matches[0],label:"ALT - "+code});
        }
        let updated=0,unchanged=0;
        for(const {row,label} of targets){
          if(row.Niveau===label){unchanged++;continue;}
          await g.patch("Formations",row,{Title:label,Niveau:label});updated++;
        }
        return json({status:"ok",updated,unchanged});
      }catch(e){return json({error:e?.message==="conflict"?"conflict":"ctm_rename_failed"},e?.message==="conflict"?409:502);}
    }
    if(url.pathname === "/admin/import-ctm"){
      if(request.method==="OPTIONS")return new Response(null,{status:204,headers});
      if(request.method!=="POST")return json({error:"method_not_allowed"},405);
      const auth=await authorize(request);if(auth!==200)return json({error:auth===403?"forbidden":"unauthorized"},auth);
      try{
        const b=await request.json();
        if(!b||!Number.isInteger(b.capacity)||b.capacity<1||b.capacity>30||typeof b.code!=="string")return json({error:"invalid_input"},400);
        const seed=[["GPME","ALT - GPME","BTS GPME",["01-11","02-01","02-08","02-15","03-01","03-15","03-22"]],["NDRC","ALT - NDRC","BTS NDRC",["01-11","02-01","02-08","02-15","03-01","03-15","03-22"]],["MCO","ALT - MCO","BTS MCO",["01-12","01-26","02-02","02-09","02-16","03-09","03-16"]],["CG","ALT - CG","BTS Comptabilité et Gestion",["01-15","01-29","02-05","02-12","02-19","03-05","03-12","03-19"]],["PI","ALT - PI","BTS Professions immobilières",["01-15","01-29","02-05","02-12","02-19","03-05","03-12","03-19"]]];
        const entry=seed.find(x=>x[0]===b.code);if(!entry)return json({error:"invalid_input"},400);
        const [code,label,title,dates]=entry,id="ALT-"+code;
        const g=await businessGraph(env);
        const classes=await g.read("Formations",classFields),slots=await g.read("Disponibilites",slotFields);
        const existing=classes.filter(c=>c.FormationID===id);
        if(existing.length>1||existing.some(c=>c.Voie!=="Apprentissage"||c.Intitule!==title||![label,({"GPME":"1 GPME","NDRC":"2 NDRC (matin) / 1 NDRC (après-midi)","MCO":"1 MCO","CG":"1 CG","PI":"1 PI (matin) / 2 PI (après-midi)"})[code]].includes(c.Niveau))||classes.some(c=>c.FormationID!==id&&c.Voie==="Apprentissage"&&c.Intitule===title))return json({error:"duplicate_class"},409);
        if(!existing.length)await g.add("Formations",{Title:label,FormationID:id,Niveau:label,Intitule:title,Voie:"Apprentissage",Actif:true,Ordre:20+seed.indexOf(entry)});
        let created=0,skipped=0;
        for(const md of dates){
          const date="2027-"+md;
          const matches=slots.filter(x=>x.FormationID===id&&x.DateImmersion===date);
          if(matches.length>1)return json({error:"duplicate_slot",created,skipped},409);
          if(matches.length){skipped++;continue;}
          await g.add("Disponibilites",{Title:label+" "+date,DisponibiliteID:"2026-2027-"+id+"-"+date,FormationID:id,AnneeID:"2026-2027",DateImmersion:date,Capacite:b.capacity,Ouvert:true});
          created++;
        }
        return json({status:"ok",code,created,skipped});
      }catch{return json({error:"ctm_import_failed"},502);}
    }
    if(url.pathname === "/admin/change") {
      if(request.method==="OPTIONS")return new Response(null,{status:204,headers});
      if(request.method!=="POST")return json({error:"method_not_allowed"},405);
      const status=await authorize(request);if(status!==200)return json({error:status===403?"forbidden":"unauthorized"},status);
      try{
        const raw=await request.text();if(raw.length>12000)return json({error:"invalid_input"},400);
        let b;try{b=JSON.parse(raw);}catch{return json({error:"invalid_input"},400);}
        if(!b||typeof b!=="object")return json({error:"invalid_input"},400);
        const g=await businessGraph(env);
        const classes=await g.read("Formations",classFields);
        const cls=classes.find(c=>c.FormationID===b.id);
        if(b.action==="class-delete"){
          if(!cls)return json({error:"not_found"},404);
          if(b.etag!==cls._etag)return json({error:"conflict"},409);
          const slots=(await g.read("Disponibilites",slotFields)).filter(x=>x.FormationID===cls.FormationID);
          const ids=new Set(slots.map(x=>x.DisponibiliteID));
          const rows=(await g.read("Reservations",bookingFields)).filter(x=>x.FormationID===cls.FormationID||ids.has(x.DisponibiliteID));
          // Exact, explicitly authorized cleanup of the user's cancelled demonstration.
          const test=cls.FormationID==="a34af7d6-3fab-4567-8b3b-3cc867a4a387"&&cls.Intitule==="Test-Ludo"&&cls.Actif===false;
          const claims=object(request.headers.get("Authorization").slice(7).split(".")[1]);
          const tech=["e62eefed-b221-466c-be5f-d78e76d51390","ebd68564-347d-4166-958f-54a8237105a8","9b898e2c-8a06-4ed8-8aa2-2464061c7cad"].includes(claims.oid);
          if(rows.length&&!(test&&tech&&rows.every(x=>x.ReservationID==="IMM-b1d99c2c-fba5-4528-8d35-cdca50e92071"&&cancelled(x)&&x.FormationID===cls.FormationID)))return json({error:"class_has_reservations"},409);
          if(!cls.Actif){}else{await g.patch("Formations",cls,{Actif:false});}
          for(const row of rows){
            for(const ext of ["docx","pdf"]){
              const p="https://graph.microsoft.com/v1.0/sites/"+encodeURIComponent(env.SP_SITE_ID)+"/drive/root:/Conventions/"+encodeURIComponent(row.ReservationID+"."+ext);
              const del=await fetch(p,{method:"DELETE",headers:{Authorization:"Bearer "+g.token},redirect:"manual"});
              if(!del.ok&&del.status!==404)throw Error("cleanup_file");
            }
            await g.remove("Reservations",row);
          }
          for(const slot of slots)await g.remove("Disponibilites",slot);
          const current=(await g.read("Formations",classFields)).find(c=>c.FormationID===b.id);
          if(current)await g.remove("Formations",current);
          return json({status:"ok",removedSlots:slots.length,removedReservations:rows.length});
        }
        if(b.action==="class"){
          const valid=x=>typeof x==="string"&&x.trim().length>0&&x.trim().length<=150;
          if(!valid(b.label)||!valid(b.title)||!["Voie scolaire","Apprentissage"].includes(b.way)||typeof b.active!=="boolean")return json({error:"invalid_input"},400);
          const fields={Title:b.label.trim(),Niveau:b.label.trim(),Intitule:b.title.trim(),Voie:b.way,Actif:b.active};
          if(b.id){if(!cls)return json({error:"not_found"},404);if(classes.some(c=>c.FormationID!==b.id&&c.Voie===b.way&&c.Niveau.toLowerCase()===fields.Niveau.toLowerCase()))return json({error:"duplicate_class"},409);if(b.etag!==cls._etag)return json({error:"conflict"},409);if(b.way!==cls.Voie)return json({error:"way_immutable"},400);await g.patch("Formations",cls,fields);}
          else{if(classes.some(c=>c.Voie===b.way&&c.Niveau.toLowerCase()===fields.Niveau.toLowerCase()))return json({error:"duplicate_class"},409);await g.add("Formations",{...fields,FormationID:crypto.randomUUID(),Ordre:classes.length+1});}
          return json({status:"ok"});
        }
        if(b.action!=="day"||!cls||!Number.isInteger(b.capacity)||b.capacity<1||b.capacity>30||typeof b.open!=="boolean"||typeof b.date!=="string"||!/^\d{4}-\d{2}-\d{2}$/.test(b.date))return json({error:"invalid_input"},400);
        const date=new Date(b.date+"T12:00:00Z");if(!Number.isFinite(date.getTime())||date.toISOString().slice(0,10)!==b.date)return json({error:"invalid_input"},400);
        const today=new Intl.DateTimeFormat("en-CA",{timeZone:"Europe/Paris",year:"numeric",month:"2-digit",day:"2-digit"}).format(new Date());
        if(b.date<today)return json({error:"past_date"},400);
        const y=date.getUTCFullYear()-(date.getUTCMonth()<8?1:0),year=y+"-"+(y+1);
        const slots=await g.read("Disponibilites",slotFields);
        const matches=slots.filter(s=>s.FormationID===b.id&&s.DateImmersion===b.date);
        if(matches.length>1)return json({error:"duplicate_slot"},409);
        const slot=matches[0];
        if(slot){
          if(b.etag!==slot._etag)return json({error:"conflict"},409);
          const reservations=await g.read("Reservations",["DisponibiliteID","Statut"]);
          const count=reservations.filter(r=>r.DisponibiliteID===slot.DisponibiliteID&&!["annule","annulee","annulé","annulée","cancelled"].includes(String(r.Statut||"").toLowerCase())).length;
          if(b.capacity<count)return json({error:"capacity_below_bookings"},409);
          await g.patch("Disponibilites",slot,{Capacite:b.capacity,Ouvert:b.open});
        }else{
          if(!b.open||b.etag)return json({error:"conflict"},409);
          await g.add("Disponibilites",{Title:cls.Niveau+" "+b.date,DisponibiliteID:year+"-"+b.id+"-"+b.date,FormationID:b.id,AnneeID:year,DateImmersion:b.date,Capacite:b.capacity,Ouvert:true});
        }
        return json({status:"ok"});
      }catch(e){return json({error:e?.message==="conflict"?"conflict":"save_failed"},e?.message==="conflict"?409:502);}
    }
    if(url.pathname === "/admin/planning") {
      if(request.method==="OPTIONS")return new Response(null,{status:204,headers});
      if(request.method!=="GET")return json({error:"method_not_allowed"},405);
      const status=await authorize(request);if(status!==200)return json({error:status===403?"forbidden":"unauthorized"},status);
      try{const g=await businessGraph(env);const [classes,slots]=await Promise.all([g.read("Formations",classFields),g.read("Disponibilites",slotFields)]);return json({status:"ok",classes,slots,reservations:false});}catch{return json({error:"planning_unavailable"},502);}
    }
    if(url.pathname === "/admin/session") {
      if(request.method==="OPTIONS")return new Response(null,{status:204,headers});
      if(request.method!=="GET")return json({error:"method_not_allowed"},405);
      const status=await authorize(request);
      if(status!==200)return json({error:status===403?"forbidden":"unauthorized"},status);
      return json({status:"ok",role:"Immersions.Admin",mode:"auth-test"});
    }
    if(url.pathname === "/diagnostic/graph") {
      if(request.method !== "POST") return json({error:"method_not_allowed"},405);
      const supplied=request.headers.get("X-Diagnostic-Key") || "";
      if(!env.DIAGNOSTIC_KEY || supplied.length !== env.DIAGNOSTIC_KEY.length || !crypto.subtle.timingSafeEqual(new TextEncoder().encode(supplied),new TextEncoder().encode(env.DIAGNOSTIC_KEY))) return json({error:"unauthorized"},401);
      let step="configuration";
      try {
        if(!env.MS_TENANT_ID || !env.MS_CLIENT_ID || !env.MS_CLIENT_SECRET || !env.SP_SITE_ID) return json({status:"error",step},503);
        step="entra";
        const tokenResponse=await fetch("https://login.microsoftonline.com/"+encodeURIComponent(env.MS_TENANT_ID)+"/oauth2/v2.0/token",{method:"POST",body:new URLSearchParams({client_id:env.MS_CLIENT_ID,client_secret:env.MS_CLIENT_SECRET,scope:"https://graph.microsoft.com/.default",grant_type:"client_credentials"})});
        if(!tokenResponse.ok) return json({status:"error",step,http:tokenResponse.status},502);
        const token=await tokenResponse.json();
        if(!token.access_token) return json({status:"error",step},502);
        const graph="https://graph.microsoft.com/v1.0/sites/"+encodeURIComponent(env.SP_SITE_ID);
        const options={headers:{Authorization:"Bearer "+token.access_token}};
        step="sharepoint";
        const site=await fetch(graph+"?$select=id",options);
        if(!site.ok) return json({status:"error",step,http:site.status},502);
        await site.json();
        step="lists";
        const lists=await fetch(graph+"/lists?$select=id&$top=1",options);
        if(!lists.ok) return json({status:"error",step,http:lists.status},502);
        await lists.json();
        if(url.searchParams.has("importClass")) {
          const code=url.searchParams.get("importClass");
          const entry=CLASS_SEED.find(c=>c[0]===code);if(!entry)return json({error:"unknown_class"},400);
          const [id,label,title,dates]=entry;const classId="INITIAL-"+id;
          const g=await businessGraph(env);
          const [classes,slots]=await Promise.all([g.read("Formations",["FormationID"]),g.read("Disponibilites",["DisponibiliteID"])]);
          let created=0,existing=0;
          if(!classes.some(c=>c.FormationID===classId))await g.add("Formations",{Title:label,FormationID:classId,Intitule:title,Voie:"Voie scolaire",Niveau:label,Actif:true,Ordre:CLASS_SEED.indexOf(entry)+1});
          const limit=cutoff();
          for(const date of dates.split(" ").filter(d=>d>limit)){
            const slotId="2026-2027-"+classId+"-"+date;
            if(slots.some(s=>s.DisponibiliteID===slotId)){existing++;continue;}
            await g.add("Disponibilites",{Title:label+" "+date,DisponibiliteID:slotId,FormationID:classId,AnneeID:"2026-2027",DateImmersion:date,Capacite:2,Ouvert:true});created++;
          }
          return json({status:"ok",classe:label,created,existing,reservations:false});
        }
        if(url.searchParams.get("init") === "1") {
          // Explicit, protected bootstrap. Run once, without concurrent calls.
          const ids={Parametres:"f3201118-d480-419d-8536-46fbaaac7577",AnneesScolaires:"12005aa7-5c1c-4d57-9b45-da37876baf46"};
          const now=new Date();
          const parts=new Intl.DateTimeFormat("fr-FR",{timeZone:"Europe/Paris",year:"numeric",month:"numeric"}).formatToParts(now);
          const year=Number(parts.find(p=>p.type==="year").value)-(Number(parts.find(p=>p.type==="month").value)<9?1:0);
          const yearId=year+"-"+(year+1);
          const seeds=[
            ["Parametres","Cle",[
              {Title:"TitreAccueil",Cle:"TitreAccueil",Valeur:"Découvrez votre future formation",Description:"Titre public provisoire"},
              {Title:"TexteAccueil",Cle:"TexteAccueil",Valeur:"Découvrez nos formations lors d'une journée d'immersion.",Description:"Présentation provisoire"},
              {Title:"CapaciteDefaut",Cle:"CapaciteDefaut",Valeur:"2",Description:"Places par journée et formation (hypothèse à confirmer)"},
              {Title:"DelaiMinimumJours",Cle:"DelaiMinimumJours",Valeur:"7",Description:"Délai minimum de réservation"},
              {Title:"ReservationsActives",Cle:"ReservationsActives",Valeur:"false",Description:"Réservations réelles désactivées"},
              {Title:"AnneeAutomatique",Cle:"AnneeAutomatique",Valeur:"true",Description:"Basculement au 1er septembre"}
            ]],
            ["AnneesScolaires","AnneeID",[{Title:yearId,AnneeID:yearId,DateDebut:year+"-09-01",DateFin:(year+1)+"-08-31",Actif:true}]]
          ];
          const results=[];
          for(const [name,key,rows] of seeds){
            const base=graph+"/lists/"+ids[name]+"/items";
            step="init_read_"+name;
            let next=base+"?$expand=fields($select="+key+")&$top=100";
            const keys=new Set();
            while(next){
              if(new URL(next).origin!=="https://graph.microsoft.com")throw Error("invalid pagination");
              const response=await fetch(next,options);
              if(!response.ok)return json({status:"error",step,http:response.status,results},502);
              const data=await response.json();
              for(const item of data.value||[])keys.add(item.fields?.[key]);
              next=data["@odata.nextLink"];
            }
            const result={list:name,created:0,existing:0};results.push(result);
            for(const fields of rows){
              if(keys.has(fields[key])){result.existing++;continue;}
              step="init_write_"+name;
              const response=await fetch(base,{method:"POST",headers:{...options.headers,"Content-Type":"application/json"},body:JSON.stringify({fields})});
              if(!response.ok)return json({status:"error",step,http:response.status,results},502);
              await response.json();keys.add(fields[key]);result.created++;
            }
          }
          return json({status:"ok",results,reservations:false});
        }
        if(url.searchParams.get("schema") === "1") {
          const expected={Parametres:["Cle","Valeur","Description"],AnneesScolaires:["AnneeID","DateDebut","DateFin","Actif"],Formations:["FormationID","Intitule","Voie","Niveau","Description","Actif","Ordre"],Disponibilites:["DisponibiliteID","FormationID","AnneeID","DateImmersion","HeureDebut","HeureFin","Capacite","Ouvert"],Reservations:["ReservationID","DisponibiliteID","FormationID","AnneeID","IntituleFormation","Voie","DateImmersion","Nom","Prenom","Email","Telephone","Etablissement","Statut","ConventionID","StatutConvention","StatutMail","DateReservation"],JournalActivite:["Action","Auteur","Cible","DateAction","Resultat"]};
          const found={};
          let next=graph+"/lists?$select=id,displayName&$top=100";
          while(next) {
            step="schema_discovery";
            const page=await fetch(next,options);
            if(!page.ok) return json({status:"error",step,http:page.status},502);
            const data=await page.json();
            for(const list of data.value||[]) if(Object.hasOwn(expected,list.displayName)) found[list.displayName]=list.id;
            next=data["@odata.nextLink"];
            if(next && new URL(next).origin!=="https://graph.microsoft.com") throw Error("invalid pagination");
          }
          const results=await Promise.all(Object.entries(expected).map(async ([name,fields])=>{
            if(!found[name])return {name,ok:false,missing:fields};
            const names=new Set();
            let next=graph+"/lists/"+encodeURIComponent(found[name])+"/columns?$select=name&$top=100";
            while(next){
              const page=await fetch(next,options);
              if(!page.ok)return {name,ok:false,http:page.status};
              const data=await page.json();
              for(const col of data.value||[])names.add(col.name);
              next=data["@odata.nextLink"];
              if(next && new URL(next).origin!=="https://graph.microsoft.com")throw Error("invalid pagination");
            }
            const missing=fields.filter(f=>!names.has(f));
            return {name,ok:missing.length===0,expected:fields.length,missing};
          }));
          return json({status:results.every(r=>r.ok)?"ok":"error",schema:results},results.every(r=>r.ok)?200:502);
        }
        if(url.searchParams.get("write") !== "1") return json({status:"ok",entra:true,sharepoint:true,lists:true,write_test:false});
        step="write";
        const name="diagnostic-"+crypto.randomUUID()+".txt";
        const drive=graph+"/drive";
        const file=await fetch(drive+"/root:/Modeles/"+name+":/content",{method:"PUT",headers:{...options.headers,"Content-Type":"text/plain"},body:"Test technique temporaire, sans donnees personnelles."});
        if(!file.ok) return json({status:"error",step,http:file.status},502);
        const item=await file.json();
        if(!item.id) return json({status:"error",step:"cleanup",write_test:true},502);
        step="cleanup";
        const deleted=await fetch(drive+"/items/"+encodeURIComponent(item.id),{method:"DELETE",headers:options.headers});
        if(!deleted.ok) return json({status:"error",step,http:deleted.status,write_test:true,cleanup:false},502);
        return json({status:"ok",entra:true,sharepoint:true,lists:true,write_test:true,cleanup:true});
      } catch {return json({status:"error",step},502);}
    }
    if(request.method === "OPTIONS") return new Response(null,{status:204,headers});
    if(request.method !== "GET") return json({error:"method_not_allowed"},405);
    if(url.pathname === "/" || url.pathname === "/health") return json({service:"tezenas-immersions-api",version:"1.2.1",status:"ok",mode:PRIVACY_REVIEW_LOCK?"review":"production-ready",reservations:publicOpen(env)});
    return json({error:"not_found"},404);
  }
};

export class MutationGate {
  constructor(state,env){this.env=env;this.tail=Promise.resolve();}
  async fetch(request){
    const job=this.tail.then(()=>handler.fetch(request,this.env));
    this.tail=job.then(()=>{},()=>{});
    return job;
  }
}
export default {
  async fetch(request,env){
    const url=new URL(request.url);
    const write=request.method==="POST"&&["/admin/change","/admin/reservation-change","/public/booking","/admin/convention-generate","/admin/convention-retry","/admin/import-ctm","/admin/rename-ctm","/admin/communication","/admin/cleanup-tests","/admin/mail-preview"].includes(url.pathname);
    if(request.method==="POST"&&url.pathname==="/diagnostic/graph"&&(url.searchParams.has("importClass")||url.searchParams.has("init")))return new Response(JSON.stringify({error:"bootstrap_disabled"}),{status:403,headers:{"Content-Type":"application/json"}});
    if(write){
      if(!env.MUTATION_GATE)return new Response(JSON.stringify({error:"mutation_gate_unavailable"}),{status:503,headers:{"Content-Type":"application/json","Access-Control-Allow-Origin":"https://tezenas-immersion.github.io"}});
      return env.MUTATION_GATE.get(env.MUTATION_GATE.idFromName("immersions-global")).fetch(request);
    }
    return handler.fetch(request,env);
  }
};
