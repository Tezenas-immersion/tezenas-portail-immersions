"use strict";
const $=id=>document.getElementById(id), node=(tag,text)=>{const e=document.createElement(tag);e.textContent=text;return e;}, button=(text,fn)=>{const b=node("button",text);b.type="button";b.onclick=fn;return b;};
const today=new Date(),year=today.getMonth()>=8?today.getFullYear():today.getFullYear()-1;
$("year").textContent="Année scolaire "+year+"–"+(year+1);
let bookingOpen=false,siteKey=null,widget=null,challengeToken="",pending=null,submitting=false,completed=false,challengeTimer=null;
let classes=[],slots=[],way="",course="",view=new Date(today.getFullYear(),today.getMonth(),1),selected="",loaded=false;
const alternate=["BTS Comptabilité et Gestion","BTS Professions immobilières","BTS NDRC","BTS MCO","BTS GPME"];
const iso=(y,m,d)=>[y,String(m+1).padStart(2,"0"),String(d).padStart(2,"0")].join("-");
const fmt=new Intl.DateTimeFormat("fr-FR",{weekday:"long",day:"numeric",month:"long",year:"numeric",timeZone:"UTC"});
function render(){
 const address=way==="Apprentissage"?"Campus Alternance — Centre Tezenas Du Montcel Formation — 31 boulevard Alfred de Musset, Saint-Étienne · 04 77 79 14 08":"Campus Initial — 5 rue Lamartine, 42000 Saint-Étienne · 04 77 92 36 27";
 $("campusAddress").textContent=address;$("campusAddress").hidden=!way;
 $("ways").replaceChildren(...["Voie scolaire","Apprentissage"].map(w=>{const b=button(w==="Voie scolaire"?"Campus Initial — Voie scolaire":"Campus Alternance — Apprentissage",()=>{way=w;course="";selected="";render();});b.classList.toggle("active",way===w);return b;}));
 $("coursesPanel").hidden=!way;
 const names=[...new Set(classes.filter(c=>c.way===way).map(c=>c.title))];
 $("courses").replaceChildren(...names.map(n=>{const b=button(n,()=>{course=n;selected="";const first=slots.filter(s=>classes.some(c=>c.id===s.classId&&c.title===n&&c.way===way)).map(s=>s.date).sort()[0];if(first){const [y,m]=first.split("-").map(Number);view=new Date(y,m-1,1);}render();});b.classList.toggle("active",n===course);return b;}));
 $("courseInfo").textContent=way&&loaded&&!names.length?"Aucune formation publiée pour le moment.":"";
 $("calendarPanel").hidden=!course;
 $("month").textContent=view.toLocaleDateString("fr-FR",{month:"long",year:"numeric"});
 const ids=new Set(classes.filter(c=>c.title===course&&c.way===way).map(c=>c.id)),cells=["Lun","Mar","Mer","Jeu","Ven","Sam","Dim"].map(x=>node("small",x));
 for(let i=0;i<(view.getDay()+6)%7;i++)cells.push(node("span",""));
 for(let d=1;d<=new Date(view.getFullYear(),view.getMonth()+1,0).getDate();d++){
  const date=iso(view.getFullYear(),view.getMonth(),d),daySlots=slots.filter(s=>ids.has(s.classId)&&s.date===date),capacity=daySlots.reduce((a,s)=>a+s.remaining,0);
  const b=button(String(d),()=>{selected=date;render();});b.disabled=capacity===0;
  if(capacity){b.classList.add("open");b.append(node("small",capacity+(capacity===1?" place libre":" places libres")));b.title=fmt.format(new Date(date+"T12:00:00Z"))+" — "+capacity+(capacity===1?" place restante":" places restantes");}
  if(daySlots.length&&!capacity)b.append(node("small","Complet"));if(selected===date)b.classList.add("active");cells.push(b);
 }
 $("calendar").replaceChildren(...cells);
 $("selection").textContent=selected?course+" — "+fmt.format(new Date(selected+"T12:00:00Z"))+(bookingOpen?"":" — Les inscriptions ne sont pas encore ouvertes."):"";
 const formPanel=$("formPanel");
 if(formPanel){
   formPanel.hidden=completed||!selected||!slots.some(s=>ids.has(s.classId)&&s.date===selected&&s.remaining>0);
   $("bookingSummary").textContent=formPanel.hidden?"":course+" — "+fmt.format(new Date(selected+"T12:00:00Z"))+" — journée entière, horaires communiqués ultérieurement. Lieu : "+address;
   if(!submitting&&!pending&&!completed)$("preview").textContent="";
   if(!formPanel.hidden&&bookingOpen)setupChallenge();
 }
}
$("prev").onclick=()=>{view.setMonth(view.getMonth()-1);selected="";render();};
$("next").onclick=()=>{view.setMonth(view.getMonth()+1);selected="";render();};
render();
async function refreshPlanning(){try{const r=await fetch("https://tezenas-immersions-api.tezenas-immersion.workers.dev/public/planning",{cache:"no-store"});if(!r.ok)throw Error();const d=await r.json();if(!Array.isArray(d.classes)||!Array.isArray(d.slots))throw Error();bookingOpen=d.reservations===true&&typeof d.siteKey==="string"&&!!d.siteKey;siteKey=d.siteKey;$("openingNotice").hidden=bookingOpen;$("reviewNotice").hidden=bookingOpen;$("submitBooking").textContent=bookingOpen?"Confirmer mon inscription":"Tester le formulaire sans envoi";$("submitBooking").disabled=bookingOpen&&!challengeToken;classes=d.classes.sort((a,b)=>a.order-b.order);slots=d.slots;loaded=true;$("status").textContent="";render();}catch{$("status").textContent="Le planning est momentanément indisponible. Veuillez réessayer ultérieurement.";}}
refreshPlanning();

const form=$("bookingForm");
if(form){
 const terminale=$("terminale"), birth=$("birth");
 birth.max=iso(today.getFullYear(),today.getMonth(),today.getDate());
 function sync(){
   $("specialiteLabel").textContent=terminale.value==="Technologique"?"Série et option du bac":terminale.value==="Professionnelle"?"Spécialité professionnelle":"Spécialité(s) du bac";
   $("preview").textContent="";
 }
 terminale.addEventListener("change",sync);
 birth.addEventListener("change",()=>{
   const d=birth.value;
   if(!d)return;
   const [y,m,day]=d.split("-").map(Number);
   const age=today.getFullYear()-y-((today.getMonth()+1<m||(today.getMonth()+1===m&&today.getDate()<day))?1:0);
   $("emailLabel").textContent=age<18?"Adresse mail des parents (élève mineur)":"Adresse mail de l’élève";
 });
 form.addEventListener("input",()=>{$("preview").textContent="";});
 form.addEventListener("submit",async e=>{
   e.preventDefault();
   if(submitting||completed||!selected||$("formPanel").hidden||!form.reportValidity())return;
   if(!bookingOpen){$("preview").textContent="Test local réussi : aucune inscription enregistrée, aucun mail envoyé. Utilisez uniquement des données fictives.";return;}
   if(!challengeToken)return;
   const data=Object.fromEntries(new FormData(form));
   if(Object.entries(data).some(([k,v])=>k!=="Acceptation"&&!String(v).trim())){
     $("preview").textContent="Veuillez compléter tous les champs obligatoires.";return;
   }
   delete data["cf-turnstile-response"];
   data.Acceptation=data.Acceptation==="true";
   data.PrivacyConsent=data.PrivacyConsent==="true";
   const body={title:course,way,date:selected,candidate:data};
   const key=JSON.stringify(body);
   if(pending&&pending.key!==key){$("preview").textContent="Une demande est en attente. Conservez les mêmes informations pour vérifier son résultat.";return;}
   if(!pending)pending={key,requestId:"imm-"+crypto.randomUUID().replaceAll("-","")};
   submitting=true;$("submitBooking").disabled=true;$("formFields").disabled=true;
   $("preview").textContent="Enregistrement de votre inscription…";
   try{
     const res=await fetch("https://tezenas-immersions-api.tezenas-immersion.workers.dev/public/booking",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({...body,requestId:pending.requestId,turnstileToken:challengeToken})});
     const result=await res.json();
     if(res.ok&&result.saved){
       completed=true;pending=null;form.reset();
       $("formPanel").hidden=true;
       $("successPanel").hidden=false;
       await refreshPlanning();
       $("successPanel").scrollIntoView({block:"start"});
       return;
     }
     if([400,409,429].includes(res.status))pending=null;
     $("preview").textContent=({full_or_closed:"Cette journée est complète ou fermée.",deadline:"Le délai d’inscription est dépassé.",duplicate_booking:"Une inscription existe déjà pour ce candidat à cette date.",rate_limit:"Limite de demandes atteinte.",verification_failed:"Vérification expirée. Réessayez.",registration_closed:"Les inscriptions sont fermées."}[result.error]||"Impossible de confirmer le résultat. Réessayez avec les mêmes informations.");
   }catch{$("preview").textContent="Résultat incertain. Réessayez avec les mêmes informations.";}
   finally{submitting=false;if(!completed){$("formFields").disabled=false;challengeToken="";$("submitBooking").disabled=true;if(widget!==null)window.turnstile.reset(widget);}}

 });
 $("formFields").disabled=false;
}

(async()=>{try{const r=await fetch("https://tezenas-immersions-api.tezenas-immersion.workers.dev/public/communication",{cache:"no-store"});if(!r.ok)return;const d=await r.json();if(typeof d.welcome==="string"&&d.welcome.trim()){$("welcomeText").textContent=d.welcome;$("welcomePanel").hidden=false;}}catch{}})();

function setupChallenge(){
 if(widget!==null||!bookingOpen||!siteKey)return;
 if(!window.turnstile){if(challengeTimer===null)challengeTimer=setTimeout(()=>{challengeTimer=null;if(!$("formPanel").hidden)setupChallenge();},500);return;}
 widget=window.turnstile.render("#challenge",{sitekey:siteKey,action:"immersion_booking","response-field":false,callback:t=>{challengeToken=t;$("submitBooking").disabled=submitting||completed;},"expired-callback":()=>{challengeToken="";$("submitBooking").disabled=true;},"error-callback":()=>{challengeToken="";$("submitBooking").disabled=true;$("preview").textContent="La vérification anti-robot est indisponible. Réessayez.";}});
}
