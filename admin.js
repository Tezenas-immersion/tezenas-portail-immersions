import {xlsx,zip,saveFile} from "./exports.js?v=0120";
"use strict";
const tenant="a7f315c0-79f6-4c05-92b6-c9396003e258", client="1cbae7de-d9fc-4659-a7da-c0623c96e789", scope="api://281e44b3-c333-4048-96e8-9765b2e6e30f/access_as_user", redirect="https://tezenas-immersion.github.io/tezenas-portail-immersions/admin.html", authority="https://login.microsoftonline.com/"+tenant+"/oauth2/v2.0", api="https://tezenas-immersions-api.tezenas-immersion.workers.dev/admin/session";
const $=id=>document.getElementById(id), status=t=>{$("status").textContent=t;}, b64=bytes=>btoa(String.fromCharCode(...bytes)).replace(/=/g,"").replace(/\+/g,"-").replace(/\//g,"_"), random=()=>b64(crypto.getRandomValues(new Uint8Array(32)));
const storage="gtm.pkce.v1";
function reset(){sessionStorage.removeItem(storage);$("dashboard").hidden=true;$("logout").hidden=true;$("login").hidden=false;$("login").disabled=false;}
$("login").onclick=async()=>{
  $("login").disabled=true;
  try{
    const verifier=random(), state=random(), challenge=b64(new Uint8Array(await crypto.subtle.digest("SHA-256",new TextEncoder().encode(verifier))));
    sessionStorage.setItem(storage,JSON.stringify({verifier,state,created:Date.now()}));
    location.assign(authority+"/authorize?"+new URLSearchParams({client_id:client,response_type:"code",redirect_uri:redirect,response_mode:"query",scope,state,code_challenge:challenge,code_challenge_method:"S256",prompt:"select_account"}));
  }catch{reset();status("Impossible de démarrer la connexion.");}
};
$("logout").onclick=()=>{reset();location.assign(authority+"/logout?"+new URLSearchParams({post_logout_redirect_uri:redirect}));};
(async()=>{
  const params=new URLSearchParams(location.search);
  if(!params.has("code")&&!params.has("error"))return;
  history.replaceState(null,"",location.pathname);
  $("login").disabled=true;
  try{
    const raw=sessionStorage.getItem(storage);sessionStorage.removeItem(storage);
    if(!raw)throw Error("state");
    const pending=JSON.parse(raw);
    if(params.get("state")!==pending.state||Date.now()-pending.created>900000)throw Error("state");
    if(params.has("error")){reset();status("Connexion Microsoft refusée ou annulée ("+(params.get("error")||"erreur")+").");return;}
    status("Vérification de votre identité et de vos droits…");
    const response=await fetch(authority+"/token",{method:"POST",body:new URLSearchParams({client_id:client,grant_type:"authorization_code",code:params.get("code"),redirect_uri:redirect,code_verifier:pending.verifier,scope})});
    if(!response.ok){reset();status("Microsoft n'a pas délivré de jeton ("+response.status+"). Vérifiez le consentement et l'affectation.");return;}
    const data=await response.json();
    if(typeof data.access_token!=="string")throw Error("token");
    const result=await fetch(api,{headers:{Authorization:"Bearer "+data.access_token},cache:"no-store"});
    if(!result.ok){reset();status(result.status===403?"Accès refusé : rôle Administrateur Immersions absent.":result.status===401?"Accès refusé : jeton non valide pour cette API.":"Service indisponible ("+result.status+").");$("logout").hidden=false;return;}
    const verified=await result.json();
    if(verified.status!=="ok"||verified.role!=="Immersions.Admin")throw Error("unexpected response");
    $("dashboard").hidden=false;$("login").hidden=true;$("logout").hidden=false;status("Authentification Microsoft 365 réussie. Rôle Immersions.Admin confirmé côté serveur.");
    await showPlanning(data.access_token);
  }catch{reset();status("La connexion n'a pas pu être validée. Relancez la connexion.");}
})();


async function showPlanning(token){
 const panel=$("dashboard");panel.replaceChildren();
 const el=(tag,t="")=>{const n=document.createElement(tag);n.textContent=t;return n;};
 const btn=(t,fn)=>{const b=el("button",t);b.type="button";b.onclick=fn;return b;};
 const field=(label,input)=>{const l=el("label",label);l.append(input);return l;};
 const inp=(type,value)=>{const n=el("input");n.type=type;n.value=value;return n;};
 const select=el("select"), month=el("h3"), content=el("div"), editor=el("div"), feedback=el("p"), summary=el("p"), nav=el("div");
 const now=new Date();let view=new Date(now.getFullYear(),now.getMonth(),1), data={classes:[],slots:[]}, mode="overview", busy=false;
 const iso=(d)=>[d.getFullYear(),String(d.getMonth()+1).padStart(2,"0"),String(d.getDate()).padStart(2,"0")].join("-");
 const pretty=d=>new Date(d+"T12:00:00Z").toLocaleDateString("fr-FR",{weekday:"long",day:"numeric",month:"long",year:"numeric",timeZone:"UTC"});
 const endpoint=api.replace("/admin/session","");
 async function call(path,body){
   const response=await fetch(endpoint+path,{method:body?"POST":"GET",headers:{Authorization:"Bearer "+token,...(body?{"Content-Type":"application/json"}:{})},...(body?{body:JSON.stringify(body)}:{}),cache:"no-store"});
   const d=await response.json();if(!response.ok)throw Error(response.status===401||response.status===403?"Session expirée ou accès refusé : reconnectez-vous.":({conflict:"Une modification concurrente a été détectée. Actualisez le calendrier.",capacity_below_bookings:"Capacité inférieure au nombre d’inscrits.",confirmation_not_accepted:"Le mail de confirmation n’a pas été accepté. Vérifiez la messagerie.",send_uncertain:"Envoi incertain : vérifiez la messagerie avant toute relance.",past_date:"Impossible de modifier une date passée.",duplicate_class:"Cette classe existe déjà.",class_has_reservations:"Suppression refusée : des réservations existent pour cette classe. Désactivez-la pour préserver les dossiers.",duplicate_slot:"Doublon détecté dans le planning."}[d.error]||"Erreur d’enregistrement ou de lecture : "+response.status));return d;
 }
 async function load(){
   const old=select.value;data=await call("/admin/planning");
   if(!Array.isArray(data.classes)||!Array.isArray(data.slots))throw Error("Planning invalide.");
   data.classes.sort((a,b)=>a.Ordre-b.Ordre);
   select.replaceChildren(...data.classes.map(c=>{const o=el("option",c.Niveau+" — "+c.Intitule+" · "+c.Voie+(c.Actif?"":" (inactive)"));o.value=c.FormationID;return o;}));
   if(data.classes.some(c=>c.FormationID===old))select.value=old;
   summary.textContent=data.classes.length+" classes · "+data.slots.length+" journées enregistrées · "+data.slots.filter(s=>s.Ouvert).reduce((n,s)=>n+Number(s.Capacite),0)+" places prévues";
 }
 async function save(bodies){
   if(busy)return;busy=true;panel.setAttribute("aria-busy","true");feedback.textContent="Enregistrement…";let done=0;
   try{for(const b of bodies){await call("/admin/change",b);done++;}feedback.textContent=done+" modification(s) enregistrée(s) dans SharePoint.";}
   catch(e){feedback.textContent=done+" modification(s) enregistrée(s). "+e.message;}
   finally{try{await load();render();}catch(e){feedback.textContent+=" "+e.message;}busy=false;panel.removeAttribute("aria-busy");}
 }
 function editDay(id,date){
   if(busy)return;mode="calendar";select.value=id;render();
   const s=data.slots.find(x=>x.FormationID===id&&x.DateImmersion===date), cap=inp("number",s?.Capacite??2), open=inp("checkbox","");cap.min=1;cap.max=30;open.checked=s?s.Ouvert:true;
   editor.replaceChildren(el("h3",pretty(date)),field("Capacité prévue",cap),field("Journée ouverte",open),btn("Enregistrer",()=>save([{action:"day",id,date,capacity:Number(cap.value),open:open.checked,etag:s?._etag}])));editor.scrollIntoView({block:"nearest"});
 }
 async function deleteClass(c){
   if(busy||!confirm("Supprimer définitivement la classe "+c.Niveau+" et ses créneaux ? Les classes ayant des inscriptions sont protégées, sauf la recette Test-Ludo autorisée."))return;
   busy=true;feedback.textContent="Suppression en cours…";
   try{const d=await call("/admin/change",{action:"class-delete",id:c.FormationID,etag:c._etag});await load();render();feedback.textContent="Classe supprimée, "+d.removedSlots+" créneau(x) et "+d.removedReservations+" inscription(s) de recette retirés.";}
   catch(e){feedback.textContent=e.message;alert(e.message);try{await load();render();}catch{}}
   finally{busy=false;}
 }
 function classEdit(c){
   if(busy)return;
   const label=inp("text",c?.Niveau||""), title=inp("text",c?.Intitule||""), way=el("select"), active=inp("checkbox","");active.checked=c?c.Actif:true;
   for(const w of ["Voie scolaire","Apprentissage"]){const o=el("option",w);o.value=w;way.append(o);}if(c){way.value=c.Voie;way.disabled=true;}
   editor.replaceChildren(el("h3",c?"Modifier la classe":"Nouvelle classe"),field("Nom de classe",label),field("Intitulé public du BTS",title),field("Voie",way),field("Classe active",active),btn("Enregistrer la classe",()=>save([{action:"class",id:c?.FormationID,etag:c?._etag,label:label.value,title:title.value,way:way.value,active:active.checked}])));
   editor.append(btn("Fermer",()=>editor.replaceChildren()));
   if(c)editor.append(btn("Supprimer la classe",()=>deleteClass(c)));
   editor.scrollIntoView({block:"start"});label.focus();

 }
 function render(){
   content.replaceChildren();editor.replaceChildren();month.textContent=view.toLocaleDateString("fr-FR",{month:"long",year:"numeric"});
   select.hidden=mode!=="calendar";nav.hidden=mode==="classes"||mode==="reservations"||mode==="overview"||mode==="communication";
   const id=select.value, days=new Date(view.getFullYear(),view.getMonth()+1,0).getDate(), dateAt=d=>iso(new Date(view.getFullYear(),view.getMonth(),d));
   if(mode==="communication"){
     const area=el("div","Chargement des réglages…");content.append(area);
     call("/admin/communication").then(d=>{
       if(!area.isConnected)return;area.replaceChildren();let revision=d.revision;
       const fields={},specs=[["welcome","Texte libre affiché sous le visuel",4000,5],["confirmationSubject","Objet du mail de confirmation",180,0],["confirmationBody","Contenu du mail de confirmation",4000,9],["conventionSubject","Objet du mail de transmission de la convention",180,0],["conventionBody","Contenu du mail de transmission de la convention",4000,9],["copiesBTS","Destinataires en copie — BTS voie scolaire",4000,3],["copiesCTM","Destinataires en copie — CTM alternance",4000,3]];
       const preview=el("div"),status=el("p");status.setAttribute("role","status");preview.className="comm-preview";
       area.append(el("h3","Communication du portail"),el("p","Les textes sont communs aux deux campus. Ils sont enregistrés dans SharePoint. Le mail de convention est adressé au candidat ou au parent (adresse du formulaire), uniquement après validation humaine de la réservation et génération du PDF."));
       let activeBody=null;
       const vars=el("div");vars.className="toolbar";
       for(const k of ["prenom","nom","formation","campus","date","reference","classe","adresse","telephone"]){const b=btn("{{"+k+"}}",()=>{const n=activeBody||fields.confirmationBody;if(!n)return;n.setRangeText("{{"+k+"}}",n.selectionStart??n.value.length,n.selectionEnd??n.value.length,"end");n.focus();showPreview();});vars.append(b);}
       const sample={adresse:"5 rue Lamartine, 42000 Saint-Étienne",telephone:"04 77 92 36 27",prenom:"Camille",nom:"MARTIN",formation:"BTS Tourisme",campus:"Campus Initial",date:"18/12/2026",reference:"IMM-EXEMPLE",classe:"TOA 1"};
       const resolve=x=>x.replace(/\{\{([^{}]+)\}\}/g,(_,k)=>sample[k]??"{{"+k+"}}");
       function showPreview(){preview.replaceChildren();for(const [title,subject,body] of [["Confirmation candidat","confirmationSubject","confirmationBody"],["Transmission au candidat ou parent","conventionSubject","conventionBody"]]){preview.append(el("h4",title),el("strong",resolve(fields[subject].value)),el("p",resolve(fields[body].value)));if(body==="conventionBody")preview.append(el("small","Pièce jointe : Convention_MARTIN_Camille_Tourisme_2026-12-18.pdf"));}}
       for(const [key,label,max,rows] of specs){
         if(key==="confirmationSubject")area.append(el("h3","Mail de confirmation du rendez-vous"),el("p","Cliquez dans un objet ou un contenu, puis insérez une variable automatique."),vars);
         if(key==="conventionSubject")area.append(el("h3","Mail de transmission de la convention"));
         if(key==="copiesBTS")area.append(el("h3","Destinataires internes des deux mails"),el("p","Séparez les adresses par un point-virgule, une virgule ou un retour à la ligne. Les destinataires sont en copie cachée (CCI). Laissez vide pour ne pas envoyer de copie. Attention : les conventions contiennent des données personnelles ; utilisez uniquement des destinataires habilités."));
         const n=rows?el("textarea"):inp("text","");if(rows)n.rows=rows;n.value=d.settings[key];n.maxLength=max;n.required=key!=="welcome"&&!key.startsWith("copies");fields[key]=n;
         if(key!=="welcome"&&!key.startsWith("copies"))n.addEventListener("focus",()=>{activeBody=n;});
         n.addEventListener("input",showPreview);area.append(field(label,n));
       }
       const saveButton=btn("Enregistrer les textes et modèles",async()=>{
         if(busy||!Object.values(fields).every(n=>n.reportValidity()))return;
         if(!confirm("Publier le texte d’accueil et enregistrer les modèles de mails ? Aucun mail ne sera envoyé maintenant."))return;
         busy=true;saveButton.disabled=true;status.textContent="Enregistrement…";
         try{const response=await fetch(endpoint+"/admin/communication",{method:"POST",headers:{Authorization:"Bearer "+token,"Content-Type":"application/json"},body:JSON.stringify({revision,settings:Object.fromEntries(Object.entries(fields).map(([k,n])=>[k,n.value]))}),cache:"no-store"});const result=await response.json();if(!response.ok)throw Error(result.error==="conflict"?"Un autre administrateur a modifié les textes. Rechargez cet onglet avant de recommencer.":result.error==="communication_variable"?"Une variable inconnue est présente dans un modèle.":result.error==="communication_addresses"?"Adresse de copie invalide ou plus de 20 destinataires par campus.":result.error||response.status);revision=result.revision;status.textContent="Textes enregistrés. Le portail public affichera le nouveau texte après actualisation.";}
         catch(e){status.textContent="Échec : "+e.message;}finally{busy=false;saveButton.disabled=false;}
       });
       area.append(saveButton,status,el("h3","Aperçu avec un candidat fictif"),preview);showPreview();
     }).catch(e=>{area.textContent=e.message;});return;
   }
   if(mode==="overview"){
     const area=el("div","Chargement des indicateurs…");content.append(area);
     call("/admin/reservations").then(d=>{
       area.replaceChildren();
       const active=r=>!["annule","annulee","annulé","annulée","cancelled"].includes(String(r.statut).toLowerCase());
       const real=d.rows.filter(r=>!r.test&&active(r)),tests=d.rows.filter(r=>r.test&&active(r));
       const classes=data.classes.filter(c=>c.Actif),ids=new Set(classes.map(c=>c.FormationID));
       const slots=data.slots.filter(s=>s.Ouvert&&ids.has(s.FormationID)),capacity=slots.reduce((n,s)=>n+Number(s.Capacite),0);
       const occupied=slots.reduce((n,s)=>n+d.rows.filter(r=>active(r)&&r.slot===s.DisponibiliteID).length,0);
       const metrics=el("div");metrics.className="metrics";
       for(const [label,value] of [["Places au planning",capacity],["Inscriptions actives réelles",real.length],["Places non occupées au planning",Math.max(0,capacity-occupied)],["Conventions réelles disponibles",real.filter(r=>r.hasPdf).length],["Annulations réelles",d.rows.filter(r=>!r.test&&!active(r)).length]]){
         const card=el("div");card.append(el("strong",String(value)),el("span",label));metrics.append(card);
       }
       area.append(el("h3","Pilotage — toutes années enregistrées"),metrics,el("p","Capacité du planning ouvert, y compris les dates passées et les dates clôturées à J-7."));
       for(const title of [...new Set(classes.map(c=>c.Intitule))]){
         const group=new Set(classes.filter(c=>c.Intitule===title).map(c=>c.FormationID));
         const ss=slots.filter(x=>group.has(x.FormationID)),cap=ss.reduce((n,x)=>n+Number(x.Capacite),0),used=real.filter(r=>ss.some(x=>x.DisponibiliteID===r.slot)).length;
         const p=el("progress");p.max=Math.max(1,cap);p.value=used;area.append(el("p",title+" — "+used+" / "+cap+" inscriptions réelles"),p);
       }
     }).catch(e=>{area.textContent=e.message;});return;
   }
   if(mode==="reservations"){
     const area=el("div");content.append(area);
     area.append(el("p","Chargement des réservations…"));
     call("/admin/reservations").then(d=>{
       area.replaceChildren();
       const filters=el("div");filters.className="filters";
       const search=inp("search",""), campus=el("select"), formation=el("select"), classe=el("select"), year=el("select"), state=el("select"), kind=el("select"), from=inp("date",""), to=inp("date","");
       const options=(node,values,all)=>{node.append(el("option",all));node.firstChild.value="";for(const [value,label] of values){const o=el("option",label);o.value=value;node.append(o);}};
       const unique=xs=>[...new Set(xs.filter(Boolean))].sort().map(x=>[x,x]);
       options(campus,[["Voie scolaire","Initial — Voie scolaire"],["Apprentissage","Alternance — CTM"]],"Tous campus");options(formation,unique([...data.classes.map(c=>c.Intitule),...d.rows.map(r=>r.formation)]),"Toutes formations");
       options(classe,data.classes.map(c=>[c.FormationID,c.Niveau+" — "+c.Intitule]),"Toutes classes");options(year,unique(d.rows.map(r=>r.year)),"Toutes années");
       options(state,[["Validee","Validé"],["En attente","En attente"],["Annulee","Annulé"]],"Tous statuts");
       options(kind,[["real","Réelles"]],"Réelles");kind.value="real";
       const isCancelled=r=>["annule","annulee","annulé","annulée","cancelled"].includes(String(r.statut).toLowerCase());
       const fold=x=>String(x||"").normalize("NFD").replace(/[\u0300-\u036f]/g,"").toLowerCase();
       const matches=r=>(!search.value||fold(r.nom+" "+r.prenom+" "+r.email).includes(fold(search.value)))&&(!campus.value||r.way===campus.value)&&(!formation.value||r.formation===formation.value)&&(!classe.value||r.classe===classe.value)&&(!year.value||r.year===year.value)&&(!state.value||state.value===r.statut)&&(!kind.value||(kind.value==="test")===r.test)&&(!from.value||r.date>=from.value)&&(!to.value||r.date<=to.value);
       for(const [l,n] of [["Recherche",search],["Campus",campus],["Formation",formation],["Classe",classe],["Année scolaire",year],["Statut",state],["Du",from],["Au",to]])filters.append(field(l,n));
       area.append(filters);
       const count=el("p"),exportBar=el("div");exportBar.className="toolbar";area.append(count,exportBar);
       const selected=()=>d.rows.filter(matches);
       const classLabel=r=>data.classes.find(c=>c.FormationID===r.classe)?.Niveau||r.classe;
       const candidateGroups=[
         ["Identité",["Civilite","Nom","Prenom","DateNaissance","Telephone","Email","VilleResidence","CodePostalResidence"]],
         ["Scolarité",["Terminale","SpecialitesBac","Etablissement","AdresseEtablissement","EmailEtablissement","TelephoneEtablissement","CiviliteChef","ChefEtablissement"]],
         ["Immersion",["IntituleFormation","FormationID","Voie","AnneeID","DateImmersion","Statut","DateReservation","StatutConvention","StatutMail","ReservationID","DisponibiliteID","Acceptation","DateAcceptation","VersionAcceptation"]]
       ];
       const keys=candidateGroups.flatMap(g=>g[1]);
       const labels={Civilite:"Civilité",Prenom:"Prénom",DateNaissance:"Date de naissance",VilleResidence:"Ville",CodePostalResidence:"Code postal",SpecialitesBac:"Spécialités",Etablissement:"Établissement",AdresseEtablissement:"Adresse établissement",EmailEtablissement:"Mail établissement",TelephoneEtablissement:"Téléphone établissement",CiviliteChef:"Civilité direction",ChefEtablissement:"Chef d’établissement",IntituleFormation:"Formation",FormationID:"Classe",AnneeID:"Année scolaire",DateImmersion:"Date d’immersion",DateReservation:"Date de réservation",StatutConvention:"Convention",StatutMail:"Confirmation mail",ReservationID:"Référence",DisponibiliteID:"Créneau",DateAcceptation:"Date de confirmation",VersionAcceptation:"Version de confirmation"};
       const dateFR=x=>/^\d{4}-\d{2}-\d{2}$/.test(String(x))?String(x).split("-").reverse().join("/"):x;
       const display=(k,v)=>["DateReservation","DateAcceptation"].includes(k)&&v&&Number.isFinite(Date.parse(v))?new Date(v).toLocaleString("fr-FR",{timeZone:"Europe/Paris"}):k==="FormationID"?(data.classes.find(c=>c.FormationID===v)?.Niveau||v):dateFR(v);
       const excel=btn("Exporter Excel (.xlsx)",async()=>{if(busy)return;const rows=selected();if(!rows.length)return;if(rows.length>500){feedback.textContent="Limite de 500 lignes : affinez les filtres.";return;}if(!confirm("Exporter "+rows.length+" dossier(s) candidat contenant des données personnelles ?"))return;busy=true;excel.disabled=true;
         try{const out=[];for(const r of rows){const v=await call("/admin/candidate?id="+encodeURIComponent(r.id));out.push(keys.map(k=>display(k,v.candidate[k])));}saveFile(xlsx(keys.map(k=>labels[k]||k),out),"ImmersTez_Inscriptions_"+iso(new Date())+".xlsx");feedback.textContent=rows.length+" dossier(s) exporté(s).";}
         catch(e){feedback.textContent="Export Excel interrompu : "+e.message;alert(feedback.textContent);}finally{busy=false;excel.disabled=false;}
       });
       const archive=btn("Exporter conventions ZIP",async()=>{if(busy)return;const rows=selected().filter(r=>r.hasPdf);if(!rows.length){alert("Aucun PDF disponible dans cette sélection.");return;}if(rows.length>30){alert("Limite de 30 PDF par export : affinez les filtres.");return;}if(!confirm("Télécharger "+rows.length+" convention(s) contenant des données personnelles ?"))return;busy=true;archive.disabled=true;
         try{const files=[],names=new Set();let size=0;for(const r of rows){const res=await fetch(endpoint+"/admin/convention-download?id="+encodeURIComponent(r.id),{headers:{Authorization:"Bearer "+token},cache:"no-store"});if(!res.ok)throw Error("PDF indisponible : "+r.id);const bytes=await res.arrayBuffer();size+=bytes.byteLength;if(size>50000000)throw Error("Limite de 50 Mo : affinez les filtres.");let name=res.headers.get("Content-Disposition")?.match(/filename="([A-Za-z0-9_.-]+)"/)?.[1]||"Convention.pdf";const base=name;let i=2;while(names.has(name.toLowerCase()))name=base.replace(/\.pdf$/i,"_"+i++ +".pdf");names.add(name.toLowerCase());files.push({name,data:bytes});}saveFile(zip(files),"ImmersTez_Conventions_"+iso(new Date())+".zip");feedback.textContent=files.length+" PDF exportés.";}
         catch(e){feedback.textContent="Export ZIP interrompu : "+e.message;alert(feedback.textContent);}finally{busy=false;archive.disabled=false;}
       });exportBar.append(excel,archive); const reset=btn("Réinitialiser les filtres",()=>{for(const n of [search,campus,formation,classe,year,state,from,to])n.value="";kind.value="real";refreshRows();});exportBar.append(reset);

       const table=el("table"),head=el("tr"),wrap=el("div");wrap.className="tablewrap";
       for(const t of ["Candidat","Formation / classe","Date","État","Convention","Mail","Action"])head.append(el("th",t));table.append(head);
       const refreshRows=()=>{for(const row of Array.from(table.querySelectorAll("tr")).slice(1))row.remove();const rows=selected();count.textContent=rows.length?rows.length+" dossier(s) correspondant aux filtres":"Aucune réservation correspondant aux filtres.";excel.disabled=!rows.length;archive.disabled=!rows.some(r=>r.hasPdf);for(const r of rows.sort((a,b)=>String(a.date).localeCompare(String(b.date)))){
         const tr=el("tr");
         for(const t of [r.prenom+" "+r.nom,r.formation+" / "+classLabel(r),dateFR(r.date),isCancelled(r)?"Annulé":r.test?"Recette":r.statut==="Validee"?"Validé":"En attente",r.convention==="PDF accepte Graph"?"PDF accepté par Graph":r.convention||"—",r.mail==="Accepte Graph"?"Accepté par Graph":r.mail||"—"])tr.append(el("td",t));
         const td=el("td"),cancel=btn("Annuler",async()=>{if(busy||!confirm("Annuler cette réservation et libérer la place ?"))return;busy=true;try{await call("/admin/reservation-change",{action:"cancel",id:r.id,etag:r.etag});feedback.textContent="Réservation annulée.";render();}catch(e){feedback.textContent=e.message;}finally{busy=false;}});
         cancel.disabled=["annule","annulee","annulé","annulée","cancelled"].includes(String(r.statut).toLowerCase());td.append(cancel);
         const details=btn("Fiche candidat",async()=>{if(busy)return;busy=true;try{
           const d=await call("/admin/candidate?id="+encodeURIComponent(r.id));editor.replaceChildren(el("h3","Fiche candidat — "+r.prenom+" "+r.nom));
           for(const [group,fields] of candidateGroups){editor.append(el("h4",group));const box=el("div");box.className="candidate-grid filters";for(const k of fields){const line=el("div");line.append(el("strong",labels[k]||k),el("p",String(display(k,d.candidate[k])??"—")));box.append(line);}editor.append(box);}
           editor.scrollIntoView({block:"nearest"});
         }catch(e){feedback.textContent=e.message;}finally{busy=false;}});
         td.append(details);
         if(["Generee","PDF accepte Graph","PDF envoi incertain","PDF echec"].includes(r.convention)){
           const download=btn("Télécharger PDF",async()=>{if(busy)return;busy=true;try{
             const res=await fetch(endpoint+"/admin/convention-download?id="+encodeURIComponent(r.id),{headers:{Authorization:"Bearer "+token},cache:"no-store"});
             if(!res.ok){const d=await res.json();throw Error(d.error||res.status);}
             const blob=await res.blob();if(blob.type!=="application/pdf")throw Error("Format inattendu");
             const url=URL.createObjectURL(blob);const a=el("a");a.href=url;a.download=res.headers.get("Content-Disposition")?.match(/filename="([A-Za-z0-9_.-]+)"/)?.[1]||"Convention.pdf";document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),30000);
           }catch(e){feedback.textContent=e.message;}finally{busy=false;}});td.append(download);
         }
         if(r.id.startsWith("IMM-")&&!isCancelled(r)){
           const check=inp("checkbox","");check.checked=r.statut==="Validee";check.disabled=check.checked||r.convention==="PDF envoi incertain";
           const approve=async()=>{
             if(busy){check.checked=r.statut==="Validee";return;}
             if(!confirm("Valider cette inscription et envoyer la convention au candidat et aux destinataires configurés ?")){check.checked=r.statut==="Validee";return;}
             busy=true;check.disabled=true;feedback.textContent="Validation et traitement de la convention…";
             try{const result=await call("/admin/reservation-change",{action:"approve",id:r.id,etag:r.etag});feedback.textContent="Convention : "+result.convention;render();}
             catch(e){feedback.textContent="Validation : "+e.message;check.checked=r.statut==="Validee";check.disabled=check.checked;alert(feedback.textContent);}
             finally{busy=false;}
           };
           check.onchange=approve;td.append(field("Validé",check));
           if(r.statut==="Validee"&&r.convention!=="PDF accepte Graph"&&r.convention!=="PDF envoi incertain")td.append(btn("Relancer la convention",approve));
           if(r.convention==="PDF envoi incertain")td.append(el("p","Envoi incertain : vérifier la messagerie avant toute reprise."));
           if(r.statut==="En attente"&&r.mail!=="Accepte Graph")td.append(el("p","Confirmation non acceptée : vérifier la messagerie."));
         }
         tr.append(td);table.append(tr);
       }
       }; refreshRows();for(const n of [search,campus,formation,classe,year,state,kind,from,to])n.addEventListener("input",refreshRows);wrap.append(table);area.append(wrap);
       
     }).catch(e=>{area.replaceChildren(el("p",e.message));});return;
   }
   if(mode==="classes"){for(const c of data.classes){const row=el("div");row.className="classrow";row.append(el("span",c.Niveau+" — "+c.Intitule+" · "+c.Voie+(c.Actif?"":" · inactive")),btn("Modifier",()=>classEdit(c)),btn("Supprimer",()=>deleteClass(c)));content.append(row);}content.append(btn("Ajouter une classe",()=>classEdit(null)));return;}
   if(mode==="global"){
     const wrap=el("div");wrap.className="tablewrap";const table=el("table"), head=el("tr");head.append(el("th","Classe"));for(let d=1;d<=days;d++)head.append(el("th",String(d)));table.append(head);
     for(const c of data.classes){const tr=el("tr");tr.append(el("th",c.Niveau));for(let d=1;d<=days;d++){const td=el("td"), date=dateAt(d), s=data.slots.find(x=>x.FormationID===c.FormationID&&x.DateImmersion===date), b=btn(s?.Ouvert?String(s.Capacite):"—",()=>editDay(c.FormationID,date));b.className=s?.Ouvert?"day open":"day";td.append(b);tr.append(td);}table.append(tr);}wrap.append(table);content.append(wrap);return;
   }
   const grid=el("div");grid.className="calendar";for(const w of ["Lun","Mar","Mer","Jeu","Ven","Sam","Dim"])grid.append(el("small",w));for(let i=0;i<(view.getDay()+6)%7;i++)grid.append(el("span"));
   for(let d=1;d<=days;d++){const date=dateAt(d),s=data.slots.find(x=>x.FormationID===id&&x.DateImmersion===date),b=btn(String(d),()=>editDay(id,date));b.className=s?.Ouvert?"day open":"day";b.append(el("small",s?.Ouvert?s.Capacite+" places":s?"Fermée":"—"));b.disabled=!id;grid.append(b);}content.append(grid);
   const multi=inp("date",""), end=inp("date",""), capacity=inp("number",2), weekdays=el("div");capacity.min=1;capacity.max=30;
   const checks=["Lun","Mar","Mer","Jeu","Ven","Sam","Dim"].map((w,i)=>{const n=inp("checkbox","");n.checked=i<5;weekdays.append(field(w,n));return n;});
   const bulk=el("details");bulk.append(el("summary","Ouvrir plusieurs dates"),field("Du",multi),field("Au",end),weekdays,field("Capacité",capacity),btn("Ouvrir les dates sélectionnées",()=>{
     if(!id||!multi.value||!end.value||multi.value>end.value)return;const start=new Date(multi.value+"T12:00:00"),last=new Date(end.value+"T12:00:00");const bodies=[];
     if((last-start)/86400000>92){feedback.textContent="Sélectionnez une période de 3 mois maximum.";return;}
     for(let d=start;d<=last;d.setDate(d.getDate()+1)){const date=iso(d);if(!checks[(d.getDay()+6)%7].checked||date<iso(new Date()))continue;const s=data.slots.find(x=>x.FormationID===id&&x.DateImmersion===date);if(!s)bodies.push({action:"day",id,date,capacity:Number(capacity.value),open:true});}
     if(bodies.length&&confirm("Ouvrir "+bodies.length+" nouvelles journées ? Les dates existantes seront conservées."))save(bodies);
   }));content.append(bulk);
 }
 nav.className="toolbar";nav.append(btn("‹",()=>{view.setMonth(view.getMonth()-1);render();}),month,btn("›",()=>{view.setMonth(view.getMonth()+1);render();}));
 const tabs=el("div");tabs.className="toolbar";for(const [m,t] of [["overview","Tableau de bord"],["calendar","Par classe"],["global","Vue globale"],["classes","Formations et classes"],["reservations","Réservations"],["communication","Communication"]])tabs.append(btn(t,()=>{mode=m;render();}));tabs.append(btn("Actualiser",async()=>{try{await load();render();}catch(e){feedback.textContent=e.message;}}));
 select.onchange=render;feedback.setAttribute("role","status");
 panel.append(el("h2","Gestion des immersions"),summary,tabs,select,nav,content,editor,feedback);
 try{
   const payload=token.split(".")[1].replace(/-/g,"+").replace(/_/g,"/");
   const oid=JSON.parse(atob(payload.padEnd(Math.ceil(payload.length/4)*4,"="))).oid;
   if(["e62eefed-b221-466c-be5f-d78e76d51390","ebd68564-347d-4166-958f-54a8237105a8","9b898e2c-8a06-4ed8-8aa2-2464061c7cad"].includes(oid)){
     const recipe=el("details"),campus=el("select"),msg=el("p");msg.setAttribute("role","status");
     for(const [id,label] of [["BTS","BTS — Campus Initial"],["CTM","CTM — Campus Alternance"]]){const opt=el("option",label);opt.value=id;campus.append(opt);}
     const test=btn("Générer une convention de test",async()=>{
       if(busy)return;busy=true;test.disabled=true;campus.disabled=true;msg.textContent="Génération du PDF fictif…";
       try{
         const res=await fetch(endpoint+"/admin/convention-preview",{method:"POST",headers:{Authorization:"Bearer "+token,"Content-Type":"application/json"},body:JSON.stringify({campus:campus.value}),cache:"no-store"});
         if(!res.ok){const d=await res.json();throw Error(d.error||res.status);}
         const blob=await res.blob();if(!blob.size||blob.type!=="application/pdf")throw Error("PDF invalide");
         const url=URL.createObjectURL(blob),a=el("a");a.href=url;a.download="RECETTE-"+campus.value+".pdf";document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),30000);msg.textContent="PDF de recette téléchargé. Aucun mail ni réservation.";
       }catch(e){msg.textContent="Échec de la recette : "+e.message;}finally{busy=false;test.disabled=false;campus.disabled=false;}
     });
     recipe.append(el("summary","Recette des conventions"),el("p","Données fictives, aucune réservation, aucun mail. Le DOCX temporaire est supprimé après conversion."),field("Campus",campus),test,msg);panel.prepend(recipe);
   }
 }catch{}

 try{
   const pending=await call("/admin/cleanup-tests",{confirm:false});
   if(pending.count>0){
     const cleanupBox=el("div"),cleanupStatus=el("p");cleanupBox.className="comm-preview";
     const clean=btn("Supprimer les inscriptions fictives",async()=>{
       if(busy||!confirm("Supprimer uniquement les "+pending.count+" réservations de recette et leurs documents associés ?"))return;
       busy=true;clean.disabled=true;
       try{const d=await call("/admin/cleanup-tests",{confirm:true});cleanupStatus.textContent=d.removed+" inscriptions fictives et "+d.files+" documents supprimés.";await load();render();clean.remove();}
       catch(e){cleanupStatus.textContent=e.message;clean.disabled=false;}finally{busy=false;}
     });
     cleanupBox.append(el("p",pending.count+" inscriptions de recette à nettoyer avant ouverture."),clean,cleanupStatus);panel.prepend(cleanupBox);
   }
 }catch(e){feedback.textContent="Vérification du nettoyage : "+e.message;}
 try{await load();render();}catch(e){feedback.textContent=e.message;}
}
