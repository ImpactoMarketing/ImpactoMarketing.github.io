'use strict';
document.querySelector('#year').textContent=new Date().getFullYear();
const db='https://zzazdhwpcyoznlkvytjv.supabase.co/rest/v1/';
const headers={apikey:'sb_publishable_t8ZZZmGUF-Uq9ma551NYOg_0jBAaK70','Content-Type':'application/json',Prefer:'return=minimal'};
async function insert(table,body){const r=await fetch(db+table,{method:'POST',headers,body:JSON.stringify(body)});if(!r.ok&&r.status!==409)throw Error('Não foi possível guardar. Tente novamente ou fale connosco pelo WhatsApp.');}
const form=document.querySelector('#lead-form'),feedback=document.querySelector('#lead-feedback');
form.addEventListener('submit',async e=>{e.preventDefault();const button=form.querySelector('button[type=submit]');button.disabled=true;feedback.textContent='A enviar o seu pedido…';try{const f=new FormData(form);if(!f.get('website'))await insert('il_marketing_leads',{name:String(f.get('name')).trim(),email:String(f.get('email')).trim(),company:f.get('company'),phone:f.get('phone'),market:f.get('market'),service:f.get('service'),message:String(f.get('message')).trim(),contact_consent:f.has('contact_consent'),marketing_opt_in:f.has('marketing_opt_in'),country_code:'ZZ',region:''});form.reset();feedback.textContent='Pedido recebido. Obrigado! Ildebrando Leandro irá analisar a sua mensagem.';}catch(e){feedback.textContent=e.message;}finally{button.disabled=false;}});
const banner=document.querySelector('#consent-banner'),key='il-impacto-analytics-choice';
async function track(){try{if(localStorage.getItem(key)!=='yes')return;let visitor=localStorage.getItem('il-impacto-visitor');if(!visitor){visitor=crypto.randomUUID();localStorage.setItem('il-impacto-visitor',visitor);}let session=sessionStorage.getItem('il-impacto-visit-session');if(!session){session=crypto.randomUUID();sessionStorage.setItem('il-impacto-visit-session',session);}await insert('il_marketing_visits',{session_id:session,visitor_id:visitor,path:location.pathname,country_code:'ZZ',region:'',city:'',device:/Mobi|Android/i.test(navigator.userAgent)?'mobile':'desktop'});}catch{}}
function choice(value){try{localStorage.setItem(key,value);if(value==='no'){localStorage.removeItem('il-impacto-visitor');sessionStorage.removeItem('il-impacto-visit-session');}}catch{}banner.hidden=true;if(value==='yes')track();}
document.querySelector('#consent-accept').onclick=()=>choice('yes');
document.querySelector('#consent-reject').onclick=()=>choice('no');
document.querySelector('#privacy-preferences').onclick=()=>banner.hidden=false;
try{if(!localStorage.getItem(key))banner.hidden=false;else track();}catch{}
