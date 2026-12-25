(()=>{'use strict';
const kind=location.pathname.includes('/word/')?'word':location.pathname.includes('/planilhas/')?'planilhas':'office';
const status=document.getElementById('install-status'),button=document.getElementById('install-app');let promptEvent;
if(kind!=='office')document.getElementById('install-title').textContent=kind==='word'?'Instalar IL Word':'Instalar IL Planilhas';
function selectPanel(){const panel=kind==='planilhas'?'spreadsheets':'documents';document.querySelector('[data-tab="'+panel+'"]')?.click();}
window.addEventListener('DOMContentLoaded',selectPanel);if(document.readyState!=='loading')selectPanel();
window.addEventListener('beforeinstallprompt',e=>{e.preventDefault();promptEvent=e;button.hidden=false;});
button?.addEventListener('click',async()=>{if(!promptEvent)return;const event=promptEvent;promptEvent=null;await event.prompt();await event.userChoice;button.hidden=true;});
window.addEventListener('appinstalled',()=>{button.hidden=true;status.textContent='Aplicativo instalado. Guarde os seus ficheiros antes de fechar.';});
if(window.ILNativeTransport){status.textContent='Aplicativo Android: as ferramentas essenciais estão incluídas; os serviços online precisam de internet.';}
else if('serviceWorker' in navigator&&location.protocol==='https:')navigator.serviceWorker.register('/office-sw.js',{scope:'/'}).then(async registration=>{const registrations=await navigator.serviceWorker.getRegistrations();await Promise.all(registrations.filter(r=>r.scope===location.origin+'/office/').map(r=>r.unregister()));return registration;}).then(()=>{status.textContent='Recursos locais preparados. Pode instalar pelo menu do navegador. A IA precisa de internet; guarde os ficheiros antes de fechar.';}).catch(()=>{status.textContent='Use online. Não foi possível preparar o modo sem internet neste navegador.';});
else status.textContent='Use o menu do navegador para instalar, quando disponível.';
const downloads=document.getElementById('android-downloads');
fetch('https://api.github.com/repos/ImpactoMarketing/ImpactoMarketing.github.io/releases/tags/office-v0.3.1',{credentials:'omit',referrerPolicy:'no-referrer'}).then(r=>{if(!r.ok)throw Error();return r.json();}).then(r=>{downloads.replaceChildren();for(const ext of ['.apk','.aab']){const a=r.assets?.find(x=>x.name.endsWith(ext));if(!a)continue;const u=new URL(a.browser_download_url);if(u.origin!=='https://github.com')continue;const link=document.createElement('a');link.className='file-label';link.href=u.href;link.textContent=ext==='.apk'?'Baixar APK de teste':'Baixar AAB de teste';link.rel='noopener noreferrer';downloads.append(link);}if(!downloads.children.length)throw Error();}).catch(()=>{downloads.textContent='A compilação Android ainda não está disponível. A instalação PWA pode ser usada entretanto.';});
})();
