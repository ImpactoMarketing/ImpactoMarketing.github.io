(()=>{'use strict';
if(window.top!==window||!window.ILNativeTransport||window.ILNative)return;
const post=value=>window.ILNativeTransport.postMessage(JSON.stringify(value));
window.ILNative={save:(data,name,mime)=>post({action:'save',data,name,mime}),print:()=>post({action:'print'})};
const original=HTMLAnchorElement.prototype.click;
function saveLink(a){if(!a.download||!a.href.startsWith('blob:'))return false;
const name=a.download;fetch(a.href).then(r=>r.blob()).then(blob=>{if(blob.size>30*1024*1024)throw Error('Use um ficheiro até 30 MB.');const reader=new FileReader();reader.onload=()=>window.ILNative.save(String(reader.result).split(',')[1],name,blob.type);reader.readAsDataURL(blob);}).catch(e=>alert(e.message||'Não foi possível preparar o ficheiro.'));return true;}
HTMLAnchorElement.prototype.click=function(){if(!saveLink(this))return original.call(this);};
document.addEventListener('click',e=>{const a=e.target.closest?.('a[download]');if(a&&saveLink(a))e.preventDefault();});
window.print=()=>window.ILNative.print();
function ready(){const install=document.getElementById('install-app');if(install)install.hidden=true;const status=document.getElementById('install-status');if(status)status.textContent=location.hostname==='appassets.androidplatform.net'?'Cópia incluída no aplicativo. A Mioko e os serviços online precisam de internet.':'Aplicativo Android: site completo online e ferramentas essenciais incluídas para usar sem ligação. Guarde os ficheiros antes de sair.';}
if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',ready);else ready();
})();
