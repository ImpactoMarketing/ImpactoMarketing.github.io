from pathlib import Path
import shutil,re
root=Path(__file__).resolve().parent.parent
out=root/'android/app/src/main/assets'
out.mkdir(parents=True,exist_ok=True)
shutil.copytree(root/'office',out/'office',dirs_exist_ok=True)
shutil.copytree(root/'assets',out/'assets',dirs_exist_ok=True)
shutil.copy(root/'mioko-text-chat.css',out/'mioko-text-chat.css')
s=(out/'office/index.html').read_text()
s=re.sub(r'<section id="office-analytics".*?</section><script>.*?</script>','',s,flags=re.S)
s=s.replace('<script src="../mioko-live-chat-v2.js"></script>','').replace('<script defer src="install.js"></script>','')
s=s.replace('<div class="tabs"','<style>#tab-pdfs,#pdfs,#install-office{display:none!important}</style><div class="tabs"',1)
s=re.sub(r'<section class="panel" style="margin-top:24px"><h2>Ajuda da Mioko San</h2>.*?</section>','<section class="panel" style="margin-top:24px"><h2>Ajuda online</h2><p>A ajuda da Mioko está disponível no site e precisa de internet. <a href="https://marketing.il-talk.com.br/office/">Abrir site</a></p></section>',s,flags=re.S)
s=s.replace('id="prepare-ai"','id="prepare-ai" hidden')
s=s.replace('</head>','<script defer src="native.js"></script></head>')
(out/'office/index.html').write_text(s)
(out/'office/native.js').write_text('''(()=>{'use strict';if(!window.ILNative)return;const click=HTMLAnchorElement.prototype.click;HTMLAnchorElement.prototype.click=function(){if(this.download&&this.href.startsWith('blob:')){const name=this.download;fetch(this.href).then(r=>r.blob()).then(blob=>{const reader=new FileReader();reader.onload=()=>ILNative.save(String(reader.result).split(',')[1],name,blob.type);reader.readAsDataURL(blob);}).catch(()=>alert('Não foi possível preparar o ficheiro.'));return;}return click.call(this);};window.print=()=>ILNative.print();})();''')
print('Android assets prepared')
