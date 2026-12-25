import fs from 'node:fs';
import path from 'node:path';
import vm from 'node:vm';
import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
execFileSync('python3',['scripts/package-android.py']);
const root='android/app/src/main/assets';
// Crawl actual bundled HTML using each document's base URL. Same-origin page links must exist.
const queue=['/office/'];const seen=new Set();
while(queue.length){const route=queue.shift();if(seen.has(route))continue;seen.add(route);const file=path.join(root,route.endsWith('/')?route+'index.html':route);assert(fs.existsSync(file),'Missing bundled page: '+route);const html=fs.readFileSync(file,'utf8');const base=new URL(html.match(/<base\s+href="([^"]+)"/)?.[1]||route,'https://appassets.androidplatform.net');for(const m of html.matchAll(/\bhref="([^"]+)"/g)){const u=new URL(m[1],base);if(u.origin!==base.origin)continue;if(!u.pathname.endsWith('/')&&!u.pathname.endsWith('.html'))continue;const local=path.join(root,u.pathname.endsWith('/')?u.pathname+'index.html':u.pathname);assert(fs.existsSync(local),'Broken local navigation '+route+' -> '+u.pathname);queue.push(u.pathname);}}
assert(seen.has('/'),'Office can return to agency');assert(seen.has('/sites/'),'Agency reaches site creation');assert(seen.has('/office/word/'));assert(seen.has('/office/planilhas/'));
const code=fs.readFileSync('office/native.js','utf8');
// Bridge never installs into a child frame or an ordinary browser without scoped transport.
for(const framed of [false,true]){const window={};window.top=framed?{}:window;vm.runInNewContext(code,{window});assert.equal(window.ILNative,undefined);}
const messages=[],window={ILNativeTransport:{postMessage:m=>messages.push(JSON.parse(m))}};window.top=window;class Anchor{click(){}};
vm.runInNewContext(code,{window,HTMLAnchorElement:Anchor,document:{readyState:'complete',getElementById:()=>null,addEventListener(){}},location:{hostname:'marketing.il-talk.com.br'}});
window.ILNative.save('dGVzdA==','document.docx','application/octet-stream');window.print();assert.equal(messages[0].action,'save');assert.equal(messages[0].name,'document.docx');assert.equal(messages[1].action,'print');
console.log('PASS: packaged agency, site creation, Word/Sheets navigation; native save/print and frame isolation');
