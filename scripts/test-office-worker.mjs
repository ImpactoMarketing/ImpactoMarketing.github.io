import fs from 'node:fs';
import vm from 'node:vm';
import assert from 'node:assert/strict';
const handlers={},stored=new Map(),claimed=[];let online=true,waits=[];
const cache={addAll:async files=>{assert(files.includes('/'));assert(files.includes('/sites/'));},put:async(k,v)=>stored.set(k,v)};
const caches={open:async()=>cache,keys:async()=>['il-office-local-v2','other-app'],delete:async key=>{assert.equal(key,'il-office-local-v2');},match:async key=>stored.get(key)};
vm.runInNewContext(fs.readFileSync('office-sw.js','utf8'),{URL,Response,caches,self:{location:{origin:'https://marketing.il-talk.com.br'},clients:{claim:async()=>claimed.push(true)},addEventListener:(e,fn)=>handlers[e]=fn},fetch:async()=>{if(!online)throw Error('offline');return new Response('agency page');}});
await handlers.install({waitUntil:p=>waits.push(p)});await Promise.all(waits);waits=[];
handlers.activate({waitUntil:p=>waits.push(p)});await Promise.all(waits);assert.equal(claimed.length,1);
async function request(url,mode='navigate'){let result;handlers.fetch({request:{url,method:'GET',mode},respondWith:p=>result=p,waitUntil:p=>waits.push(p)});const r=await result;await Promise.all(waits);return r;}
let r=await request('https://marketing.il-talk.com.br/?v=agencia-neon');assert.equal(await r.text(),'agency page');online=false;r=await request('https://marketing.il-talk.com.br/?v=agencia-neon');assert.equal(await r.text(),'agency page');assert.equal(await request('https://example.com/'),undefined);assert.equal(await request('https://marketing.il-talk.com.br/api/private'),undefined);
console.log('PASS: full-site offline navigation with campaign query, old-cache cleanup and unrelated data excluded');
