// แบบจำลอง Word: ค่าที่ยังไม่ load+sync จะอ่านไม่ได้ เหมือนของจริง
(function(g){
 const lazy=(o,k,get)=>{let v,ok=false;Object.defineProperty(o,k,{get(){if(!ok)throw Error('PropertyNotLoaded '+k);return v}});return()=>{v=get();ok=true}};
 const mk=(s,o={})=>[...s].map(c=>({c,b:o.b||0,link:o.link||''}));
 const str=a=>a.map(x=>x.c).join('');
 function ctx(D){let q=[];const c={syncs:0,async sync(){c.syncs++;const r=q;q=[];for(const f of r)f();if(D.fail)throw Object.assign(Error('x'),{code:D.fail})}};
  const body=chars=>({_:chars,search(p,o){if(!o.matchWildcards)throw 0;const re=new RegExp(p),col={};let its;
    const li=lazy(col,'items',()=>its);let props='';
    q.push(()=>{its=chars.filter(x=>re.test(x.c)).map(x=>{const r={insertText(t,m){if(m!=='Replace')throw 0;q.push(()=>{x.c=t})}};lazy(r,'text',()=>x.c).call&&0;
       const h=(k,f)=>{const s=props.includes(k);const v=f();Object.defineProperty(r,k,{get(){if(!s)throw Error('PropertyNotLoaded '+k);return v}})};
       delete r.text;return Object.assign(Object.create(null,{}),{insertText:r.insertText,_h:h,_x:x})})});
    col.load=s=>{props=s;q.push(()=>{its=its.map(r=>{const z={insertText:r.insertText};for(const[k,f]of[['text',r._x.c],['hyperlink',r._x.link]]){const on=s.includes(k);Object.defineProperty(z,k,{get(){if(!on)throw Error('PropertyNotLoaded '+k);return f}})}return z});li()})};
    return col}});
  const coll=arr=>{const o={};const l=lazy(o,'items',()=>arr);o.load=()=>q.push(l);return o};
  const B=body(D.body);B.footnotes=coll((D.foot||[]).map(f=>({body:body(f)})));B.endnotes=coll((D.end||[]).map(f=>({body:body(f)})));
  c.document={body:B,sections:coll((D.secs||[]).map(s=>({getHeader:k=>body(s['H'+k]||[]),getFooter:k=>body(s['F'+k]||[])}))),
   getSelection(){const s=body(D.sel||[]);const l=lazy(s,'isEmpty',()=>!(D.sel||[]).length);s.load=()=>q.push(l);return s}};return c}
 g.Mock={mk,str};g.D=null;g.api='1.5';
 g.Word={async run(f){const c=ctx(g.D);g.last=c;await f(c);await c.sync()}};
 let act={};g.acts=act;g.dialogs=[];
 g.Office={HostType:{Word:'Word'},onReady(f){const p=Promise.resolve({host:'Word'});if(f)p.then(f);return p},actions:{associate:(n,f)=>act[n]=f},
  context:{requirements:{isSetSupported:(n,v)=>parseFloat(v)<=parseFloat(g.api)},ui:{displayDialogAsync:(u)=>g.dialogs.push(u)}}};
})(globalThis);
