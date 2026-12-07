(function(){
const $=(s,r=document)=>r.querySelector(s),$$=(s,r=document)=>[...r.querySelectorAll(s)],root=document.documentElement;
function tema(){let t=localStorage.getItem('tema')||'escuro';if(t==='auto')t=matchMedia('(prefers-color-scheme: light)').matches?'claro':'escuro';root.dataset.theme=t==='claro'?'light':'dark'}
function pref(){root.dataset.acc=localStorage.getItem('acento')||'ouro';root.dataset.fs=localStorage.getItem('fonte')||'m';root.dataset.dens=localStorage.getItem('dens')||'normal'}
window.alterna=function(){const atual=root.dataset.theme==='dark'?'claro':'escuro';localStorage.setItem('tema',atual);tema()};
pref();tema();
$$('[data-tema]').forEach(b=>b.onclick=alterna);
// modais
function fill(f,row){f.reset();$$('[name]',f).forEach(el=>{if(el.name==='_csrf'||el.name==='volta')return;let v=row[el.name];if(v===undefined)return;if(el.type==='checkbox')el.checked=!!v;else el.value=v===null?'':v});
 $$('[data-extra]',f).forEach(el=>{el.value=(row.extras||{})[el.dataset.extra]||''})}
$$('input[name=volta]').forEach(i=>i.value=location.pathname+location.search);
document.addEventListener('click',e=>{
 const o=e.target.closest('[data-open]');
 if(o){const m=document.getElementById(o.dataset.open);if(!m)return;const f=$('form',m);if(o.dataset.row)fill(f,JSON.parse(o.dataset.row));else{f.reset();$$('[type=hidden]:not([name=_csrf]):not([name=volta])',f).forEach(h=>h.value='');if(o.dataset.sug)fill2(f,JSON.parse(o.dataset.sug))}
  const t=$('[data-titulo]',m);if(t&&o.dataset.titulo)t.textContent=o.dataset.titulo;m.showModal();m.dispatchEvent(new Event('aberto'));return}
 if(e.target.closest('[data-fecha]')){e.target.closest('dialog').close();return}
 if(e.target.tagName==='DIALOG')e.target.close();
 const p=e.target.closest('[data-pop]');
 $$('.pop.open').forEach(x=>{if(!p||x.id!==p.dataset.pop)x.classList.remove('open')});
 if(p){const x=document.getElementById(p.dataset.pop);x.classList.toggle('open')}
});
function fill2(f,row){Object.keys(row).forEach(k=>{const el=f.elements[k];if(el&&!el.value)el.value=row[k]})}
document.addEventListener('submit',e=>{const c=e.target.dataset.confirm;if(c&&!confirm(c))e.preventDefault()});
setTimeout(()=>$$('.flash.ok').forEach(f=>f.style.display='none'),6000);
// atalhos
let g=0;document.addEventListener('keydown',e=>{if(/input|textarea|select/i.test(e.target.tagName)||e.ctrlKey||e.metaKey)return;
 if(e.key==='/'){e.preventDefault();const s=$('#busca');if(s)s.focus();return}
 if(e.key==='t'){alterna();return}
 if(g){const m={s:'/salas',r:'/pontos',e:'/equipamentos',l:'/relatorios',c:'/config'};g=0;if(m[e.key])location.href=m[e.key];return}
 if(e.key==='g'){g=1;setTimeout(()=>g=0,1200)}});
// selecionar todos (etiquetas)
const sa=$('#todos');if(sa){const bx=()=>$$('input[name=id]');const n=()=>{$('#qtd').textContent=bx().filter(b=>b.checked).length};sa.onchange=()=>{bx().forEach(b=>b.checked=sa.checked);n()};document.addEventListener('change',e=>{if(e.target.name==='id')n()})}
// teste: dicas de limite
const sel=$('#t-ponto');if(sel&&window.PONTOS){const dica=()=>{const p=PONTOS.find(x=>x.id==sel.value);const L=p&&p.categoria_id?(LIMS[p.categoria_id]||{}):{};
 $$('[data-par]').forEach(el=>{const l=L[el.dataset.par];el.textContent=!p?'':(el.dataset.par==='Mapa de fios'?'':(l?'limite '+(l.tipo==='max'?'≤ ':'≥ ')+String(l.limite).replace('.',',')+' '+(l.unidade||''):'sem limite definido'));el.style.color=l||el.dataset.par==='Mapa de fios'?'':'var(--warn)'});
 const c=$('#t-cat');if(c)c.textContent=p?(p.cat?'Categoria: '+p.cat:'Ponto sem categoria de cabo'):''};sel.onchange=dica;$('#m-teste').addEventListener('aberto',dica);dica()}
// aparência (por navegador)
$$('[data-pref]').forEach(el=>{const k=el.dataset.pref,v=el.dataset.val;const marca=()=>{el.classList.toggle('on',(localStorage.getItem(k)||el.dataset.def||'')===v)};marca();
 el.onclick=()=>{localStorage.setItem(k,v);if(k==='inicio')document.cookie='inicio='+v+';path=/;max-age=31536000;samesite=lax';pref();tema();$$('[data-pref="'+k+'"]').forEach(x=>x.dispatchEvent(new Event('marca')))};el.addEventListener('marca',marca)});
// pré-visualização de nomenclatura
const nm=$('#nom');if(nm){const upd=()=>{const f=nm.closest('form').elements,fm=f.nom_formato.value,z=n=>String(n).padStart(fm.length,'0');$('#pv').innerHTML=['nom_pp','nom_sw','nom_rack','nom_sala'].map(k=>'<span class="chip gold mono">'+f[k].value+z(1)+'</span> <span class="chip gold mono">'+f[k].value+z(2)+'</span>').join(' ')};nm.closest('form').addEventListener('input',upd);upd()}
// linhas de teste expansíveis
$$('[data-exp]').forEach(r=>r.onclick=e=>{if(e.target.closest('a,button,form'))return;const x=document.getElementById(r.dataset.exp);if(x)x.classList.toggle('hide')});
})();
