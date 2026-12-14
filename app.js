const K='estagiarios_v1';
const DB={load(){try{const d=JSON.parse(localStorage.getItem(K));return d&&d.cubo?d:{cubo:[],semas:[]}}catch(e){return{cubo:[],semas:[]}}},
save(d){d.atualizado=new Date().toISOString();localStorage.setItem(K,JSON.stringify(d))}};
/* Campos da planilha oficial da SEMAS (aba "MOVIMENTAÇÃO DO MÊS") */
const F=[['NOME','text'],['CPF','text'],['NASCIMENTO','date'],['SEXO','sel:Feminino,Masculino'],['RAÇA','sel:Branca,Parda,Preta,Amarela,Indígena'],
['ENDEREÇO','text'],['CEP','text'],['CIDADE','text'],['UF','text'],['VIGÊNCIA INICIAL','date'],['VIGÊNCIA FINAL','date'],['RESCISÃO','date'],
['NIVEL','sel:Superior,Médio'],['CURSO','text'],['CARGA HORÁRIA DIÁRIA','text'],['VALOR BOLSA','num'],['VALOR AUXILIO TRANSPORTE','num'],
['LOTAÇÃO','text'],['AREA DE ATUACAO','text'],['SUPERVISOR NOME','text'],['DOTAÇÃO','text'],['EMPENHO','text'],['NUMERO DO CONTRATO','text'],
['ANO DO CONTRATO','text'],['NATUREZA','sel:NÃO OBRIGATÓRIO,OBRIGATÓRIO'],['INSTITUICAO DE ENSINO','text'],['CNPJ INSTITUIÇÃO','text'],
['AGENTE INTEGRADOR','text'],['APOLICE','text']];
const ALIAS={'CNPJ INSITUIÇÃO':'CNPJ INSTITUIÇÃO'};
const esc=s=>String(s??'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const norm=s=>String(s||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').toUpperCase().replace(/\s+/g,' ').trim();
const iso=v=>{if(v instanceof Date&&!isNaN(v)){return new Date(v.getTime()+432e5).toISOString().slice(0,10)}return v};
const fmt=d=>d?d.split('-').reverse().join('/'):'';
const brl=n=>n===''||n==null?'':Number(n).toLocaleString('pt-BR',{style:'currency',currency:'BRL'});
const hoje=()=>{const d=new Date();return new Date(d.getFullYear(),d.getMonth(),d.getDate())};
const dias=d=>d?Math.round((new Date(d+'T00:00:00')-hoje())/864e5):null;
function faixa(d){const n=dias(d);if(n===null)return'Sem data';if(n<0)return'Vencidos';if(n<=30)return'Até 30 dias';if(n<=60)return'31 a 60 dias';if(n<=90)return'61 a 90 dias';return'Mais de 90 dias'}
function nav(on){document.body.insertAdjacentHTML('afterbegin',`<header><h1>Gestão de Estagiários · Tangará da Serra</h1><nav>${[['index.html','Painel'],['admin.html','Cadastro'],['importar.html','Importar planilhas']].map(([h,t])=>`<a href="${h}" class="${h==on?'on':''}">${t}</a>`).join('')}</nav></header>`)}
function readBook(file){return new Promise((ok,no)=>{const r=new FileReader();r.onload=()=>{try{ok(XLSX.read(r.result,{type:'array',cellDates:true}))}catch(e){no(e)}};r.onerror=no;r.readAsArrayBuffer(file)})}
function parseCubo(wb){const ws=wb.Sheets['CUBO']||wb.Sheets[wb.SheetNames[0]];
const rows=XLSX.utils.sheet_to_json(ws,{defval:null,raw:true});
const out=rows.filter(r=>r['Nome']).map(r=>{const o={};for(const k in r)o[k.trim()]=iso(r[k]);return o});
if(!out.length)throw new Error('Não encontrei a coluna "Nome". Use a planilha com a aba CUBO.');return out}
function parseSemas(wb){const ws=wb.Sheets['MOVIMENTAÇÃO DO MÊS']||wb.Sheets[wb.SheetNames.find(n=>/MOVIMENTA/i.test(n))];
if(!ws)throw new Error('Aba "MOVIMENTAÇÃO DO MÊS" não encontrada.');
const a=XLSX.utils.sheet_to_json(ws,{header:1,defval:null,raw:true});
const hi=a.findIndex(r=>r&&r.some(c=>String(c).trim()==='NOME'));if(hi<0)throw new Error('Cabeçalho "NOME" não encontrado.');
const h=a[hi].map(c=>{const t=String(c??'').replace(/\s+/g,' ').trim();return ALIAS[t]||t});
return a.slice(hi+1).filter(r=>typeof r[h.indexOf('NOME')]==='string'&&r[h.indexOf('NOME')].trim()).map(r=>{const o={};
F.forEach(([k,t])=>{let v=r[h.indexOf(k)];v=iso(v);if(v==null||/^#/.test(v))v='';if(typeof v==='string')v=v.trim();o[k]=v});return o})}
const chave=r=>String(r['CPF']||'').replace(/\D/g,'')||norm(r['NOME']);
function baixar(nome,txt,tipo){const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([txt],{type:tipo}));a.download=nome;a.click()}
