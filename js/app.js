// Formulário da procuração: valida os dados, monta a folha e gera PDF e Word.
{
/* ===== CONFIGURAÇÃO DO ESCRITÓRIO ===== */
const WHATSAPP = '554431010454';            // número do WhatsApp do escritório (55 + DDD + número) — CONFIRMAR
const CIDADE_ASSINATURA = 'Sarandi';         // cidade que aparece antes da data
const ASSINATURA_URL = 'https://procuracao-assinatura.jatolino.workers.dev';             // endereço do servidor da assinatura (pasta worker/); vazio esconde o botão "Assinar agora"
const TURNSTILE_SITEKEY = '';                // chave pública do Turnstile (anti-robô da Cloudflare); vazio desliga

/* advogados que podem ser outorgados. "sociedade": menção à sociedade unipessoal e nota de rodapé. */
const ADVOGADOS = {
  emerson: {curto: 'Dr. Emerson Rogério de Oliveira Farias', nome: 'EMERSON ROGÉRIO DE OLIVEIRA FARIAS', F: false, oab: '65.701', subsecao: 'Maringá/PR', email: 'emerson@emersonfarias.adv.br', sociedade: true},
  vanessa: {curto: 'Dra. Vanessa Moreti da Silva Marangoni', nome: 'VANESSA MORETI DA SILVA MARANGONI', F: true, oab: '132.792', subsecao: 'Maringá/PR', email: 'vanessamoreti@emersonfarias.adv.br'},
};
/* o escritório escolhe pelo link: ?adv=vanessa ou ?adv=ambos; sem nada, o Dr. Emerson */
const ESCOLHAS = {emerson: ['emerson'], vanessa: ['vanessa'], ambos: ['emerson', 'vanessa']};
const ESCRITORIO = 'com escritório profissional sito à Rua Castro Alves, n° 903 - Jardim Independência, na cidade e Comarca de Sarandi/PR, telefone: (44) 3101-0454, e-mail: ';
const EMAIL_ESCRITORIO = 'contato@emersonfarias.adv.br';

const $ = id => document.getElementById(id);
const UFS = 'AC AL AP AM BA CE DF ES GO MA MT MS MG PA PB PR PE PI RJ RN RS RO RR SC SP SE TO'.split(' ');
const MESES = ['janeiro','fevereiro','março','abril','maio','junho','julho','agosto','setembro','outubro','novembro','dezembro'];
const esc = s => String(s).replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const clean = s => String(s || '').replace(/\s+/g, ' ').trim();
const upper = s => clean(s).toLocaleUpperCase('pt-BR');

const pedido = String(new URLSearchParams(location.search).get('adv') || '').trim().toLowerCase();
const escolha = Object.hasOwn(ESCOLHAS, pedido) ? pedido : 'emerson';
const advs = ESCOLHAS[escolha].map(k => ({id: k, ...ADVOGADOS[k]}));
/* concordância do texto com quem foi escolhido */
const outorgados = (() => {
  const um = advs.length === 1, f = advs.every(a => a.F);
  return um ? {titulo: f ? 'OUTORGADA' : 'OUTORGADO', ADVOGADO: f ? 'sua advogada a outorgada' : 'seu advogado o outorgado', atuar: 'atuar', apresentar: 'apresentar', possa: 'possa'}
    : {titulo: f ? 'OUTORGADAS' : 'OUTORGADOS', ADVOGADO: f ? 'suas advogadas as outorgadas' : 'seus advogados os outorgados', atuar: 'atuarem', apresentar: 'apresentarem', possa: 'possam'};
})();
/* qualificação do advogado, depois do nome; "nota" marca onde vai a chamada da nota de rodapé */
const qualifAdv = (a, nota = '') => `${a.F ? 'advogada' : 'advogado'}, regularmente ${a.F ? 'inscrita' : 'inscrito'} na Ordem dos Advogados do Brasil sob n° ${a.oab} - Subseção de ${a.subsecao}${a.sociedade ? ', integrante de sociedade unipessoal de advocacia' + nota : ''}`;
if (escolha !== 'emerson') {
  $('advInfo').textContent = advs.length > 1 ? `Advogados que vão atuar: ${advs.map(a => a.curto).join(' e ')}.` : `${advs[0].F ? 'Advogada' : 'Advogado'} que vai atuar: ${advs[0].curto}.`;
  $('advInfo').hidden = false;
}

for (const s of document.querySelectorAll('select.uf')) s.innerHTML = UFS.map(u => `<option${u === s.dataset.def ? ' selected' : ''}>${u}</option>`).join('');

/* ---- modelo Word do escritório (gerado por tools/preparar_modelo.py) ---- */
const bgData = 'img/timbrado.png';
let zipTpl = null, docXml = '', stylesXml = '', relsXml = '', notasXml = '';
const ready = (async () => {
  const r = await fetch('modelo/procuracao.docx');
  if (!r.ok) throw new Error('modelo ' + r.status);
  zipTpl = await JSZip.loadAsync(await r.arrayBuffer());
  docXml = await zipTpl.file('word/document.xml').async('string');
  stylesXml = await zipTpl.file('word/styles.xml').async('string');
  relsXml = await zipTpl.file('word/_rels/document.xml.rels').async('string');
  notasXml = await zipTpl.file('word/footnotes.xml').async('string');
})();
ready.catch(() => { $('status').textContent = 'Não foi possível carregar o modelo. Verifique a conexão e recarregue a página.'; });

/* o segundo representante da empresa é uma cópia do primeiro, com os campos "rep2…" */
{
  const f2 = $('fsRep').cloneNode(false);
  f2.innerHTML = $('fsRep').innerHTML.replace(/(id|for|name|aria-labelledby)="(l-)?rep/g, '$1="$2rep2');
  f2.id = 'fsRep2'; $('rep2Box').append(f2);
}
const campo = (pre, id) => pre ? pre + id[0].toUpperCase() + id.slice(1) : id;

/* ---- máscaras ---- */
const digits = s => String(s).replace(/\D/g, '');
for (const id of ['cpf', 'repCpf', 'rep2Cpf']) $(id).addEventListener('input', e => { const d = digits(e.target.value).slice(0, 11); e.target.value = d.replace(/(\d{3})(\d)/, '$1.$2').replace(/(\d{3})(\d)/, '$1.$2').replace(/(\d{3})(\d{1,2})$/, '$1-$2'); });
for (const pre of ['', 'rep', 'rep2']) $(campo(pre, 'cep')).addEventListener('input', e => { const d = digits(e.target.value).slice(0, 8); e.target.value = d.length > 5 ? d.slice(0, 5) + '-' + d.slice(5) : d; if (d.length === 8) buscaCep(d, pre); });
$('nac').addEventListener('change', () => { $('nacOutraBox').hidden = $('nac').value !== 'outra'; });
for (const pre of ['rep', 'rep2']) {
  $(pre + 'Nac').addEventListener('change', () => { $(pre + 'NacOutraBox').hidden = $(pre + 'Nac').value !== 'outra'; });
  $(pre + 'MesmoEnd').addEventListener('change', () => { $(pre + 'End').hidden = $(pre + 'MesmoEnd').checked; });
}
$('semPai').addEventListener('change', () => { $('pai').disabled = $('semPai').checked; if ($('semPai').checked) $('pai').value = ''; });

/* CNPJ: 12 letras ou números (formato novo desde julho de 2026) e 2 dígitos verificadores */
const alfanum = s => String(s).toUpperCase().replace(/[^0-9A-Z]/g, '');
const fmtCnpj = s => alfanum(s).slice(0, 14).replace(/^(.{2})(.)/, '$1.$2').replace(/^(.{2}\..{3})(.)/, '$1.$2').replace(/^(.{2}\..{3}\..{3})(.)/, '$1/$2').replace(/^(.{2}\..{3}\..{3}\/.{4})(.)/, '$1-$2');
function cnpjOk(c) {
  c = alfanum(c); if (!/^[0-9A-Z]{12}\d{2}$/.test(c) || /^(.)\1+$/.test(c)) return false;
  for (const n of [12, 13]) { let s = 0; for (let i = 0; i < n; i++) s += (c.charCodeAt(i) - 48) * ((n - 1 - i) % 8 + 2); const r = s % 11; if (+c[n] !== (r < 2 ? 0 : 11 - r)) return false; }
  return true;
}
$('cnpj').addEventListener('input', e => {
  e.target.value = fmtCnpj(e.target.value);
  const c = alfanum(e.target.value);
  $('cnpjMsg').textContent = c.length === 14 && !cnpjOk(c) ? 'CNPJ inválido. Confira.' : '';
  if (cnpjOk(c)) buscaCnpj(c);
});

/* nomes que vêm em maiúsculas da consulta do CNPJ */
const titulo = s => clean(s).toLocaleLowerCase('pt-BR').replace(/(^|[\s\/-])(\p{L})/gu, (m, a, b) => a + b.toLocaleUpperCase('pt-BR')).replace(/ (De|Da|Do|Das|Dos|E) /g, m => m.toLowerCase()).replace(/(?<![\p{L}])(ii|iii|iv|vi|vii|viii|ix|xi|xii|xv)(?![\p{L}])/giu, m => m.toUpperCase());
let lastCnpj = '';
const preenchido = {};                                  // o que a consulta escreveu (não apaga o que a pessoa digitou)
async function buscaCnpj(c) {
  if (c === lastCnpj) return; lastCnpj = c;
  const m = $('cnpjMsg'); m.textContent = 'Buscando a empresa…';
  try {
    const r = await fetch(`https://brasilapi.com.br/api/cnpj/v1/${c}`);
    if (r.status === 404) { if (c === lastCnpj) m.textContent = 'CNPJ não encontrado na consulta. Preencha os dados à mão.'; return; }
    if (!r.ok) throw new Error('consulta ' + r.status);
    const j = await r.json();
    if (c !== lastCnpj) return;
    const tipo = clean(j.descricao_tipo_de_logradouro), rua = clean(j.logradouro), cep = digits(j.cep || '');
    const dados = {razao: clean(j.razao_social), logr: titulo(tipo && !rua.toUpperCase().startsWith(tipo.toUpperCase() + ' ') ? `${tipo} ${rua}` : rua), num: clean(j.numero), comp: titulo(j.complemento || ''), bairro: titulo(j.bairro || ''), cep: cep.length === 8 ? cep.slice(0, 5) + '-' + cep.slice(5) : '', cid: titulo(j.municipio || '')};
    if (!rua) dados.logr = '';
    for (const [id, v] of Object.entries(dados)) if (!clean($(id).value) || $(id).value === preenchido[id]) { $(id).value = v; preenchido[id] = v; }
    if (j.uf && UFS.includes(j.uf)) $('uf').value = j.uf;
    m.textContent = 'Empresa encontrada. Confira a razão social e o endereço.';
  } catch { if (c === lastCnpj) { lastCnpj = ''; m.textContent = 'Não consegui consultar agora. Preencha os dados à mão.'; } }
}

const lastCep = {};
async function buscaCep(d, pre) {
  if (d === lastCep[pre]) return; lastCep[pre] = d;
  const m = $(campo(pre, 'cepMsg')); m.textContent = 'Buscando endereço…';
  try {
    const r = await fetch(`https://viacep.com.br/ws/${d}/json/`); const j = await r.json();
    if (j.erro) { m.textContent = 'CEP não encontrado. Preencha o endereço à mão.'; return; }
    if (j.logradouro) $(campo(pre, 'logr')).value = j.logradouro;
    if (j.bairro) $(campo(pre, 'bairro')).value = j.bairro;
    if (j.localidade) $(campo(pre, 'cid')).value = j.localidade;
    if (j.uf) $(campo(pre, 'uf')).value = j.uf;
    m.textContent = 'Endereço preenchido. Confira e informe o número.'; $(campo(pre, 'num')).focus();
  } catch { m.textContent = ''; }
}

/* ---- para quem é: eu mesmo, menor de idade, pessoa sob tutela/curatela ou empresa ---- */
const marcado = nome => document.querySelector(`input[name=${nome}]:checked`).value;
const idade = iso => { if (!iso) return null; const [y, m, d] = iso.split('-').map(Number), h = new Date(); let a = h.getFullYear() - y; if (h.getMonth() + 1 < m || (h.getMonth() + 1 === m && h.getDate() < d)) a--; return a; };
const ehMenor = () => { const p = marcado('para'), a = idade($('nasc').value); return p === 'menor' || (p === 'tc' && a !== null && a < 18); };
/* parentesco ou função → [frase, é feminino] */
const RELACOES = {mae: ['por sua mãe', true], pai: ['por seu pai', false], tutor: ['por seu tutor', false], tutora: ['por sua tutora', true], curador: ['por seu curador', false], curadora: ['por sua curadora', true]};
const NOMES_REL = {mae: 'Mãe', pai: 'Pai', tutor: 'Tutor', tutora: 'Tutora', curador: 'Curador', curadora: 'Curadora'};
/* cargo de quem assina pela empresa → [masculino, feminino, nome na lista] */
const CARGOS = {socio: ['sócio administrador', 'sócia administradora', 'Sócio(a) administrador(a)'], admin: ['administrador', 'administradora', 'Administrador(a)'], diretor: ['diretor', 'diretora', 'Diretor(a)'], presidente: ['presidente', 'presidente', 'Presidente'], titular: ['titular', 'titular', 'Titular']};
const opcoes = lista => lista.map(([k, n]) => `<option value="${k}">${n}</option>`).join('');
let relAtual = '', eraEmpresa = false;
function ajustar() {
  const p = marcado('para'), emp = p === 'empresa', outro = p !== 'eu', menor = ehMenor(), a = idade($('nasc').value), dois = emp && $('temRep2').checked;
  $('repArea').hidden = !outro; $('tcBox').hidden = p !== 'tc';
  $('fsEmp').hidden = !emp; $('fsId').hidden = $('fsDoc').hidden = $('fsFil').hidden = emp;
  $('rep2Chk').hidden = !emp; $('rep2Box').hidden = !dois;
  $('civilBox').hidden = $('profBox').hidden = menor;
  $('rgOpt').hidden = !menor;
  $('legId').textContent = !outro ? 'Identificação' : p === 'menor' ? 'Dados do menor' : 'Dados da pessoa representada';
  $('nomeLbl').textContent = !outro ? 'Nome completo' : p === 'menor' ? 'Nome completo do menor' : 'Nome completo da pessoa representada';
  $('legEnd').textContent = emp ? 'Sede e contato' : 'Endereço e contato';
  $('emailLbl').textContent = emp ? 'E-mail da empresa' : 'E-mail';
  $('repLeg').textContent = emp ? (dois ? 'Primeiro representante' : 'Quem assina pela empresa') : p === 'menor' ? 'Pai ou mãe que representa' : 'Tutor(a) ou curador(a)';
  $('rep2Leg').textContent = 'Segundo representante';
  for (const pre of ['rep', 'rep2']) {
    $(pre + 'SexoBox').hidden = !emp;
    $(pre + 'RelLbl').textContent = emp ? 'Cargo' : 'Quem representa';
    $(pre + 'MesmoTxt').textContent = emp ? 'O representante mora no endereço da sede' : 'O representante mora no mesmo endereço';
  }
  if (relAtual !== p && outro) {
    relAtual = p;
    const lista = emp ? Object.entries(CARGOS).map(([k, c]) => [k, c[2]]) : (p === 'menor' ? ['mae', 'pai'] : ['curador', 'curadora', 'tutor', 'tutora']).map(k => [k, NOMES_REL[k]]);
    $('repRel').innerHTML = $('rep2Rel').innerHTML = opcoes(lista);
  }
  if (emp !== eraEmpresa) {                           // quem assina pela empresa em geral não mora na sede
    eraEmpresa = emp;
    for (const pre of ['rep', 'rep2']) { $(pre + 'MesmoEnd').checked = !emp; $(pre + 'End').hidden = !emp; }
  }
  const h = $('paraHint');
  h.hidden = !outro;
  h.textContent = emp ? 'Informe a empresa e quem assina por ela.'
    : p === 'tc' ? 'Informe a pessoa representada, quem a representa e a decisão judicial.'
    : a !== null && a < 18 ? (a < 16 ? 'Menor de 16 anos: será representado, e só o pai ou a mãe assina.' : 'De 16 a 18 anos: será assistido, e os dois assinam.')
    : 'Informe a data de nascimento do menor.';
  $('lgpdTxt').textContent = emp ? 'Sou representante legal da empresa e autorizo o uso destes dados pelo escritório para a representação, nos termos da LGPD (Lei 13.709/2018).'
    : outro ? 'Sou o representante legal e autorizo o uso destes dados pelo escritório para a representação, nos termos da LGPD (Lei 13.709/2018).'
    : 'Autorizo o uso destes dados pelo escritório para a minha representação, nos termos da LGPD (Lei 13.709/2018).';
}
$('temRep2').addEventListener('change', ajustar);
for (const r of document.querySelectorAll('input[name=para]')) r.addEventListener('change', () => {
  if (marcado('para') === 'tc') { const a = idade($('nasc').value); if (a !== null) document.querySelector(`input[name=tcModo][value=${a < 16 ? 'representado' : a < 18 ? 'assistido' : 'representado'}]`).checked = true; }
  ajustar();
});
$('nasc').addEventListener('change', () => { const a = idade($('nasc').value); if (marcado('para') === 'tc' && a !== null && a < 18) document.querySelector(`input[name=tcModo][value=${a < 16 ? 'representado' : 'assistido'}]`).checked = true; ajustar(); });
ajustar();

function cpfOk(c) {
  c = digits(c); if (c.length !== 11 || /^(\d)\1+$/.test(c)) return false;
  for (const n of [9, 10]) { let s = 0; for (let i = 0; i < n; i++) s += +c[i] * (n + 1 - i); if ((s * 10 % 11) % 10 !== +c[n]) return false; }
  return true;
}

/* ---- leitura e validação ---- */
/* prefixos dos representantes que entram na procuração */
const representantes = () => marcado('para') === 'eu' ? [] : marcado('para') === 'empresa' && $('temRep2').checked ? ['rep', 'rep2'] : ['rep'];
const LABELS = {nome:'Nome completo', civil:'Estado civil', prof:'Profissão', nasc:'Data de nascimento', natCid:'Cidade onde nasceu', cpf:'CPF', rg:'RG', rgOrg:'Órgão expedidor', mae:'Nome da mãe', pai:'Nome do pai', cep:'CEP', logr:'Rua / Avenida', num:'Número', bairro:'Bairro', cid:'Cidade', nacOutra:'Nacionalidade', email:'E-mail', lgpd:'Autorização LGPD', repNome:'Nome do representante', repCivil:'Estado civil do representante', repProf:'Profissão do representante', repCpf:'CPF do representante', repRg:'RG do representante', repRgOrg:'Órgão expedidor do representante', repNacOutra:'Nacionalidade do representante', repEmail:'E-mail do representante', repCep:'CEP do representante', repLogr:'Rua do representante', repNum:'Número do representante', repBairro:'Bairro do representante', repCid:'Cidade do representante', autos:'Número dos autos', vara:'Vara', comarca:'Comarca', razao:'Razão social', cnpj:'CNPJ'};
for (const [k, v] of Object.entries(LABELS)) if (k.startsWith('rep')) LABELS['rep2' + k.slice(3)] = v.replace('representante', 'segundo representante');
function validate() {
  const errs = [];
  document.querySelectorAll('.msg').forEach(n => n.remove());
  document.querySelectorAll('[aria-invalid]').forEach(n => n.removeAttribute('aria-invalid'));
  const bad = (id, msg) => { const el = $(id); el.setAttribute('aria-invalid', 'true'); const p = document.createElement('div'); p.className = 'msg'; p.textContent = msg; (el.type === 'checkbox' ? el.closest('label') : el).after(p); errs.push([id, msg]); };
  const para = marcado('para'), emp = para === 'empresa', menor = ehMenor(), reps = representantes();
  const obrig = emp ? ['cnpj', 'razao', 'cep', 'logr', 'num', 'bairro', 'cid']
    : ['nome', 'nasc', 'natCid', 'cpf', 'mae', 'cep', 'logr', 'num', 'bairro', 'cid', ...(menor ? [] : ['civil', 'prof', 'rg', 'rgOrg'])];
  for (const pre of reps) obrig.push(...['nome', 'civil', 'prof', 'cpf', 'rg', 'rgOrg', ...($(pre + 'MesmoEnd').checked ? [] : ['cep', 'logr', 'num', 'bairro', 'cid'])].map(id => campo(pre, id)));
  if (para === 'tc') obrig.push('autos', 'vara', 'comarca');
  for (const id of obrig) if (!clean($(id).value)) bad(id, 'Preencha este campo.');
  if (menor && clean($('rg').value) && !clean($('rgOrg').value)) bad('rgOrg', 'Informe o órgão expedidor do RG.');
  const emailRuim = id => clean($(id).value) && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(clean($(id).value));
  for (const pre of reps) {
    const v = id => clean($(pre + id).value);
    if ($(pre + 'Nac').value === 'outra' && !v('NacOutra')) bad(pre + 'NacOutra', 'Informe a nacionalidade.');
    if (v('Cpf') && !cpfOk(v('Cpf'))) bad(pre + 'Cpf', 'CPF inválido. Confira os números.');
    else if (v('Cpf') && !emp && digits(v('Cpf')) === digits($('cpf').value)) bad(pre + 'Cpf', 'O CPF do representante tem de ser diferente do CPF da pessoa representada.');
    else if (v('Cpf') && pre === 'rep2' && digits(v('Cpf')) === digits($('repCpf').value)) bad('rep2Cpf', 'Os dois representantes têm de ter CPFs diferentes.');
    if (emailRuim(pre + 'Email')) bad(pre + 'Email', 'E-mail inválido.');
    if (!$(pre + 'MesmoEnd').checked && v('Cep') && digits(v('Cep')).length !== 8) bad(pre + 'Cep', 'O CEP tem 8 números.');
  }
  if (emp) {
    if (clean($('cnpj').value) && !cnpjOk($('cnpj').value)) bad('cnpj', 'CNPJ inválido. Confira.');
  } else {
    if (!$('semPai').checked && !clean($('pai').value)) bad('pai', 'Preencha ou marque “Pai não consta no documento”.');
    if ($('nac').value === 'outra' && !clean($('nacOutra').value)) bad('nacOutra', 'Informe a nacionalidade.');
    if (clean($('cpf').value) && !cpfOk($('cpf').value)) bad('cpf', 'CPF inválido. Confira os números.');
  }
  if (clean($('cep').value) && digits($('cep').value).length !== 8) bad('cep', 'O CEP tem 8 números.');
  if (emailRuim('email')) bad('email', 'E-mail inválido.');
  const dn = emp ? '' : $('nasc').value; if (dn) {
    const y = +dn.slice(0, 4), a = idade(dn);
    if (y < 1900 || a < 0) bad('nasc', 'Data inválida.');
    else if (para === 'eu' && a < 18) bad('nasc', 'Menor de idade: no início do formulário, escolha “Um menor de idade”.');
    else if (para === 'menor' && a >= 18) bad('nasc', 'Já é maior de idade: no início do formulário, escolha “Para mim” ou “Tutela ou curatela”.');
    else if (para === 'tc' && /^tutor/.test($('repRel').value) && a >= 18) bad('nasc', 'A tutela é para menor de 18 anos. Para maior, escolha curador ou curadora.');
  }
  if (!$('lgpd').checked) bad('lgpd', 'Marque a autorização para continuar.');
  const sum = $('summary');
  if (errs.length) {
    sum.hidden = false;
    sum.innerHTML = `<b>Faltam ${errs.length === 1 ? '1 item' : errs.length + ' itens'}:</b><ul>${errs.map(([id]) => `<li>${esc(LABELS[id] || id)}</li>`).join('')}</ul>`;
    sum.focus(); sum.scrollIntoView({behavior: 'smooth', block: 'start'});
  } else sum.hidden = true;
  return !errs.length;
}

/* qualificação de uma pessoa; pre = '' (outorgante) ou 'rep' (representante) */
const civilTxt = (cv, F) => { const m = {solteir: 'solteir', casad: 'casad', divorciad: 'divorciad', viuv: 'viúv', separad: 'separad'}; return cv === 'uniao' ? 'convivente em união estável' : m[cv] + (F ? 'a' : 'o') + (cv === 'separad' ? ' judicialmente' : ''); };
const nacTxt = (pre, F) => $(campo(pre, 'nac')).value === 'br' ? (F ? 'brasileira' : 'brasileiro') : clean($(campo(pre, 'nacOutra')).value).toLowerCase();
const fmtCpf = v => digits(v).replace(/(\d{3})(\d{3})(\d{3})(\d{2})/, '$1.$2.$3-$4');
const endTxt = pre => { const v = id => clean($(campo(pre, id)).value), comp = v('comp'), cep = digits(v('cep')).replace(/(\d{5})(\d{3})/, '$1-$2'); return `${v('logr')}, nº ${v('num')}${comp ? ', ' + comp : ''}, ${v('bairro')}, CEP ${cep}, ${v('cid')}/${$(campo(pre, 'uf')).value}`; };
const docTxt = (pre, F, cpf) => { const rg = clean($(campo(pre, 'rg')).value), insc = F ? 'inscrita' : 'inscrito'; return (rg ? `${F ? 'portadora' : 'portador'} da Cédula de Identidade RG sob nº ${rg} expedida pela ${upper($(campo(pre, 'rgOrg')).value)}/${$(campo(pre, 'rgUf')).value} e ` : '') + `${insc} no CPF/MF sob nº ${cpf}`; };

/* qualificação do representante, a partir do nome; RF = texto no feminino */
function pessoaRep(pre, RF) {
  const v = id => clean($(campo(pre, id)).value), cpf = fmtCpf(v('cpf')), email = v('email').toLowerCase();
  return {nome: upper(v('nome')), cpf,
    qualif: `, ${nacTxt(pre, RF)}, ${civilTxt(v('civil'), RF)}, ${v('prof').toLowerCase()}, ${docTxt(pre, RF, cpf)}${email ? ', endereço eletrônico (e-mail): ' + email : ''}, residente e ${RF ? 'domiciliada' : 'domiciliado'} à ${endTxt($(campo(pre, 'mesmoEnd')).checked ? '' : pre)}`};
}

/* empresa: o texto é sempre "a outorgante"; assinam o representante ou os dois representantes */
function dadosEmpresa() {
  const nome = upper($('razao').value), cpf = fmtCnpj($('cnpj').value), email = clean($('email').value).toLowerCase();
  const reps = representantes().map((pre, i) => {
    const RF = marcado(pre + 'Sexo') === 'F', cargo = CARGOS[$(pre + 'Rel').value][RF ? 1 : 0], p = pessoaRep(pre, RF);
    return {nome: p.nome, cpf: p.cpf, cargo, antes: `${i ? '; e' : ', neste ato representada'} por ${RF ? 'sua' : 'seu'} ${cargo}, `, depois: p.qualif};
  });
  reps[reps.length - 1].depois += '.';
  return {F: true, nome, cpf, modo: 'empresa', reps,
    qualif: `, pessoa jurídica de direito privado, inscrita no CNPJ/MF sob nº ${cpf}, com sede à ${endTxt('')}${email ? ', e-mail ' + email : ''}`,
    assinam: reps.map(r => ({nome: r.nome, cpf: r.cpf, papel: `${r.cargo} de ${nome}`}))};
}

/* pessoa física: a própria, menor de idade ou sob tutela/curatela */
function dadosPessoa() {
  const F = marcado('sexo') === 'F';
  const g = w => F ? w.replace(/o$/, 'a') : w;               // nascido → nascida
  const para = marcado('para'), menor = ehMenor(), anos = idade($('nasc').value);
  const modo = para === 'eu' ? '' : para === 'menor' ? (anos < 16 ? 'representado' : 'assistido') : marcado('tcModo');
  const [y, m, d] = $('nasc').value.split('-');
  const cpf = fmtCpf($('cpf').value), nome = upper($('nome').value);
  const pai = $('semPai').checked ? '' : upper($('pai').value), mae = upper($('mae').value);
  const email = clean($('email').value).toLowerCase();
  const condicao = menor ? `menor ${anos < 16 ? 'impúbere' : 'púbere'}` : `${civilTxt($('civil').value, F)}, ${clean($('prof').value).toLowerCase()}`;
  const qualif = `, ${nacTxt('', F)}, ${condicao}, ${g('nascido')} em ${d}/${m}/${y} em ${clean($('natCid').value)}/${$('natUf').value}, ${docTxt('', F, cpf)}, ${g('filho')} de ${pai ? pai + ' e ' + mae : mae}${email ? ', endereço eletrônico (e-mail): ' + email : ''}, residente e ${g('domiciliado')} à ${endTxt('')}`;

  const reps = [];
  if (modo) {
    const [frase, RF] = RELACOES[$('repRel').value], p = pessoaRep('rep', RF);
    const judicial = para === 'tc' ? `, ${RF ? 'nomeada' : 'nomeado'} nos autos nº ${clean($('autos').value)}, da ${clean($('vara').value)} da Comarca de ${clean($('comarca').value)}` : '';
    reps.push({nome: p.nome, cpf: p.cpf, antes: `, neste ato ${g(modo)} ${frase}, `, depois: `${p.qualif}${judicial}.`});
  }
  const rep = reps[0];
  const assinam = !modo ? [{nome, cpf}]
    : modo === 'representado' ? [{nome: rep.nome, cpf: rep.cpf, papel: `representante legal de ${nome}`}]
    : [{nome, cpf}, {nome: rep.nome, cpf: rep.cpf, papel: `assistente de ${nome}`}];
  return {F, nome, cpf, qualif: modo ? qualif : qualif + '.', reps, modo, assinam};
}

function readData() {
  const dados = marcado('para') === 'empresa' ? dadosEmpresa() : dadosPessoa();
  const hoje = new Date(), F = dados.F;
  return {...dados, data: `${hoje.getDate()} de ${MESES[hoje.getMonth()]} de ${hoje.getFullYear()}`,
    o: F ? 'a' : 'o', do: F ? 'da' : 'do', lo: F ? 'la' : 'lo'};
}

/* CPF e CNPJ não podem ser cortados no hífen, no fim da linha */
const DOC_NUM = /(\d{3}\.\d{3}\.\d{3}|[0-9A-Z]{2}\.[0-9A-Z]{3}\.[0-9A-Z]{3}\/[0-9A-Z]{4})-(\d{2})/g;
const inteiro = s => esc(s).replace(DOC_NUM, '<span class="nq">$&</span>');
const inteiroDocx = s => esc(s).replace(DOC_NUM, '$1</w:t><w:noBreakHyphen/><w:t xml:space="preserve">$2');

/* ---- a folha, igual ao modelo ---- */
function sheetHTML(D) {
  const o = esc(D.o), d_ = esc(D.do), lo = esc(D.lo);
  return `<img class="bg" src="${bgData}" alt="">
  <div class="tx">
    <p class="c"><b>PROCURAÇÃO <i>“AD-JUDICIA ET EXTRA”</i></b></p><div class="gap"></div>
    <p class="tit"><b>OUTORGANTE</b></p>
    <p><b>${esc(D.nome)}</b>${inteiro(D.qualif)}${D.reps.map(r => `${esc(r.antes)}<b>${esc(r.nome)}</b>${inteiro(r.depois)}`).join('')}</p><div class="gap"></div>
    <p class="tit"><b>${outorgados.titulo}</b></p>
    ${advs.map(a => `<p><b>${esc(a.nome)},</b> ${qualifAdv(a, '<sup>1</sup>')}, e-mail: <a>${esc(a.email)}</a>, ${ESCRITORIO}<a>${EMAIL_ESCRITORIO}</a>.</p>`).join('')}<div class="gap"></div>
    <p class="tit"><b>PODERES:</b></p>
    <p>Pelo presente instrumento particular mandato, ${o} outorgante nomeia e constitui ${outorgados.ADVOGADO}, a quem confere poderes, inerentes ao bom e fiel cumprimento deste, para o foro em geral, com a cláusula <i>“ad-judicia”</i> e <i>“et-extra”</i>, para ${outorgados.atuar} a seu favor onde com esta se ${outorgados.apresentar}, defendendo os interesses e direitos ${d_} outorgante e ${outorgados.possa} realizar todos os atos que se fizerem necessários para seu regular desenvolvimento e execução, conforme estipulado no artigo 105 do CPC, em qualquer processo administrativo ou judicial onde ${o} outorgante figure como réu, assistente, opoente ou de qualquer forma interessada, podendo propor as ações competentes e defendê-${lo} nas contrárias, ínsitas ao Direito Público, Privado ou Difuso/Misto, usando dos recursos legais e acompanhando-os.</p>
    <p>Confere-lhes, ainda, <b>poderes especiais</b> (art. 105, <i>caput, in fine,</i> CPC) para: receber citação, requerer, alegar e assinar o que convier, arrolar, inquirir e reinquirir testemunhas, fazer defesas orais e escritas, interpor recursos, firmar acordos, desistir, transigir, confessar, renunciar ao direito em que se funda a ação, propor e ratificar queixas ou representações criminais (art. 44 do CPP), receber notificações, firmar compromissos, receber, passar e dar quitações, requerer busca e apreensões, produzir todas e quaisquer espécies de provas, requerer certidões, assinar declarações – inclusive declaração de hipossuficiência -, compromissos e termos de inventariante, promover o levantamento e restituição de quaisquer valores depositados - inclusive os depositados a título de fiança - , podendo para o bom e fiel desempenho deste, praticar todos os atos necessários, como representar ${o} outorgante perante órgãos privados ou públicos sejam eles, Federais, Estaduais ou Municipais, e inclusive substabelecer, com ou sem reserva de poderes.</p><div class="gap"></div>
    <div class="assin">
    <p>${esc(CIDADE_ASSINATURA)}, ${esc(D.data)}.</p><div class="gap"></div><div class="gap"></div>
    ${D.assinam.map(a => `<p class="c"><b>${esc(a.nome)}</b></p>
    <p class="c"><b>CPF ${inteiro(a.cpf)}</b></p>${a.papel ? `<p class="c">${esc(a.papel)}</p>` : ''}`).join('<div class="gap"></div><div class="gap"></div>')}
    </div>
  </div>
  ${advs.some(a => a.sociedade) ? '<div class="fn"><sup>1</sup> EMERSON ROGÉRIO FARIAS – SOCIEDADE UNIPESSOAL DE ADVOCACIA, inscrito na OAB/PR sob nº 8.472 e no CNPJ/MF sob nº 32.736.293/0001-66.</div>' : ''}`;
}

const fontsReady = () => Promise.all(['400 14.67px "EB Garamond"','700 14.67px "EB Garamond"','italic 400 14.67px "EB Garamond"','italic 700 14.67px "EB Garamond"'].map(f => document.fonts.load(f, 'Ação'))).catch(() => {});
/* ---- laudas: o papel timbrado (1ª folha) se repete em todas ---- */
const LIMITE_SEM_NOTA = 1012;                      // fim da área de texto, logo acima da linha do rodapé
const limite = sh => { const fn = sh.querySelector('.fn'); return fn ? fn.offsetTop - 12 : LIMITE_SEM_NOTA; };
const fim = (sh, el) => sh.querySelector('.tx').offsetTop + el.offsetTop + el.offsetHeight;

/* se o texto crescer (nomes e endereços longos), reduz levemente a letra para manter tudo numa lauda (mínimo 10 pt) */
function fitSheet(sh) {
  const tx = sh.querySelector('.tx'), cabe = () => fim(sh, tx.lastElementChild) <= limite(sh);
  let fs = 14.67; tx.style.fontSize = '';
  while (!cabe() && fs > 13.4) { fs -= 0.2; tx.style.fontSize = fs + 'px'; }
  if (cabe()) return true;
  tx.style.fontSize = ''; return false;              // não coube: volta aos 11 pt e usa outra lauda
}

/* divide um parágrafo na última linha que cabe até "lim"; devolve a parte que vai para a lauda seguinte */
const estilo = el => el.ownerDocument.defaultView.getComputedStyle(el);
function dividir(sh, p, lim) {
  const topo = sh.getBoundingClientRect().top, linha = parseFloat(estilo(p).lineHeight);
  const walker = p.ownerDocument.createTreeWalker(p, NodeFilter.SHOW_TEXT), cortes = [];
  while (walker.nextNode()) for (const m of walker.currentNode.data.matchAll(/ +/g)) cortes.push([walker.currentNode, m.index + m[0].length]);
  const r = p.ownerDocument.createRange();
  const cabe = ([n, o]) => { r.setStart(p, 0); r.setEnd(n, o); return [...r.getClientRects()].every(q => q.bottom - topo <= lim); };
  let a = 0, b = cortes.length - 1, k = -1;
  while (a <= b) { const m = (a + b) >> 1; if (cabe(cortes[m])) { k = m; a = m + 1; } else b = m - 1; }
  if (k < 0) return null;
  r.setStart(...cortes[k]); r.setEnd(p, p.childNodes.length);
  const resto = p.cloneNode(false); resto.append(r.extractContents());
  if (p.offsetHeight < 1.5 * linha) { p.append(...resto.childNodes); return null; }   // sobraria uma linha só
  p.classList.add('cortado');
  return resto;
}

function paginar(primeira) {
  const folhas = [primeira];
  for (let sh = primeira; folhas.length < 4;) {
    const tx = sh.querySelector('.tx'), kids = [...tx.children], lim = limite(sh);
    let i = kids.findIndex(el => fim(sh, el) > lim);
    if (i < 0) break;
    let alvo = lim;
    // a assinatura nunca fica sozinha: leva junto as últimas linhas do texto
    if (kids[i].classList.contains('assin') || (kids[i].classList.contains('gap') && kids[i + 1]?.classList.contains('assin'))) {
      let j = i - 1; while (j >= 0 && !kids[j].matches('p:not(.tit)')) j--;
      if (j >= 0) { i = j; alvo = Math.min(lim, fim(sh, kids[j]) - 3 * parseFloat(estilo(kids[j]).lineHeight)); }
    }
    const resto = kids[i].matches('p:not(.tit):not(.c)') ? dividir(sh, kids[i], alvo) : null;
    if (!resto) while (i > 1 && kids[i - 1].classList.contains('tit')) i--;           // título não fica no pé da página
    const nova = sh.ownerDocument.createElement('div'); nova.className = 'sheet';
    nova.innerHTML = `<img class="bg" src="${bgData}" alt=""><div class="tx"></div>`;
    sh.after(nova);
    const ntx = nova.querySelector('.tx');
    if (resto) ntx.append(resto, ...kids.slice(i + 1)); else ntx.append(...kids.slice(i));
    while (ntx.firstElementChild?.classList.contains('gap')) ntx.firstElementChild.remove();
    folhas.push(nova); sh = nova;
  }
  return folhas;
}

const emLaudas = sh => fitSheet(sh) ? [sh] : paginar(sh);

/* folha inteira, ainda sem dividir, fora da tela; quem chama remove o "box" depois */
function folhaInteira(D) {
  const box = document.createElement('div'); $('render').appendChild(box);
  box.innerHTML = `<div class="sheet">${sheetHTML(D)}</div>`;
  return box;
}
/* monta as laudas fora da tela (sem escala), para a prévia */
function montar(D) {
  const box = folhaInteira(D);
  return {box, folhas: emLaudas(box.firstChild)};
}

/* ---- arquivos ---- */
let D = null, pdfJob = null;
const fileBase = () => 'Procuracao - ' + D.nome.replace(/[\\/:*?"<>|]/g, '').slice(0, 80);

async function makePdf() {
  await fontsReady();
  const box = folhaInteira(D);
  try {
    await Promise.all([...box.querySelectorAll('img')].map(im => new Promise(r => { im.complete ? r() : (im.onload = im.onerror = r); })));
    const pdf = new jspdf.jsPDF({unit: 'mm', format: 'a4', compress: true});
    pdf.setProperties({title: 'Procuração — ' + D.nome, author: 'Emerson Rogério Farias Advogados Associados'});
    // As laudas são divididas dentro da cópia que o html2canvas desenha: alguns celulares aumentam a letra
    // na tela, e medir num lugar e desenhar em outro cortava a página no lugar errado.
    for (let n = 0, total = 1; n < total; n++) {
      const canvas = await html2canvas(box.firstChild, {scale: 2.5, backgroundColor: '#ffffff', logging: false,
        onclone: (doc, folha) => {
          const folhas = emLaudas(folha);
          total = folhas.length;
          if (n) folha.replaceChildren(...folhas[n].childNodes);          // desenha a lauda n no lugar da primeira
        }});
      if (n) pdf.addPage();
      pdf.addImage(canvas.toDataURL('image/jpeg', 0.9), 'JPEG', 0, 0, 210, 297);
    }
    return pdf.output('blob');
  } finally { box.remove(); }
}

/* assinaturas no Word: repete os parágrafos "nome" e "CPF" do modelo para cada pessoa que assina */
function assinaturasDocx(xml) {
  const ps = [...xml.matchAll(/<w:p[ >](?:(?!<w:p[ >]).)*?<\/w:p>/gs)].map(m => m[0]);
  const pCpf = ps.find(p => p.includes('CPF {{CPF}}')), pNome = ps[ps.indexOf(pCpf) - 1];
  if (!pCpf || !pNome || !pNome.includes('{{NOME}}')) throw new Error('modelo sem os marcadores da assinatura');
  const junto = p => p.includes('<w:keepNext/>') ? p : p.includes('<w:pPr>') ? p.replace(/(<w:pPr>(?:<w:pStyle [^>]*\/>)?)/, '$1<w:keepNext/>') : p.replace(/^(<w:p[^>]*>)/, '$1<w:pPr><w:keepNext/></w:pPr>');
  const vazio = junto(pCpf.replace(/<w:r[ >].*<\/w:r>/s, ''));
  const blocos = D.assinam.map((a, i) => {
    const ultimo = i === D.assinam.length - 1;
    const linhas = [junto(pNome).replace('{{NOME}}', () => esc(a.nome)), pCpf.replace('{{CPF}}', () => inteiroDocx(a.cpf))];
    if (a.papel) linhas.push(pCpf.replace('CPF {{CPF}}', () => esc(a.papel)).replace(/<w:b\/>/g, ''));
    return linhas.map((p, j) => ultimo && j === linhas.length - 1 ? p : junto(p)).join('');
  });
  if (D.assinam.length > 1) {                    // duas assinaturas: menos linhas em branco
    const antes = ps[ps.indexOf(pNome) - 1];
    if (antes && !antes.includes('<w:t')) xml = xml.replace(antes + pNome, () => pNome);
  }
  return xml.replace(pNome + pCpf, () => blocos.join(D.assinam.length > 1 ? vazio : vazio + vazio));
}

/* outorgado no Word: o parágrafo do Dr. Emerson é o do modelo; os demais copiam o formato dele */
function advogadosDocx(xml) {
  const modelo = [...xml.matchAll(/<w:p[ >](?:(?!<w:p[ >]).)*?<\/w:p>/gs)].map(m => m[0]).find(p => p.includes(ADVOGADOS.emerson.nome));
  if (!modelo) throw new Error('modelo sem o parágrafo do outorgado');
  const ppr = (modelo.match(/<w:pPr>.*?<\/w:pPr>/s) || [''])[0], contato = [...modelo.matchAll(/<w:hyperlink r:id="(\w+)"/g)][1][1];
  const fonte = '<w:rFonts w:ascii="Garamond" w:hAnsi="Garamond"/>';
  const run = (t, extra = '') => `<w:r><w:rPr>${fonte}${extra}</w:rPr><w:t xml:space="preserve">${t}</w:t></w:r>`;
  const link = (id, t) => `<w:hyperlink r:id="${id}" w:history="1"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/>${fonte}</w:rPr><w:t>${t}</w:t></w:r></w:hyperlink>`;
  const paragrafos = advs.map(a => a.id === 'emerson' ? modelo
    : `<w:p>${ppr}${run(esc(a.nome) + ', ', '<w:b/><w:bCs/>')}${run(esc(qualifAdv(a)) + ', e-mail: ')}${link('rIdAdv' + a.id, esc(a.email))}${run(', ' + ESCRITORIO)}${link(contato, EMAIL_ESCRITORIO)}${run('.')}</w:p>`);
  return xml.replace(modelo, () => paragrafos.join(''));
}
const relsDocx = () => relsXml.replace('</Relationships>', () => advs.filter(a => a.id !== 'emerson').map(a => `<Relationship Id="rIdAdv${a.id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="mailto:${esc(a.email)}" TargetMode="External"/>`).join('') + '</Relationships>');

async function makeDocx() {
  const xe = s => esc(s);
  let qualif = inteiroDocx(D.qualif);
  const run = negrito => `<w:r><w:rPr><w:rFonts w:ascii="Garamond" w:hAnsi="Garamond"/>${negrito ? '<w:b/>' : ''}</w:rPr><w:t xml:space="preserve">`;
  for (const r of D.reps) qualif += `${xe(r.antes)}</w:t></w:r>${run(true)}${xe(r.nome)}</w:t></w:r>${run(false)}${inteiroDocx(r.depois)}`;
  const base = advogadosDocx(docXml).replace('{{OUTORGADO}}', outorgados.titulo).replace('{{ADVOGADO}}', outorgados.ADVOGADO)
    .replace('{{atuar}}', outorgados.atuar).replace('{{apresentar}}', outorgados.apresentar).replace('{{possa}}', outorgados.possa);
  const xml = assinaturasDocx(base).replaceAll('{{NOME}}', () => xe(D.nome)).replace('{{QUALIF}}', () => qualif).replace('{{DATA}}', () => xe(D.data))
    .replaceAll('{{o}}', D.o).replaceAll('{{do}}', D.do).replaceAll('{{lo}}', D.lo).replace('Sarandi, ', () => xe(CIDADE_ASSINATURA) + ', ');
  zipTpl.file('word/document.xml', xml);
  zipTpl.file('word/_rels/document.xml.rels', relsDocx());
  zipTpl.file('word/footnotes.xml', advs.some(a => a.sociedade) ? notasXml : notasXml.replace(/<w:footnote [^>]*w:id="1"[^>]*>.*?<\/w:footnote>/s, ''));
  // com duas assinaturas ou dois advogados, letra e entrelinha um pouco menores (estilo Normal) para caber melhor
  zipTpl.file('word/styles.xml', D.assinam.length > 1 || advs.length > 1 ? stylesXml.replace(/<w:style [^>]*w:styleId="Normal".*?<\/w:style>/s, st => st.replace('w:line="276"', 'w:line="252"').replace(/(<w:sz(Cs)? w:val=")22"/g, (m, pre) => pre + '21"')) : stylesXml);
  return zipTpl.generateAsync({type: 'blob', compression: 'DEFLATE', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'});
}

async function save(blob, name) {
  const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name;
  document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 5000);
  return true;
}
const status = t => { $('status').textContent = t; };
async function busy(btn, label, fn) {
  const old = btn.textContent; btn.disabled = true; btn.textContent = label;
  try { await fn(); } catch (e) { console.error(e); status('Algo deu errado ao gerar o arquivo. Tente de novo.'); }
  finally { btn.disabled = false; btn.textContent = old; }
}

/* ---- prévia em escala ---- */
const fit = () => { const w = $('prevwrap').clientWidth, k = w / 794, n = $('prev').children.length || 1; $('prev').style.transform = `scale(${k})`; $('prevwrap').style.height = ((1123 * n + 24 * (n - 1)) * k) + 'px'; };
const ro = new ResizeObserver(fit); ro.observe($('prevwrap'));

$('f').addEventListener('submit', async e => {
  e.preventDefault();
  if (!validate()) return;
  await ready;
  D = readData();
  await fontsReady();
  const {box, folhas} = montar(D);
  $('prev').replaceChildren(...folhas); box.remove();
  $('step1').hidden = true; $('step2').hidden = false; $('after').hidden = true; status('');
  $('links').hidden = true; $('sign').disabled = false;
  if (ASSINATURA_URL) $('signNote').textContent = 'A procuração vai para o Autentique, a plataforma de assinatura eletrônica do escritório. ' + (D.assinam.length > 1 ? 'São duas assinaturas: cada pessoa recebe o seu link.' : D.modo === 'empresa' ? 'Quem assina é o representante da empresa, em seguida, pelo celular.' : D.modo === 'representado' ? 'Quem assina é o representante, em seguida, pelo celular.' : 'Você assina em seguida pelo celular.');
  fit(); window.scrollTo({top: 0, behavior: 'smooth'}); $('step2').querySelector('h2').focus?.();
  pdfJob = makePdf(); pdfJob.catch(() => {});        // prepara o PDF enquanto a pessoa lê
});
$('back').addEventListener('click', () => { $('step2').hidden = true; $('step1').hidden = false; window.scrollTo({top: 0}); });

$('send').addEventListener('click', () => busy($('send'), 'Preparando o PDF…', async () => {
  const blob = await pdfJob, name = fileBase() + '.pdf';
  const file = new File([blob], name, {type: 'application/pdf'});
  if (navigator.canShare && navigator.canShare({files: [file]})) {
    try { await navigator.share({files: [file], title: 'Procuração', text: 'Olá! Segue minha procuração preenchida.'}); status('Enviado. Obrigado!'); return; }
    catch (err) { if (err.name === 'AbortError') return; }
  }
  if (await save(blob, name)) {
    $('wa').href = `https://wa.me/${WHATSAPP}?text=${encodeURIComponent('Olá! Preenchi a procuração e vou enviar o PDF em seguida.')}`;
    $('after').hidden = false; $('after').scrollIntoView({behavior: 'smooth', block: 'center'});
  }
}));
/* ---- assinatura eletrônica pelo Autentique (servidor em worker/) ---- */
let tsToken = '', tsWidget = null;
if (ASSINATURA_URL) {
  $('sign').hidden = false; $('signNote').hidden = false; $('lgpdAut').hidden = false; $('send').classList.add('sec');
  $('step2').querySelector('.note').textContent = 'Se preferir enviar pelo WhatsApp, o escritório manda depois o link para você assinar eletronicamente pelo celular.';
  if (TURNSTILE_SITEKEY) {
    window.__tsLoad = () => { tsWidget = turnstile.render('#ts', {sitekey: TURNSTILE_SITEKEY, language: 'pt-br', callback: t => { tsToken = t; }, 'expired-callback': () => { tsToken = ''; }}); };
    const s = document.createElement('script'); s.src = 'https://challenges.cloudflare.com/turnstile/v0/api.js?render=explicit&onload=__tsLoad'; s.async = true; document.head.appendChild(s);
  }
}
const tsReset = () => { if (tsWidget !== null && window.turnstile) { turnstile.reset(tsWidget); tsToken = ''; } };
/* duas assinaturas (menor assistido ou dois representantes): um link para cada pessoa, sem sair do app */
function mostrarLinks(links) {
  $('links').innerHTML = `<p><b>Documento criado. Faltam ${links.length} assinaturas</b>, cada pessoa pelo seu link:</p>` + links.map(l =>
    `<p><a class="btn" href="${esc(l.link)}" target="_blank" rel="noopener">Assinar: ${esc(l.nome)}</a>
     <a class="link" href="https://wa.me/?text=${encodeURIComponent('Segue o link para assinar a procuração (' + l.nome + '): ' + l.link)}" target="_blank" rel="noopener">Mandar este link pelo WhatsApp</a></p>`).join('');
  $('links').hidden = false; $('links').scrollIntoView({behavior: 'smooth', block: 'center'});
}
$('sign').addEventListener('click', () => busy($('sign'), 'Preparando a assinatura…', async () => {
  if (TURNSTILE_SITEKEY && !tsToken) { status('Aguarde a verificação de segurança logo abaixo e toque de novo.'); return; }
  const fd = new FormData();
  fd.append('pdf', await pdfJob, 'procuracao.pdf'); fd.append('nome', D.nome); fd.append('cpf', D.cpf);
  if (D.modo) { fd.append('modo', D.modo); D.reps.forEach((r, i) => { const pre = i ? 'rep2' : 'rep'; fd.append(pre + 'Nome', r.nome); fd.append(pre + 'Cpf', r.cpf); }); }
  if (tsToken) fd.append('turnstile', tsToken);
  let r, j = {};
  try { r = await fetch(ASSINATURA_URL.replace(/\/$/, '') + '/assinar', {method: 'POST', body: fd}); j = await r.json().catch(() => ({})); }
  catch { status('Sem conexão com o serviço de assinatura. Verifique a internet ou envie pelo WhatsApp.'); tsReset(); return; }
  if (!r.ok || !j.link) { status(j.erro || 'Não foi possível preparar a assinatura. Envie pelo WhatsApp.'); tsReset(); return; }
  if (j.links && j.links.length > 1) { mostrarLinks(j.links); status(''); setTimeout(() => { $('sign').disabled = true; }, 0); return; }   // evita criar outro documento
  status('Abrindo a assinatura…');
  location.assign(j.link);
}));

$('pdf').addEventListener('click', () => busy($('pdf'), 'Gerando PDF…', async () => { if (await save(await pdfJob, fileBase() + '.pdf')) status('PDF salvo.'); }));
$('docx').addEventListener('click', () => busy($('docx'), 'Gerando Word…', async () => { if (await save(await makeDocx(), fileBase() + '.docx')) status('Arquivo Word salvo.'); }));
}
