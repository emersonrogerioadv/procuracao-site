// Formulário da procuração: valida os dados, monta a folha e gera PDF e Word.
{
/* ===== CONFIGURAÇÃO DO ESCRITÓRIO ===== */
const WHATSAPP = '554431010454';            // número do WhatsApp do escritório (55 + DDD + número) — CONFIRMAR
const CIDADE_ASSINATURA = 'Sarandi';         // cidade que aparece antes da data
const ASSINATURA_URL = 'https://procuracao-assinatura.jatolino.workers.dev';             // endereço do servidor da assinatura (pasta worker/); vazio esconde o botão "Assinar agora"
const TURNSTILE_SITEKEY = '';                // chave pública do Turnstile (anti-robô da Cloudflare); vazio desliga

const $ = id => document.getElementById(id);
const UFS = 'AC AL AP AM BA CE DF ES GO MA MT MS MG PA PB PR PE PI RJ RN RS RO RR SC SP SE TO'.split(' ');
const MESES = ['janeiro','fevereiro','março','abril','maio','junho','julho','agosto','setembro','outubro','novembro','dezembro'];
const esc = s => String(s).replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const clean = s => String(s || '').replace(/\s+/g, ' ').trim();
const upper = s => clean(s).toLocaleUpperCase('pt-BR');

for (const s of document.querySelectorAll('select.uf')) s.innerHTML = UFS.map(u => `<option${u === s.dataset.def ? ' selected' : ''}>${u}</option>`).join('');

/* ---- modelo Word do escritório (gerado por tools/preparar_modelo.py) ---- */
const bgData = 'img/timbrado.png';
let zipTpl = null, docXml = '';
const ready = (async () => {
  const r = await fetch('modelo/procuracao.docx');
  if (!r.ok) throw new Error('modelo ' + r.status);
  zipTpl = await JSZip.loadAsync(await r.arrayBuffer());
  docXml = await zipTpl.file('word/document.xml').async('string');
})();
ready.catch(() => { $('status').textContent = 'Não foi possível carregar o modelo. Verifique a conexão e recarregue a página.'; });

/* ---- máscaras ---- */
const digits = s => String(s).replace(/\D/g, '');
$('cpf').addEventListener('input', e => { const d = digits(e.target.value).slice(0, 11); e.target.value = d.replace(/(\d{3})(\d)/, '$1.$2').replace(/(\d{3})(\d)/, '$1.$2').replace(/(\d{3})(\d{1,2})$/, '$1-$2'); });
$('cep').addEventListener('input', e => { const d = digits(e.target.value).slice(0, 8); e.target.value = d.length > 5 ? d.slice(0, 5) + '-' + d.slice(5) : d; if (d.length === 8) buscaCep(d); });
$('nac').addEventListener('change', () => { $('nacOutraBox').hidden = $('nac').value !== 'outra'; });
$('semPai').addEventListener('change', () => { $('pai').disabled = $('semPai').checked; if ($('semPai').checked) $('pai').value = ''; });

let lastCep = '';
async function buscaCep(d) {
  if (d === lastCep) return; lastCep = d;
  const m = $('cepMsg'); m.textContent = 'Buscando endereço…';
  try {
    const r = await fetch(`https://viacep.com.br/ws/${d}/json/`); const j = await r.json();
    if (j.erro) { m.textContent = 'CEP não encontrado. Preencha o endereço à mão.'; return; }
    if (j.logradouro) $('logr').value = j.logradouro;
    if (j.bairro) $('bairro').value = j.bairro;
    if (j.localidade) $('cid').value = j.localidade;
    if (j.uf) $('uf').value = j.uf;
    m.textContent = 'Endereço preenchido. Confira e informe o número.'; $('num').focus();
  } catch { m.textContent = ''; }
}

function cpfOk(c) {
  c = digits(c); if (c.length !== 11 || /^(\d)\1+$/.test(c)) return false;
  for (const n of [9, 10]) { let s = 0; for (let i = 0; i < n; i++) s += +c[i] * (n + 1 - i); if ((s * 10 % 11) % 10 !== +c[n]) return false; }
  return true;
}

/* ---- leitura e validação ---- */
const LABELS = {nome:'Nome completo', civil:'Estado civil', prof:'Profissão', nasc:'Data de nascimento', natCid:'Cidade onde nasceu', cpf:'CPF', rg:'RG', rgOrg:'Órgão expedidor', mae:'Nome da mãe', pai:'Nome do pai', cep:'CEP', logr:'Rua / Avenida', num:'Número', bairro:'Bairro', cid:'Cidade', nacOutra:'Nacionalidade', email:'E-mail', lgpd:'Autorização LGPD'};
function validate() {
  const errs = [];
  document.querySelectorAll('.msg').forEach(n => n.remove());
  document.querySelectorAll('[aria-invalid]').forEach(n => n.removeAttribute('aria-invalid'));
  const bad = (id, msg) => { const el = $(id); el.setAttribute('aria-invalid', 'true'); const p = document.createElement('div'); p.className = 'msg'; p.textContent = msg; (el.type === 'checkbox' ? el.closest('label') : el).after(p); errs.push([id, msg]); };
  for (const id of ['nome','civil','prof','nasc','natCid','cpf','rg','rgOrg','mae','cep','logr','num','bairro','cid']) if (!clean($(id).value)) bad(id, 'Preencha este campo.');
  if (!$('semPai').checked && !clean($('pai').value)) bad('pai', 'Preencha ou marque “Pai não consta no documento”.');
  if ($('nac').value === 'outra' && !clean($('nacOutra').value)) bad('nacOutra', 'Informe a nacionalidade.');
  if (clean($('cpf').value) && !cpfOk($('cpf').value)) bad('cpf', 'CPF inválido. Confira os números.');
  if (clean($('cep').value) && digits($('cep').value).length !== 8) bad('cep', 'O CEP tem 8 números.');
  if (clean($('email').value) && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(clean($('email').value))) bad('email', 'E-mail inválido.');
  const dn = $('nasc').value; if (dn) { const y = +dn.slice(0, 4); if (y < 1900 || new Date(dn) > new Date()) bad('nasc', 'Data inválida.'); }
  if (!$('lgpd').checked) bad('lgpd', 'Marque a autorização para continuar.');
  const sum = $('summary');
  if (errs.length) {
    sum.hidden = false;
    sum.innerHTML = `<b>Faltam ${errs.length === 1 ? '1 item' : errs.length + ' itens'}:</b><ul>${errs.map(([id]) => `<li>${esc(LABELS[id] || id)}</li>`).join('')}</ul>`;
    sum.focus(); sum.scrollIntoView({behavior: 'smooth', block: 'start'});
  } else sum.hidden = true;
  return !errs.length;
}

function readData() {
  const F = document.querySelector('input[name=sexo]:checked').value === 'F';
  const g = w => F ? w.replace(/o$/, 'a') : w;               // nascido → nascida
  const civilMap = {solteir:'solteir', casad:'casad', divorciad:'divorciad', viuv:'viúv', separad:'separad'};
  const cv = $('civil').value;
  const civil = cv === 'uniao' ? 'convivente em união estável' : (civilMap[cv] + (F ? 'a' : 'o')) + (cv === 'separad' ? ' judicialmente' : '');
  const nac = $('nac').value === 'br' ? (F ? 'brasileira' : 'brasileiro') : clean($('nacOutra').value).toLowerCase();
  const [y, m, d] = $('nasc').value.split('-');
  const cpf = digits($('cpf').value).replace(/(\d{3})(\d{3})(\d{3})(\d{2})/, '$1.$2.$3-$4');
  const cep = digits($('cep').value).replace(/(\d{5})(\d{3})/, '$1-$2');
  const pai = $('semPai').checked ? '' : upper($('pai').value), mae = upper($('mae').value);
  const comp = clean($('comp').value);
  const end = `${clean($('logr').value)}, nº ${clean($('num').value)}${comp ? ', ' + comp : ''}, ${clean($('bairro').value)}, CEP ${cep}, ${clean($('cid').value)}/${$('uf').value}`;
  const email = clean($('email').value).toLowerCase();
  const qualif = `, ${nac}, ${civil}, ${clean($('prof').value).toLowerCase()}, ${g('nascido')} em ${d}/${m}/${y} em ${clean($('natCid').value)}/${$('natUf').value}, ${F ? 'portadora' : 'portador'} da Cédula de Identidade RG sob nº ${clean($('rg').value)} expedida pela ${upper($('rgOrg').value)}/${$('rgUf').value} e ${g('inscrito')} no CPF/MF sob nº ${cpf}, ${g('filho')} de ${pai ? pai + ' e ' + mae : mae}${email ? ', endereço eletrônico (e-mail): ' + email : ''}, residente e ${g('domiciliado')} à ${end}.`;
  const hoje = new Date();
  return {F, nome: upper($('nome').value), qualif, cpf, data: `${hoje.getDate()} de ${MESES[hoje.getMonth()]} de ${hoje.getFullYear()}`,
    o: F ? 'a' : 'o', do: F ? 'da' : 'do', lo: F ? 'la' : 'lo'};
}

/* ---- a folha, igual ao modelo ---- */
function sheetHTML(D) {
  const o = esc(D.o), d_ = esc(D.do), lo = esc(D.lo);
  return `<img class="bg" src="${bgData}" alt="">
  <div class="tx">
    <p class="c"><b>PROCURAÇÃO <i>“AD-JUDICIA ET EXTRA”</i></b></p><div class="gap"></div>
    <p class="tit"><b>OUTORGANTE</b></p>
    <p><b>${esc(D.nome)}</b>${esc(D.qualif)}</p><div class="gap"></div>
    <p class="tit"><b>OUTORGADO</b></p>
    <p><b>EMERSON ROGÉRIO DE OLIVEIRA FARIAS,</b> advogado, regularmente inscrito na Ordem dos Advogados do Brasil sob n° 65.701 - Subseção de Maringá/PR, integrante de sociedade unipessoal de advocacia<sup>1</sup>, e-mail: <a>emerson@emersonfarias.adv.br</a>, com escritório profissional sito à Rua Castro Alves, n° 903 - Jardim Independência, na cidade e Comarca de Sarandi/PR, telefone: (44) 3101-0454, e-mail: <a>contato@emersonfarias.adv.br</a>.</p><div class="gap"></div>
    <p class="tit"><b>PODERES:</b></p>
    <p>Pelo presente instrumento particular mandato, ${o} outorgante nomeia e constitui seu advogado o outorgado, a quem confere poderes, inerentes ao bom e fiel cumprimento deste, para o foro em geral, com a cláusula <i>“ad-judicia”</i> e <i>“et-extra”</i>, para atuar a seu favor onde com esta se apresentar, defendendo os interesses e direitos ${d_} outorgante e possa realizar todos os atos que se fizerem necessários para seu regular desenvolvimento e execução, conforme estipulado no artigo 105 do CPC, em qualquer processo administrativo ou judicial onde ${o} outorgante figure como réu, assistente, opoente ou de qualquer forma interessada, podendo propor as ações competentes e defendê-${lo} nas contrárias, ínsitas ao Direito Público, Privado ou Difuso/Misto, usando dos recursos legais e acompanhando-os.</p>
    <p>Confere-lhes, ainda, <b>poderes especiais</b> (art. 105, <i>caput, in fine,</i> CPC) para: receber citação, requerer, alegar e assinar o que convier, arrolar, inquirir e reinquirir testemunhas, fazer defesas orais e escritas, interpor recursos, firmar acordos, desistir, transigir, confessar, renunciar ao direito em que se funda a ação, propor e ratificar queixas ou representações criminais (art. 44 do CPP), receber notificações, firmar compromissos, receber, passar e dar quitações, requerer busca e apreensões, produzir todas e quaisquer espécies de provas, requerer certidões, assinar declarações – inclusive declaração de hipossuficiência -, compromissos e termos de inventariante, promover o levantamento e restituição de quaisquer valores depositados - inclusive os depositados a título de fiança - , podendo para o bom e fiel desempenho deste, praticar todos os atos necessários, como representar ${o} outorgante perante órgãos privados ou públicos sejam eles, Federais, Estaduais ou Municipais, e inclusive substabelecer, com ou sem reserva de poderes.</p><div class="gap"></div>
    <div class="assin">
    <p>${esc(CIDADE_ASSINATURA)}, ${esc(D.data)}.</p><div class="gap"></div><div class="gap"></div>
    <p class="c"><b>${esc(D.nome)}</b></p>
    <p class="c"><b>CPF ${esc(D.cpf)}</b></p>
    </div>
  </div>
  <div class="fn"><sup>1</sup> EMERSON ROGÉRIO FARIAS – SOCIEDADE UNIPESSOAL DE ADVOCACIA, inscrito na OAB/PR sob nº 8.472 e no CNPJ/MF sob nº 32.736.293/0001-66.</div>`;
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
function dividir(sh, p, lim) {
  const topo = sh.getBoundingClientRect().top, linha = parseFloat(getComputedStyle(p).lineHeight);
  const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT), cortes = [];
  while (walker.nextNode()) for (const m of walker.currentNode.data.matchAll(/ +/g)) cortes.push([walker.currentNode, m.index + m[0].length]);
  const r = document.createRange();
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
      if (j >= 0) { i = j; alvo = Math.min(lim, fim(sh, kids[j]) - 3 * parseFloat(getComputedStyle(kids[j]).lineHeight)); }
    }
    const resto = kids[i].matches('p:not(.tit):not(.c)') ? dividir(sh, kids[i], alvo) : null;
    if (!resto) while (i > 1 && kids[i - 1].classList.contains('tit')) i--;           // título não fica no pé da página
    const nova = document.createElement('div'); nova.className = 'sheet';
    nova.innerHTML = `<img class="bg" src="${bgData}" alt=""><div class="tx"></div>`;
    sh.after(nova);
    const ntx = nova.querySelector('.tx');
    if (resto) ntx.append(resto, ...kids.slice(i + 1)); else ntx.append(...kids.slice(i));
    while (ntx.firstElementChild?.classList.contains('gap')) ntx.firstElementChild.remove();
    folhas.push(nova); sh = nova;
  }
  return folhas;
}

/* monta as laudas fora da tela (sem escala); quem chama remove o "box" depois */
function montar(D) {
  const box = document.createElement('div'); $('render').appendChild(box);
  box.innerHTML = `<div class="sheet">${sheetHTML(D)}</div>`;
  const folhas = fitSheet(box.firstChild) ? [box.firstChild] : paginar(box.firstChild);
  return {box, folhas};
}

/* ---- arquivos ---- */
let D = null, pdfJob = null;
const fileBase = () => 'Procuracao - ' + D.nome.replace(/[\\/:*?"<>|]/g, '').slice(0, 80);

async function makePdf() {
  await fontsReady();
  const {box, folhas} = montar(D);
  try {
    await Promise.all([...box.querySelectorAll('img')].map(im => new Promise(r => { im.complete ? r() : (im.onload = im.onerror = r); })));
    const pdf = new jspdf.jsPDF({unit: 'mm', format: 'a4', compress: true});
    pdf.setProperties({title: 'Procuração — ' + D.nome, author: 'Emerson Rogério Farias Advogados Associados'});
    for (const [n, folha] of folhas.entries()) {
      const canvas = await html2canvas(folha, {scale: 2.5, backgroundColor: '#ffffff', logging: false});
      if (n) pdf.addPage();
      pdf.addImage(canvas.toDataURL('image/jpeg', 0.9), 'JPEG', 0, 0, 210, 297);
    }
    return pdf.output('blob');
  } finally { box.remove(); }
}

async function makeDocx() {
  const xe = s => esc(s);
  const xml = docXml.replaceAll('{{NOME}}', xe(D.nome)).replace('{{QUALIF}}', xe(D.qualif)).replace('{{DATA}}', xe(D.data)).replace('{{CPF}}', xe(D.cpf))
    .replaceAll('{{o}}', D.o).replaceAll('{{do}}', D.do).replaceAll('{{lo}}', D.lo).replace('Sarandi, ', xe(CIDADE_ASSINATURA) + ', ');
  zipTpl.file('word/document.xml', xml);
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
$('sign').addEventListener('click', () => busy($('sign'), 'Preparando a assinatura…', async () => {
  if (TURNSTILE_SITEKEY && !tsToken) { status('Aguarde a verificação de segurança logo abaixo e toque de novo.'); return; }
  const fd = new FormData();
  fd.append('pdf', await pdfJob, 'procuracao.pdf'); fd.append('nome', D.nome); fd.append('cpf', D.cpf);
  if (tsToken) fd.append('turnstile', tsToken);
  let r, j = {};
  try { r = await fetch(ASSINATURA_URL.replace(/\/$/, '') + '/assinar', {method: 'POST', body: fd}); j = await r.json().catch(() => ({})); }
  catch { status('Sem conexão com o serviço de assinatura. Verifique a internet ou envie pelo WhatsApp.'); tsReset(); return; }
  if (!r.ok || !j.link) { status(j.erro || 'Não foi possível preparar a assinatura. Envie pelo WhatsApp.'); tsReset(); return; }
  status('Abrindo a assinatura…');
  location.assign(j.link);
}));

$('pdf').addEventListener('click', () => busy($('pdf'), 'Gerando PDF…', async () => { if (await save(await pdfJob, fileBase() + '.pdf')) status('PDF salvo.'); }));
$('docx').addEventListener('click', () => busy($('docx'), 'Gerando Word…', async () => { if (await save(await makeDocx(), fileBase() + '.docx')) status('Arquivo Word salvo.'); }));
}
