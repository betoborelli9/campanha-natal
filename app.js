/* Campanha Natal com Jesus — app dos caravaneiros
   Projeto separado. Funciona de dois jeitos:
   - com banco compartilhado (config.js preenchido): todos veem os mesmos dados;
   - sem banco ("modo deste aparelho"): dados ficam só neste celular/computador. */
'use strict';

/* ============================================================ utilidades */
const $ = (s, el = document) => el.querySelector(s);
const $$ = (s, el = document) => [...el.querySelectorAll(s)];
const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const uid = () => (crypto.randomUUID ? crypto.randomUUID() : 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, c => { const r = Math.random() * 16 | 0; return (c === 'x' ? r : (r & 3 | 8)).toString(16); }));
const agoraISO = () => new Date().toISOString();
const digitos = v => String(v ?? '').replace(/\D/g, '');
const semAcento = v => String(v ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().trim();
const vazio = v => v === null || v === undefined || String(v).trim() === '';
const LIMITE_METROS = 60; // localização do caravaneiro e do morador "batem" se estiverem a até 60 m

function fmtData(iso, comHora = true) {
  if (!iso) return '';
  const d = new Date(iso); if (isNaN(d)) return '';
  const o = { day: '2-digit', month: '2-digit' };
  if (comHora) Object.assign(o, { hour: '2-digit', minute: '2-digit' });
  return d.toLocaleString('pt-BR', o);
}
function fmtDist(m) { return m < 1000 ? Math.round(m) + ' m' : (m / 1000).toFixed(1).replace('.', ',') + ' km'; }
function distancia(lat1, lng1, lat2, lng2) {
  const R = 6371000, r = x => x * Math.PI / 180;
  const a = Math.sin(r(lat2 - lat1) / 2) ** 2 + Math.cos(r(lat1)) * Math.cos(r(lat2)) * Math.sin(r(lng2 - lng1) / 2) ** 2;
  return 2 * R * Math.asin(Math.sqrt(a));
}
/* telefone -> número para WhatsApp (55 + DDD + número). DDD 62 quando faltar. */
function telZap(t) {
  let d = digitos(t);
  if (!d) return '';
  if (d.startsWith('55') && d.length >= 12) d = d.slice(2);
  if (d.startsWith('0')) d = d.replace(/^0+/, '');
  if (d.length === 8 || d.length === 9) d = '62' + d;
  if (d.length === 10 && /^[6-9]/.test(d.slice(2))) d = d.slice(0, 2) + '9' + d.slice(2); // celular antigo sem o 9
  return d.length >= 10 && d.length <= 11 ? '55' + d : '';
}
function telLigar(t) { const z = telZap(t); return z ? '+' + z : ''; }
function separaTelefones(t) { return String(t ?? '').split(/\s*(?:\/|;|,|\be\b)\s*/i).map(s => s.trim()).filter(s => digitos(s).length >= 8); }
/* tira lat/lng de um link do Google Maps / texto colado do WhatsApp */
function lerLocalizacao(txt) {
  const s = String(txt ?? '').trim(); if (!s) return null;
  const pads = [/@(-?\d{1,2}\.\d+),\s*(-?\d{1,3}\.\d+)/, /[?&](?:q|query|ll|destination|daddr|center)=(?:loc:)?(-?\d{1,2}\.\d+)(?:,|%2C)\s*(-?\d{1,3}\.\d+)/i,
    /!3d(-?\d{1,2}\.\d+)!4d(-?\d{1,3}\.\d+)/, /(-?\d{1,2}\.\d{3,})\s*[,;]\s*(-?\d{1,3}\.\d{3,})/];
  for (const p of pads) { const m = s.match(p); if (m) { const lat = +m[1], lng = +m[2]; if (Math.abs(lat) <= 90 && Math.abs(lng) <= 180) return { lat, lng }; } }
  return null;
}
function idadeNum(m) { const n = parseInt(m && m.idade, 10); return isNaN(n) ? null : n; }
function faixa(idade) {
  if (idade === null) return 'sem idade';
  if (idade < 12) return 'criança'; if (idade < 18) return 'adolescente'; if (idade < 30) return 'jovem'; if (idade < 60) return 'adulto'; return 'idoso';
}
function sexoCurto(s) { const x = semAcento(s); if (x.startsWith('f')) return 'F'; if (x.startsWith('m')) return 'M'; return ''; }
function primeiroNome(n) { const p = String(n || '').trim().split(/\s+/)[0] || ''; return p ? p[0].toUpperCase() + p.slice(1).toLowerCase() : ''; }
function aviso(msg, ms = 2600) { const a = $('#aviso'); a.textContent = msg; a.classList.add('mostra'); clearTimeout(aviso.t); aviso.t = setTimeout(() => a.classList.remove('mostra'), ms); }
function carregarScript(src) { return new Promise((ok, erro) => { if ($(`script[src="${src}"]`)) return ok(); const s = document.createElement('script'); s.src = src; s.onload = ok; s.onerror = () => erro(new Error('Sem internet para carregar ' + src)); document.head.appendChild(s); }); }
const XLSX_URL = 'https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js';

/* ============================================================ banco de dados */
const CFG = window.NATAL_CONFIG || {};
const MODO_LOCAL = !CFG.supabaseUrl || !CFG.supabaseKey;
const CAMPANHA_PADRAO = 'Campanha Natal com Jesus 2026';

class ErroServidor extends Error { constructor(m, rede) { super(m); this.rede = !!rede; } }

async function rpc(fn, args) {
  let r;
  try {
    r = await fetch(`${CFG.supabaseUrl.replace(/\/$/, '')}/rest/v1/rpc/${fn}`, {
      method: 'POST',
      headers: { apikey: CFG.supabaseKey, Authorization: 'Bearer ' + CFG.supabaseKey, 'Content-Type': 'application/json' },
      body: JSON.stringify(args || {})
    });
  } catch (e) { throw new ErroServidor('Sem conexão', true); }
  const txt = await r.text();
  if (!r.ok) {
    if (r.status >= 500 || r.status === 0 || r.status === 429) throw new ErroServidor('Servidor indisponível (' + r.status + ')', true);
    let m = txt; try { m = JSON.parse(txt).message || txt; } catch (_) { }
    throw new ErroServidor(m || ('Erro ' + r.status));
  }
  return txt ? JSON.parse(txt) : null;
}

/* ---- modo deste aparelho: mesmas funções do banco, guardadas no localStorage ---- */
const LocalDB = {
  chave: 'natal_banco_local',
  ler() {
    let d; try { d = JSON.parse(localStorage.getItem(this.chave)); } catch (_) { }
    if (!d) d = { config: { codigo_equipe: 'natal2026', codigo_admin: 'admin2026', total_cestas: '0', campanha: CAMPANHA_PADRAO }, familias: [], infortunios: [], correcoes: [], historico: [], seq: 0 };
    return d;
  },
  gravar(d) { localStorage.setItem(this.chave, JSON.stringify(d)); },
  papel(d, c) { const x = String(c || '').trim().toUpperCase(); if (!x) return null; if (x === d.config.codigo_admin.toUpperCase()) return 'admin'; if (x === d.config.codigo_equipe.toUpperCase()) return 'equipe'; return null; },
  exige(d, c, admin) { const p = this.papel(d, c); if (!p || (admin && p !== 'admin')) throw new ErroServidor(admin ? 'so_admin' : 'codigo_invalido'); return p; },
  natal_entrar({ p_codigo }) { return this.papel(this.ler(), p_codigo); },
  natal_dados({ p_codigo }) {
    const d = this.ler(); const papel = this.exige(d, p_codigo);
    return { papel, agora: agoraISO(), familias: d.familias.filter(f => f.ativo !== false), infortunios: d.infortunios.filter(i => i.ativo !== false),
      correcoes: d.correcoes.filter(c => c.status === 'pendente'), config: { total_cestas: d.config.total_cestas, campanha: d.config.campanha } };
  },
  _salvar(d, lista, base, p_quem, p_id, p_patch, admin) {
    const patch = { ...(p_patch || {}) };
    ['id', 'token', 'codigo', 'criado_em', 'criado_por', 'atualizado_em', 'atualizado_por'].forEach(k => delete patch[k]);
    if ('ativo' in patch && !admin) delete patch.ativo;
    const id = p_id || uid();
    let r = d[lista].find(x => x.id === id);
    if (!r) { r = { ...base(), id, criado_em: agoraISO(), criado_por: p_quem }; d[lista].push(r); }
    Object.assign(r, patch, { atualizado_em: agoraISO(), atualizado_por: p_quem });
    d.historico.push({ id: d.historico.length + 1, tipo: lista === 'familias' ? 'familia' : 'infortunio', ref_id: id, quem: p_quem, acao: 'salvou', detalhe: patch, em: agoraISO() });
    return r;
  },
  natal_salvar_familia({ p_codigo, p_quem, p_id, p_patch }) {
    const d = this.ler(); const papel = this.exige(d, p_codigo);
    const r = this._salvar(d, 'familias', () => ({ codigo: ++d.seq, token: uid(), ativo: true, membros: [], cidade: 'Goiânia', responsavel: '(sem nome)', conferir: false, visita1_feita: false, culto_feito: false, cesta_entregue: false, brinquedos_entregues: false, loc_confirmada: false, loc_divergente: false }), p_quem, p_id, p_patch, papel === 'admin');
    if (vazio(r.responsavel)) r.responsavel = '(sem nome)';
    this.gravar(d); return r;
  },
  natal_salvar_infortunio({ p_codigo, p_quem, p_id, p_patch }) {
    const d = this.ler(); this.exige(d, p_codigo);
    const r = this._salvar(d, 'infortunios', () => ({ ativo: true, nome: '(sem nome)', cesta_entregue: false }), p_quem, p_id, p_patch, true);
    this.gravar(d); return r;
  },
  natal_importar({ p_codigo, p_quem, p_lista }) {
    let d = this.ler(); this.exige(d, p_codigo, true);
    (p_lista || []).forEach(it => { const { id, ...resto } = it; this.natal_salvar_familia({ p_codigo, p_quem, p_id: id, p_patch: resto }); });
    return (p_lista || []).length;
  },
  natal_revisar_correcao({ p_codigo, p_quem, p_id, p_aceitar, p_patch }) {
    let d = this.ler(); this.exige(d, p_codigo);
    const c = d.correcoes.find(x => x.id === p_id); if (!c || c.status !== 'pendente') return null;
    if (p_aceitar) { this.natal_salvar_familia({ p_codigo, p_quem: p_quem + ' (correção da família)', p_id: c.familia_id, p_patch: p_patch || {} }); d = this.ler(); }
    const c2 = d.correcoes.find(x => x.id === p_id); c2.status = p_aceitar ? 'aceita' : 'recusada'; c2.revisado_por = p_quem; c2.revisado_em = agoraISO();
    this.gravar(d); return null;
  },
  natal_config({ p_codigo, p_cfg }) {
    const d = this.ler(); this.exige(d, p_codigo, true);
    ['codigo_equipe', 'codigo_admin', 'total_cestas', 'campanha'].forEach(k => { if (p_cfg && !vazio(p_cfg[k])) d.config[k] = String(p_cfg[k]).trim(); });
    this.gravar(d); return null;
  },
  natal_historico({ p_codigo, p_ref }) { const d = this.ler(); this.exige(d, p_codigo); return d.historico.filter(h => h.ref_id === p_ref).reverse(); },
  natal_familia_publica({ p_token }) {
    const d = this.ler(); const f = d.familias.find(x => x.token === p_token && x.ativo !== false); if (!f) return null;
    return { responsavel: f.responsavel, endereco: f.endereco, bairro: f.bairro, cep: f.cep, telefone: f.telefone, telefone2: f.telefone2, referencia: f.referencia,
      membros: (f.membros || []).map(m => ({ nome: m.nome, idade: m.idade, sexo: m.sexo, parentesco: m.parentesco })), tem_localizacao: f.lat != null, campanha: d.config.campanha };
  },
  natal_familia_enviar({ p_token, p_dados }) {
    const d = this.ler(); const f = d.familias.find(x => x.token === p_token && x.ativo !== false); if (!f) return false;
    d.correcoes.push({ id: uid(), familia_id: f.id, dados: p_dados, status: 'pendente', criado_em: agoraISO() }); this.gravar(d); return true;
  }
};

async function chamar(fn, args) {
  if (MODO_LOCAL) { await null; return JSON.parse(JSON.stringify(LocalDB[fn](args) ?? null)); }
  return rpc(fn, args);
}

/* ============================================================ estado, cache e fila de envio */
const S = {
  codigo: localStorage.getItem('natal_codigo') || '',
  papel: localStorage.getItem('natal_papel') || '',
  quem: localStorage.getItem('natal_quem') || '',
  equipe: localStorage.getItem('natal_minha_equipe') || '',
  familias: [], infortunios: [], correcoes: [], config: { total_cestas: '0', campanha: CAMPANHA_PADRAO },
  carregadoEm: null, online: navigator.onLine,
  fila: JSON.parse(localStorage.getItem('natal_fila') || '[]'),
  filtro: { texto: '', status: 'todas', equipe: '' },
  sujo: false
};
function guardarCache() {
  localStorage.setItem('natal_cache', JSON.stringify({ familias: S.familias, infortunios: S.infortunios, correcoes: S.correcoes, config: S.config, carregadoEm: S.carregadoEm }));
}
function lerCache() {
  try { const c = JSON.parse(localStorage.getItem('natal_cache')); if (c) Object.assign(S, c); } catch (_) { }
}
function guardarFila() { localStorage.setItem('natal_fila', JSON.stringify(S.fila)); atualizarRede(); }

function aplicarLocal(lista, id, patch, extras) {
  const arr = S[lista]; let r = arr.find(x => x.id === id);
  if (!r) { r = { id, ...(extras || {}) }; arr.push(r); }
  Object.assign(r, patch, { atualizado_em: agoraISO(), atualizado_por: S.quem });
  guardarCache(); return r;
}

/* Toda gravação passa por aqui: aparece na hora no aparelho e vai para o banco assim que houver sinal. */
async function gravar(fn, lista, id, patch, extras) {
  const r = aplicarLocal(lista, id, patch, extras);
  if (MODO_LOCAL) {
    const salvo = await chamar(fn, { p_codigo: S.codigo, p_quem: S.quem, p_id: id, p_patch: patch });
    Object.assign(r, salvo); guardarCache(); return r;
  }
  S.fila.push({ fn, lista, args: { p_codigo: S.codigo, p_quem: S.quem, p_id: id, p_patch: patch }, em: agoraISO() });
  guardarFila();
  enviarFila();
  return r;
}
let enviando = false;
async function enviarFila() {
  if (MODO_LOCAL || enviando || !S.fila.length) return;
  enviando = true;
  try {
    while (S.fila.length) {
      const it = S.fila[0];
      try {
        const salvo = await rpc(it.fn, it.args);
        S.fila.shift(); guardarFila();
        // atualiza com o que o banco devolveu (se não houver outra alteração esperando para o mesmo registro)
        if (salvo && it.lista && !S.fila.some(o => o.args.p_id === it.args.p_id)) {
          const r = S[it.lista].find(x => x.id === salvo.id); if (r) Object.assign(r, salvo); guardarCache();
        }
        S.online = true;
      } catch (e) {
        if (e.rede) { S.online = false; break; }
        S.fila.shift(); guardarFila();
        aviso('Não foi possível gravar: ' + traduzErro(e.message), 5000);
      }
    }
  } finally { enviando = false; atualizarRede(); }
}
function traduzErro(m) {
  if (/codigo_invalido/.test(m)) return 'código de acesso inválido (foi trocado?). Entre de novo.';
  if (/so_admin/.test(m)) return 'só a coordenação pode fazer isso.';
  return m;
}
async function recarregar(silencioso) {
  if (!S.codigo) return false;
  try {
    await enviarFila();
    const d = await chamar('natal_dados', { p_codigo: S.codigo });
    S.papel = d.papel; localStorage.setItem('natal_papel', d.papel);
    // mantém alterações locais que ainda não subiram
    const pend = new Set(S.fila.map(i => i.args.p_id));
    const mesclar = (novos, velhos) => novos.map(n => pend.has(n.id) ? (velhos.find(v => v.id === n.id) || n) : n)
      .concat(velhos.filter(v => pend.has(v.id) && !novos.some(n => n.id === v.id)));
    S.familias = mesclar(d.familias || [], S.familias);
    S.infortunios = mesclar(d.infortunios || [], S.infortunios);
    S.correcoes = d.correcoes || [];
    S.config = d.config || S.config;
    S.carregadoEm = agoraISO(); S.online = true;
    guardarCache(); atualizarRede();
    return true;
  } catch (e) {
    if (e.rede) { S.online = false; atualizarRede(); if (!silencioso) aviso('Sem sinal: mostrando os dados guardados no aparelho.'); return false; }
    if (/codigo_invalido/.test(e.message)) { sair(true); aviso('Código de acesso mudou. Entre de novo.', 4000); return false; }
    if (!silencioso) aviso('Erro: ' + e.message, 4000);
    return false;
  }
}
function atualizarRede() {
  const el = $('#statusRede'); if (!el) return;
  if (MODO_LOCAL) { el.textContent = 'só neste aparelho'; el.className = 'rede'; return; }
  const n = S.fila.length;
  if (!S.online) { el.textContent = n ? `sem sinal · ${n} p/ enviar` : 'sem sinal'; el.className = 'rede off'; }
  else { el.textContent = n ? `enviando ${n}…` : '✓ em dia'; el.className = 'rede'; }
}
window.addEventListener('online', () => { S.online = true; enviarFila().then(() => recarregar(true)); });
window.addEventListener('offline', () => { S.online = false; atualizarRede(); });
setInterval(() => { if (S.fila.length) enviarFila(); }, 20000);
setInterval(async () => {
  if (!S.codigo || S.sujo || document.hidden) return;
  const ok = await recarregar(true);
  if (ok && ['inicio', 'familias', 'infortunios', 'correcoes'].includes(rotaAtual.nome)) render();
}, 60000);

/* ============================================================ regras da localização */
/* origem: 'caravaneiro' (na porta) ou 'familia' (morador mandou: pelo link ou pelo WhatsApp) */
function patchLocalizacao(f, origem, lat, lng, prec) {
  const p = {}; let msg = '';
  const agora = agoraISO();
  if (origem === 'caravaneiro') {
    Object.assign(p, { lat, lng, loc_precisao: prec ?? null, loc_origem: 'caravaneiro', loc_em: agora, loc_por: S.quem, loc_link: null });
    const fl = f.fam_lat != null ? [f.fam_lat, f.fam_lng] : (f.lat != null && f.loc_origem === 'familia' ? [f.lat, f.lng] : null);
    if (fl) {
      const d = distancia(lat, lng, fl[0], fl[1]);
      if (d <= LIMITE_METROS) {
        Object.assign(p, { loc_confirmada: true, loc_divergente: false, fam_lat: null, fam_lng: null, fam_precisao: null, fam_em: null });
        msg = `Bateu com a localização que o morador mandou (${fmtDist(d)}). Localização confirmada ✓`;
      } else {
        Object.assign(p, { loc_confirmada: false, loc_divergente: true, fam_lat: fl[0], fam_lng: fl[1] });
        msg = `Ficou a ${fmtDist(d)} da localização que o morador mandou. Gravamos a sua e marcamos para conferir.`;
      }
    } else { Object.assign(p, { loc_confirmada: false, loc_divergente: false }); msg = 'Localização da porta gravada ✓'; }
  } else {
    if (f.lat != null && f.loc_origem === 'caravaneiro') {
      const d = distancia(lat, lng, f.lat, f.lng);
      if (d <= LIMITE_METROS) { Object.assign(p, { loc_confirmada: true, loc_divergente: false, fam_lat: null, fam_lng: null, fam_precisao: null, fam_em: null }); msg = `A do morador bate com a do caravaneiro (${fmtDist(d)}): não precisa usar. Confirmada ✓`; }
      else { Object.assign(p, { fam_lat: lat, fam_lng: lng, fam_precisao: prec ?? null, fam_em: agora, loc_divergente: true, loc_confirmada: false }); msg = `A do morador está a ${fmtDist(d)} da gravada na porta. Marcada para conferir.`; }
    } else {
      Object.assign(p, { lat, lng, loc_precisao: prec ?? null, loc_origem: 'familia', loc_em: agora, loc_por: 'morador', loc_link: null,
        fam_lat: lat, fam_lng: lng, fam_precisao: prec ?? null, fam_em: agora, loc_confirmada: false, loc_divergente: false });
      msg = 'Localização do morador gravada. Na visita, grave a da porta para confirmar.';
    }
  }
  return { p, msg };
}
function linkMapa(lat, lng) { return `https://www.google.com/maps/search/?api=1&query=${lat},${lng}`; }
function linkIr(lat, lng) { return `https://www.google.com/maps/dir/?api=1&destination=${lat},${lng}&travelmode=driving`; }
function linkWaze(lat, lng) { return `https://waze.com/ul?ll=${lat},${lng}&navigate=yes`; }
function linkEndereco(f) { const q = [f.endereco, f.bairro, f.cidade || 'Goiânia', 'GO'].filter(Boolean).join(', '); return `https://www.google.com/maps/search/?api=1&query=${encodeURIComponent(q)}`; }
function linkFamilia(f) { return location.origin + location.pathname.replace(/index\.html$/, '') + '?f=' + f.token; }

/* Pega o GPS esperando a melhor precisão (até 25 s) */
function capturarGPS(onPasso) {
  return new Promise((ok, erro) => {
    if (!navigator.geolocation) return erro(new Error('Este aparelho não tem GPS disponível no navegador.'));
    let melhor = null, fim = false;
    const terminar = () => { if (fim) return; fim = true; navigator.geolocation.clearWatch(w); clearTimeout(t); melhor ? ok(melhor) : erro(new Error('Não consegui o GPS. Ligue a localização do celular e tente de novo.')); };
    const w = navigator.geolocation.watchPosition(p => {
      const c = { lat: p.coords.latitude, lng: p.coords.longitude, prec: Math.round(p.coords.accuracy) };
      if (!melhor || c.prec < melhor.prec) melhor = c;
      onPasso && onPasso(melhor, terminar);
      if (melhor.prec <= 12) terminar();
    }, e => { if (!melhor) { fim = true; navigator.geolocation.clearWatch(w); clearTimeout(t); erro(new Error(e.code === 1 ? 'Permita o acesso à localização para este site (no aviso do navegador).' : 'Não consegui o GPS: ' + e.message)); } },
      { enableHighAccuracy: true, maximumAge: 0, timeout: 25000 });
    const t = setTimeout(terminar, 25000);
  });
}

/* ============================================================ estatísticas */
function situacao(f) {
  if (f.cesta_entregue) return { txt: 'Cesta entregue', cor: 'verde', pino: '#2f7d57' };
  if (f.visita1_feita) return { txt: '1ª visita feita', cor: 'ouro', pino: '#d69e2e' };
  return { txt: 'Falta 1ª visita', cor: 'vermelho', pino: '#c53030' };
}
function contarMembros(lista) {
  const r = { pessoas: 0, 'criança': 0, adolescente: 0, jovem: 0, adulto: 0, idoso: 0, 'sem idade': 0, brinquedos: {} };
  lista.forEach(f => (f.membros || []).forEach(m => {
    r.pessoas++; const i = idadeNum(m), fx = faixa(i); r[fx]++;
    if (i !== null && i < 13) { const k = `${i <= 2 ? '0–2' : i <= 5 ? '3–5' : i <= 9 ? '6–9' : '10–12'} anos ${sexoCurto(m.sexo) === 'F' ? 'menina' : sexoCurto(m.sexo) === 'M' ? 'menino' : '(sexo ?)'}`; r.brinquedos[k] = (r.brinquedos[k] || 0) + 1; }
  }));
  return r;
}
function selos(f) {
  const s = situacao(f); const out = [`<span class="selo ${s.cor}">${s.txt}</span>`];
  if (f.lat == null) out.push('<span class="selo vermelho">sem localização</span>');
  else if (f.loc_divergente) out.push('<span class="selo vermelho">📍 localizações diferentes</span>');
  else if (f.loc_confirmada) out.push('<span class="selo verde">📍 confirmada</span>');
  else if (f.loc_origem === 'caravaneiro') out.push('<span class="selo verde">📍 gravada na porta</span>');
  else out.push('<span class="selo ouro">📍 enviada pelo morador</span>');
  if (f.conferir) out.push('<span class="selo vermelho">dados a conferir</span>');
  if (S.correcoes.some(c => c.familia_id === f.id)) out.push('<span class="selo azul">correção do morador</span>');
  if (f.equipe) out.push(`<span class="selo">${esc(f.equipe)}</span>`);
  return out.join('');
}

function marcarSujo() { S.sujo = true; const b = $('.salvar-barra'); if (b) b.classList.add('on'); }

/* ============================================================ rotas (telas) */
let rotaAtual = { nome: '' };
const ROTAS = [
  [/^#\/?$/, 'inicio'], [/^#\/familias$/, 'familias'], [/^#\/f\/(.+)$/, 'familia'], [/^#\/nova$/, 'nova'],
  [/^#\/mapa$/, 'mapa'], [/^#\/rota$/, 'rota'], [/^#\/infortunios$/, 'infortunios'], [/^#\/i\/(.+)$/, 'infortunio'],
  [/^#\/correcoes$/, 'correcoes'], [/^#\/importar$/, 'importar'], [/^#\/ajustes$/, 'ajustes'], [/^#\/brinquedos$/, 'brinquedos']
];
function lerRota() {
  const h = location.hash || '#/';
  for (const [re, nome] of ROTAS) { const m = h.match(re); if (m) return { nome, arg: m[1] ? decodeURIComponent(m[1]) : null }; }
  return { nome: 'inicio' };
}
let ultimoHash = location.hash;
window.addEventListener('hashchange', () => {
  if (S.sujo && !confirm('Há alterações não salvas nesta ficha. Sair mesmo assim?')) { history.replaceState(null, '', ultimoHash || '#/'); return; }
  S.sujo = false; ultimoHash = location.hash; render();
});
window.addEventListener('beforeunload', e => { if (S.sujo || S.fila.length) { e.preventDefault(); e.returnValue = ''; } });
$('#btnVoltar').onclick = () => { if (history.length > 1) history.back(); else location.hash = '#/'; };

function titulo(t, sub, voltar) {
  $('#tituloPagina').textContent = t; $('#subtitulo').textContent = sub || (S.quem ? `${S.quem}${S.equipe ? ' · ' + S.equipe : ''}` : '');
  $('#btnVoltar').hidden = !voltar;
}
let mapaObj = null;
function render() {
  if (mapaObj) { mapaObj.remove(); mapaObj = null; }
  rotaAtual = lerRota();
  if (!S.codigo || !S.quem) { $('#menu').hidden = true; return telaEntrar(); }
  $('#menu').hidden = false;
  const grupo = { familia: 'familias', nova: 'familias', infortunio: 'infortunios', correcoes: 'inicio', importar: 'inicio', ajustes: 'inicio', brinquedos: 'inicio' }[rotaAtual.nome] || rotaAtual.nome;
  $$('#menu a').forEach(a => a.classList.toggle('ativo', a.dataset.m === grupo));
  const fn = { inicio: telaInicio, familias: telaFamilias, familia: () => telaFamilia(rotaAtual.arg), nova: () => telaFamilia(null), mapa: telaMapa, rota: telaRota,
    infortunios: telaInfortunios, infortunio: () => telaInfortunio(rotaAtual.arg), correcoes: telaCorrecoes, importar: telaImportar, ajustes: telaAjustes, brinquedos: telaBrinquedos }[rotaAtual.nome] || telaInicio;
  window.scrollTo(0, 0);
  fn();
  atualizarRede();
}

/* ------------------------------------------------------------ entrar */
function telaEntrar() {
  titulo('Natal com Jesus', 'Centro Espírita Irmão Áureo');
  $('#tela').innerHTML = `
  <div class="logo">⭐</div>
  <h2 class="centro">Campanha Natal com Jesus</h2>
  <p class="centro muted">App dos caravaneiros: famílias, visitas, localização das casas e entrega das cestas.</p>
  <div class="card">
    <label for="eNome">Seu nome</label>
    <input id="eNome" autocomplete="name" placeholder="Ex.: Beto" value="${esc(S.quem)}">
    <label for="eCod">Código de acesso da equipe</label>
    <input id="eCod" autocomplete="off" autocapitalize="off" placeholder="Código recebido da coordenação">
    <label for="eEq">Sua equipe / caravana (opcional)</label>
    <input id="eEq" placeholder="Ex.: Caravana 1" value="${esc(S.equipe)}">
    <button class="btn grande" id="eBtn" style="margin-top:14px">Entrar</button>
    ${MODO_LOCAL ? `<p class="faixa ouro">Modo deste aparelho: os dados ficam guardados só neste celular. Códigos iniciais: equipe <b>natal2026</b>, coordenação <b>admin2026</b> (troque em Ajustes).</p>` : ''}
  </div>`;
  $('#eBtn').onclick = async () => {
    const nome = $('#eNome').value.trim(), cod = $('#eCod').value.trim();
    if (!nome) return aviso('Escreva seu nome.');
    if (!cod) return aviso('Escreva o código de acesso.');
    $('#eBtn').disabled = true; $('#eBtn').textContent = 'Conferindo…';
    try {
      const papel = await chamar('natal_entrar', { p_codigo: cod });
      if (!papel) { aviso('Código não confere.'); return; }
      Object.assign(S, { codigo: cod, papel, quem: nome, equipe: $('#eEq').value.trim() });
      localStorage.setItem('natal_codigo', cod); localStorage.setItem('natal_papel', papel);
      localStorage.setItem('natal_quem', nome); localStorage.setItem('natal_minha_equipe', S.equipe);
      await recarregar();
      location.hash = '#/'; render();
    } catch (e) { aviso(e.rede ? 'Sem internet para entrar. Tente onde tiver sinal.' : 'Erro: ' + e.message, 4000); }
    finally { const b = $('#eBtn'); if (b) { b.disabled = false; b.textContent = 'Entrar'; } }
  };
}
function sair(silencioso) {
  if (!silencioso && S.fila.length && !confirm(`Ainda há ${S.fila.length} alteração(ões) esperando sinal para enviar. Se sair agora, elas se perdem. Sair mesmo?`)) return;
  ['natal_codigo', 'natal_papel'].forEach(k => localStorage.removeItem(k));
  S.codigo = ''; S.papel = ''; if (!silencioso) { S.fila = []; guardarFila(); }
  location.hash = '#/'; render();
}

/* ------------------------------------------------------------ início */
function telaInicio() {
  titulo(S.config.campanha || 'Natal com Jesus');
  const F = S.familias, I = S.infortunios;
  const v1 = F.filter(f => f.visita1_feita).length, ces = F.filter(f => f.cesta_entregue).length;
  const semLoc = F.filter(f => f.lat == null).length, div = F.filter(f => f.loc_divergente).length, conf = F.filter(f => f.conferir).length;
  const m = contarMembros(F);
  const total = parseInt(S.config.total_cestas, 10) || 0;
  const cesInf = I.filter(i => i.cesta_entregue).length;
  const sobra = total ? total - F.length : 0;
  const admin = S.papel === 'admin';
  $('#tela').innerHTML = `
  ${MODO_LOCAL ? `<div class="faixa ouro">Modo deste aparelho: os dados estão só neste celular/computador. Para todos os caravaneiros verem as mesmas fichas, falta ligar o banco compartilhado.</div>` : ''}
  <h2>Resumo</h2>
  <div class="numeros">
    <a class="numero" href="#/familias" data-filtro="todas"><b>${F.length}</b><span>famílias</span></a>
    <a class="numero ouro" href="#/familias" data-filtro="sem_visita"><b>${F.length - v1}</b><span>faltam 1ª visita</span></a>
    <a class="numero" href="#/familias" data-filtro="aguardando"><b>${ces}</b><span>cestas entregues</span></a>
    <a class="numero alerta" href="#/familias" data-filtro="sem_loc"><b>${semLoc}</b><span>sem localização</span></a>
    <a class="numero alerta" href="#/familias" data-filtro="loc_div"><b>${div}</b><span>localizações diferentes</span></a>
    <a class="numero alerta" href="#/familias" data-filtro="conferir"><b>${conf}</b><span>dados a conferir</span></a>
    <a class="numero" href="#/correcoes"><b>${S.correcoes.length}</b><span>correções enviadas pelos moradores</span></a>
    <a class="numero roxo" href="#/infortunios"><b>${I.length}</b><span>infortúnios ocultos</span></a>
  </div>
  <div class="card">
    <h3>👨‍👩‍👧 Pessoas nas famílias</h3>
    <div class="linha peq">
      <span class="selo">${m.pessoas} pessoas</span><span class="selo verde">${m['criança']} crianças</span><span class="selo verde">${m.adolescente} adolescentes</span>
      <span class="selo">${m.jovem} jovens</span><span class="selo">${m.adulto} adultos</span><span class="selo">${m.idoso} idosos</span>${m['sem idade'] ? `<span class="selo vermelho">${m['sem idade']} sem idade</span>` : ''}
    </div>
    <a class="btn sec mini" href="#/brinquedos" style="margin-top:8px">🎁 Lista de brinquedos por idade</a>
  </div>
  <div class="card">
    <h3>🧺 Cestas de Natal</h3>
    ${total ? `<p class="peq">Total de cestas: <b>${total}</b> · reservadas para famílias: <b>${F.length}</b> · entregues: <b>${ces + cesInf}</b> (${ces} famílias + ${cesInf} infortúnios)<br>
      Sobram para infortúnios ocultos: <b>${sobra}</b> · ainda disponíveis: <b>${Math.max(0, sobra - cesInf)}</b></p>`
      : `<p class="peq muted">Informe o total de cestas em Ajustes para o app calcular as sobras para os infortúnios ocultos.</p>`}
  </div>
  <div class="botoes">
    <a class="btn" href="#/nova">➕ Nova família</a>
    <a class="btn roxo" href="#/i/nova">🤲 Novo infortúnio</a>
    ${admin ? `<a class="btn sec" href="#/importar">📥 Importar planilha</a>` : ''}
    <button class="btn sec" id="btExp">📤 Baixar Excel</button>
    <a class="btn contorno largo" href="#/ajustes">⚙️ Ajustes e conta</a>
  </div>
  <p class="centro muted peq" style="margin-top:14px">${S.carregadoEm ? 'Atualizado ' + fmtData(S.carregadoEm) : ''} · <a href="#" id="btAtual">atualizar agora</a></p>`;
  $$('[data-filtro]').forEach(a => a.onclick = () => { S.filtro.status = a.dataset.filtro; });
  $('#btExp').onclick = exportarExcel;
  $('#btAtual').onclick = async e => { e.preventDefault(); if (await recarregar()) { render(); aviso('Atualizado ✓'); } };
}

/* ------------------------------------------------------------ lista de famílias */
const FILTROS = [['todas', 'Todas'], ['sem_visita', 'Falta 1ª visita'], ['aguardando', 'Aguardando cesta'], ['entregue', 'Cesta entregue'],
  ['sem_loc', 'Sem localização'], ['loc_div', 'Localizações diferentes'], ['conferir', 'Dados a conferir'], ['correcao', 'Correção do morador']];
function passaFiltro(f) {
  const st = S.filtro.status;
  if (st === 'sem_visita' && f.visita1_feita) return false;
  if (st === 'aguardando' && (!f.visita1_feita || f.cesta_entregue)) return false;
  if (st === 'entregue' && !f.cesta_entregue) return false;
  if (st === 'sem_loc' && f.lat != null) return false;
  if (st === 'loc_div' && !f.loc_divergente) return false;
  if (st === 'conferir' && !f.conferir) return false;
  if (st === 'correcao' && !S.correcoes.some(c => c.familia_id === f.id)) return false;
  if (S.filtro.equipe && (f.equipe || '') !== S.filtro.equipe) return false;
  const t = semAcento(S.filtro.texto);
  if (t) {
    const alvo = semAcento([f.responsavel, f.endereco, f.bairro, f.telefone, f.telefone2, f.programa, f.codigo, f.cpf, f.nis, ...(f.membros || []).map(m => m.nome)].join(' '));
    const td = digitos(S.filtro.texto);
    if (!t.split(/\s+/).every(p => alvo.includes(p)) && !(td.length >= 4 && digitos([f.telefone, f.telefone2, f.cpf, f.nis].join(' ')).includes(td))) return false;
  }
  return true;
}
function equipes() { return [...new Set(S.familias.map(f => f.equipe).filter(Boolean))].sort(); }
function telaFamilias() {
  titulo('Famílias');
  $('#tela').innerHTML = `
  <div class="busca">
    <input id="fBusca" type="search" placeholder="🔎 Buscar nome, rua, bairro, telefone…" value="${esc(S.filtro.texto)}">
    <div class="chips" id="fChips">${FILTROS.map(([k, t]) => `<button class="chip ${S.filtro.status === k ? 'on' : ''}" data-k="${k}">${t}</button>`).join('')}</div>
    ${equipes().length ? `<select id="fEquipe"><option value="">Todas as equipes</option>${equipes().map(e => `<option ${S.filtro.equipe === e ? 'selected' : ''}>${esc(e)}</option>`).join('')}</select>` : ''}
  </div>
  <div id="fLista"></div>
  <div class="botoes"><a class="btn largo" href="#/nova">➕ Nova família</a></div>`;
  const pintar = () => {
    const lista = S.familias.filter(passaFiltro).sort((a, b) => semAcento(a.responsavel).localeCompare(semAcento(b.responsavel)));
    $('#fLista').innerHTML = `<p class="muted peq">${lista.length} de ${S.familias.length} famílias</p>` + (lista.map(f => `
      <a class="item" href="#/f/${f.id}"><div class="card">
        <div class="item-nome">${esc(f.responsavel)} <span class="muted peq">#${esc(f.codigo ?? '')}</span></div>
        <div class="muted peq">${esc([f.endereco, f.bairro].filter(Boolean).join(' · ') || 'sem endereço')}</div>
        <div class="muted peq">${(f.membros || []).length} pessoas${f.programa ? ' · ' + esc(f.programa) : ''}</div>
        <div style="margin-top:6px">${selos(f)}</div>
      </div></a>`).join('') || '<p class="centro muted">Nenhuma família encontrada.</p>');
  };
  pintar();
  $('#fBusca').oninput = e => { S.filtro.texto = e.target.value; pintar(); };
  $$('#fChips .chip').forEach(b => b.onclick = () => { S.filtro.status = b.dataset.k; $$('#fChips .chip').forEach(x => x.classList.toggle('on', x === b)); pintar(); });
  const fe = $('#fEquipe'); if (fe) fe.onchange = () => { S.filtro.equipe = fe.value; pintar(); };
}

/* ------------------------------------------------------------ ficha da família */
const CAMPOS_ID = [['programa', 'Programa'], ['responsavel', 'Nome do responsável'], ['cpf', 'CPF', 'inputmode=numeric'], ['nis', 'Nº NIS', 'inputmode=numeric']];
const CAMPOS_END = [['endereco', 'Endereço (rua, quadra, lote, casa)'], ['bairro', 'Setor / Bairro'], ['cep', 'CEP', 'inputmode=numeric'], ['cidade', 'Cidade'],
  ['telefone', 'Telefone', 'inputmode=tel'], ['telefone2', 'Outro telefone (de quem?)', 'inputmode=tel'], ['referencia', 'Ponto de referência']];
function campo(k, rot, extra, v) { return `<label for="c_${k}">${rot}</label><input id="c_${k}" data-c="${k}" ${extra || ''} value="${esc(v ?? '')}">`; }
function opcoes(k, rot, lista, v) { return `<label for="c_${k}">${rot}</label><select id="c_${k}" data-c="${k}"><option value=""></option>${lista.map(o => `<option ${v === o ? 'selected' : ''}>${o}</option>`).join('')}${v && !lista.includes(v) ? `<option selected>${esc(v)}</option>` : ''}</select>`; }
function caixa(k, rot, v) { return `<label class="check"><input type="checkbox" data-c="${k}" ${v ? 'checked' : ''}> ${rot}</label>`; }
function texto(k, rot, v, ph) { return `<label for="c_${k}">${rot}</label><textarea id="c_${k}" data-c="${k}" placeholder="${esc(ph || '')}">${esc(v ?? '')}</textarea>`; }

function telaFamilia(id) {
  const nova = !id;
  const orig = nova ? { id: uid(), membros: [], cidade: 'Goiânia', origem: 'manual' } : S.familias.find(f => f.id === id);
  if (!orig) { titulo('Família', '', true); $('#tela').innerHTML = '<p class="centro muted">Família não encontrada (pode ter sido removida). <a href="#/familias">Voltar à lista</a></p>'; return; }
  const f = JSON.parse(JSON.stringify(orig));
  let membros = JSON.parse(JSON.stringify(f.membros || []));
  titulo(nova ? 'Nova família' : f.responsavel, nova ? 'Preencha o que souber' : `#${f.codigo ?? ''} · ${situacao(f).txt}`, true);
  const zap = telZap(f.telefone), zap2 = telZap(f.telefone2);
  const corr = S.correcoes.filter(c => c.familia_id === f.id);
  const temLoc = f.lat != null;
  $('#tela').innerHTML = `
  ${!nova ? `<div style="margin:2px 0 6px">${selos(f)}</div>` : ''}
  ${corr.length ? `<a class="faixa azul item" href="#/correcoes">✉️ O morador enviou ${corr.length} correção(ões). Toque para revisar.</a>` : ''}
  ${f.loc_divergente ? `<div class="faixa vermelho">📍 A localização gravada na porta e a enviada pelo morador estão diferentes. Confira no mapa abaixo e, estando na casa, toque em <b>Estou na porta</b>.</div>` : ''}

  ${!nova ? `<div class="card nao-imprime">
    <h3>Ir até a casa</h3>
    <div class="botoes">
      ${temLoc ? `<a class="btn" href="${linkIr(f.lat, f.lng)}" target="_blank" rel="noopener">🧭 Google Maps</a><a class="btn azul" href="${linkWaze(f.lat, f.lng)}" target="_blank" rel="noopener">🚙 Waze</a>`
        : `<a class="btn contorno largo" href="${linkEndereco(f)}" target="_blank" rel="noopener">🔎 Procurar o endereço no mapa (sem localização exata)</a>`}
      ${telLigar(f.telefone) ? `<a class="btn sec" href="tel:${telLigar(f.telefone)}">📞 Ligar</a>` : ''}
      ${zap ? `<a class="btn zap" href="https://wa.me/${zap}" target="_blank" rel="noopener">💬 WhatsApp</a>` : ''}
      ${zap2 ? `<a class="btn zap" href="https://wa.me/${zap2}" target="_blank" rel="noopener">💬 WhatsApp 2</a>` : ''}
    </div>
  </div>

  <div class="card">
    <h3>📍 Localização da casa</h3>
    <p class="peq">${temLoc ? `${f.loc_origem === 'caravaneiro' ? 'Gravada na porta' : 'Enviada pelo morador'}${f.loc_por && f.loc_origem === 'caravaneiro' ? ' por ' + esc(f.loc_por) : ''} em ${fmtData(f.loc_em)}${f.loc_precisao ? ` · precisão ±${f.loc_precisao} m` : ''}${f.loc_confirmada ? ' · <b style="color:var(--verde)">confirmada ✓</b>' : ''}`
      : 'Ainda sem localização.'}${f.loc_link ? `<br>Link recebido: <a href="${esc(f.loc_link)}" target="_blank" rel="noopener">abrir</a>` : ''}</p>
    ${temLoc || f.fam_lat != null ? '<div id="mapaMini"></div>' : ''}
    <button class="btn grande" id="btPorta" style="margin-top:10px">📍 Estou na porta: gravar e enviar pelo WhatsApp</button>
    <div id="gpsInfo"></div>
    <details style="margin-top:8px"><summary>Recebi a localização pelo WhatsApp</summary>
      <p class="peq muted">No WhatsApp, toque na localização que o morador mandou, abra no Maps, toque em Compartilhar e copie o link. Cole aqui:</p>
      <input id="locCola" placeholder="Cole o link ou as coordenadas">
      <label class="check"><input type="radio" name="locQuem" value="familia" checked> Foi o morador que mandou</label>
      <label class="check"><input type="radio" name="locQuem" value="caravaneiro"> Foi um caravaneiro, na porta da casa</label>
      <button class="btn sec" id="btCola">Gravar esta localização</button>
    </details>
  </div>

  <div class="card nao-imprime">
    <h3>✉️ Link para o morador</h3>
    <p class="peq muted">O morador abre o link, confere os dados, corrige e, em casa, envia a localização dele. Nada muda na ficha sem vocês aceitarem.</p>
    <div class="botoes">
      ${zap ? `<a class="btn zap" href="https://wa.me/${zap}?text=${encodeURIComponent(msgMorador(f))}" target="_blank" rel="noopener">💬 Mandar link no WhatsApp</a>` : ''}
      <button class="btn contorno" id="btCopiaLink">📋 Copiar link</button>
    </div>
    ${MODO_LOCAL ? '<p class="peq faixa ouro">No modo deste aparelho o link só abre neste mesmo aparelho. Ele passa a funcionar para os moradores quando o banco compartilhado for ligado.</p>' : ''}
  </div>

  <div class="card">
    <h3>🎄 Visitas</h3>
    <div class="botoes">
      ${f.visita1_feita ? `<div class="faixa verde largo">1ª visita feita ${fmtData(f.visita1_em)}${f.visita1_por ? ' por ' + esc(f.visita1_por) : ''}</div>` : `<button class="btn ouro largo" id="btV1">✅ Marcar 1ª visita feita agora</button>`}
      ${f.cesta_entregue ? `<div class="faixa verde largo">🧺 Cesta entregue ${fmtData(f.cesta_em)}${f.cesta_por ? ' por ' + esc(f.cesta_por) : ''}</div>` : `<button class="btn largo" id="btCesta">🧺 Culto feito e cesta entregue agora</button>`}
    </div>
  </div>` : ''}

  <div class="card" id="formFamilia">
    <h3>I – Identificação</h3>
    ${CAMPOS_ID.map(([k, r, x]) => campo(k, r, x, f[k])).join('')}
    <h3 style="margin-top:16px">II – Endereço e contato</h3>
    ${CAMPOS_END.map(([k, r, x]) => campo(k, r, x, f[k])).join('')}
    <label for="c_equipe">Equipe / caravana que visita</label>
    <input id="c_equipe" data-c="equipe" list="listaEquipes" value="${esc(f.equipe ?? '')}"><datalist id="listaEquipes">${equipes().map(e => `<option>${esc(e)}`).join('')}</datalist>

    <h3 style="margin-top:16px">III – Núcleo familiar</h3>
    <div id="membros"></div>
    <button class="btn sec mini" id="btAddMembro">➕ Adicionar morador</button>
    <p class="peq muted" id="resumoMembros"></p>

    <h3 style="margin-top:16px">IV – Moradia</h3>
    <div class="grade">${opcoes('moradia', 'Casa', ['Própria', 'Alugada', 'Cedida/Emprestada'], f.moradia)}
      <div><label for="c_pessoas_casa">Pessoas na mesma casa</label><input id="c_pessoas_casa" data-c="pessoas_casa" type="number" inputmode="numeric" min="0" value="${esc(f.pessoas_casa ?? '')}"></div></div>

    <h3 style="margin-top:16px">V – Emprego e renda</h3>
    <div class="grade resp">${opcoes('emprego', 'Situação', ['Empregado', 'Desempregado', 'Aposentado', 'Autônomo / bicos', 'Do lar'], f.emprego)}
      ${campo('salario', 'Salário (R$)', 'inputmode=decimal', f.salario)}</div>
    <div class="grade resp">${campo('renda', 'Renda familiar (R$)', 'inputmode=decimal', f.renda)}${campo('beneficios', 'Benefícios (BPC, Bolsa Família…)', '', f.beneficios)}</div>

    <h3 style="margin-top:16px">VI – Relato do visitador</h3>
    ${texto('relato', 'Relato / parecer / ocorrências', f.relato, 'Como foi a visita, condições da casa, observações…')}
    ${texto('necessidades', 'Necessidades percebidas', f.necessidades, 'Ex.: falta fogão, criança precisa de óculos, remédio…')}
    ${texto('brinquedos_obs', 'Brinquedos (para quem, idade, sugestão)', f.brinquedos_obs, 'Ex.: Anthony 8 anos – bola; Darllan 12 – jogo')}
    ${texto('visita1_obs', 'Anotações da 1ª visita', f.visita1_obs)}
    ${texto('visita2_obs', 'Anotações da 2ª visita (culto e cesta)', f.visita2_obs)}
    ${caixa('visita1_feita', '1ª visita feita', f.visita1_feita)}
    ${caixa('culto_feito', 'Culto de Natal feito', f.culto_feito)}
    ${caixa('cesta_entregue', 'Cesta de Natal entregue', f.cesta_entregue)}
    ${caixa('brinquedos_entregues', 'Brinquedos entregues', f.brinquedos_entregues)}
    ${caixa('conferir', '⚠️ Dados a conferir (telefone/endereço/moradores com erro)', f.conferir)}
    ${!nova && S.papel === 'admin' ? `<hr><button class="btn vermelho mini" id="btRemover">Remover família da campanha</button>` : ''}
    ${!nova ? `<hr><button class="btn contorno mini" id="btHist">🕘 Ver histórico de alterações</button> <button class="btn contorno mini" onclick="window.print()">🖨️ Imprimir ficha</button><div id="hist"></div>` : ''}
  </div>
  <div class="salvar-barra ${nova ? 'on' : ''}"><button class="btn grande" id="btSalvar">💾 ${nova ? 'Cadastrar família' : 'Salvar alterações'}</button></div>`;

  // ---- moradores
  const pintarMembros = () => {
    $('#membros').innerHTML = membros.map((m, i) => `
      <div class="membro" data-i="${i}">
        <div class="linha"><input class="cresce" data-m="nome" placeholder="Nome" value="${esc(m.nome)}"><button class="btn contorno mini" data-rem="${i}" aria-label="Remover">✕</button></div>
        <div class="grade3" style="margin-top:6px">
          <input data-m="idade" type="number" inputmode="numeric" min="0" max="120" placeholder="Idade" value="${esc(m.idade ?? '')}">
          <select data-m="sexo"><option value="">Sexo</option><option value="M" ${sexoCurto(m.sexo) === 'M' ? 'selected' : ''}>M</option><option value="F" ${sexoCurto(m.sexo) === 'F' ? 'selected' : ''}>F</option></select>
          <input data-m="parentesco" placeholder="Parentesco" list="listaParent" value="${esc(m.parentesco ?? '')}">
        </div>
      </div>`).join('') + `<datalist id="listaParent">${['Responsável', 'Beneficiário', 'Mãe', 'Pai', 'Filho(a)', 'Irmão', 'Irmã', 'Avó', 'Avô', 'Tio(a)', 'Neto(a)', 'Primo(a)', 'Padrasto', 'Madrasta', 'Cônjuge', 'Outro'].map(p => `<option>${p}`).join('')}</datalist>`;
    const c = contarMembros([{ membros }]);
    $('#resumoMembros').textContent = `${c.pessoas} pessoas · ${c['criança']} crianças · ${c.adolescente} adolescentes · ${c.jovem} jovens · ${c.adulto} adultos · ${c.idoso} idosos${c['sem idade'] ? ' · ' + c['sem idade'] + ' sem idade' : ''}`;
  };
  pintarMembros();
  $('#membros').addEventListener('input', e => {
    const box = e.target.closest('.membro'); if (!box || !e.target.dataset.m) return;
    membros[+box.dataset.i][e.target.dataset.m] = e.target.value; marcarSujo();
    if (e.target.dataset.m === 'idade') { const c = contarMembros([{ membros }]); $('#resumoMembros').textContent = `${c.pessoas} pessoas · ${c['criança']} crianças · ${c.adolescente} adolescentes · ${c.jovem} jovens · ${c.adulto} adultos · ${c.idoso} idosos`; }
  });
  $('#membros').addEventListener('change', e => { const box = e.target.closest('.membro'); if (box && e.target.dataset.m) { membros[+box.dataset.i][e.target.dataset.m] = e.target.value; marcarSujo(); } });
  $('#membros').addEventListener('click', e => { const b = e.target.closest('[data-rem]'); if (!b) return; const m = membros[+b.dataset.rem]; if (m.nome && !confirm(`Tirar ${m.nome} da lista de moradores?`)) return; membros.splice(+b.dataset.rem, 1); marcarSujo(); pintarMembros(); });
  $('#btAddMembro').onclick = () => { membros.push({ nome: '', idade: '', sexo: '', parentesco: '' }); marcarSujo(); pintarMembros(); const ins = $$('#membros [data-m=nome]'); ins[ins.length - 1].focus(); };
  $('#formFamilia').addEventListener('input', e => { if (e.target.dataset.c) marcarSujo(); });
  $('#formFamilia').addEventListener('change', e => { if (e.target.dataset.c) marcarSujo(); });

  // ---- juntar o que mudou
  const coletar = () => {
    const p = {};
    $$('#formFamilia [data-c]').forEach(el => {
      const k = el.dataset.c; let v = el.type === 'checkbox' ? el.checked : el.value.trim();
      if (k === 'pessoas_casa') v = v === '' ? null : parseInt(v, 10);
      const antes = orig[k];
      if (el.type === 'checkbox') { if (!!antes !== v) p[k] = v; }
      else if ((antes ?? '') === '' ? v !== '' && v !== null : String(antes) !== String(v ?? '')) p[k] = v === '' ? null : v;
    });
    const limpos = membros.filter(m => !vazio(m.nome) || !vazio(m.idade)).map(m => ({ nome: (m.nome || '').trim(), idade: m.idade === '' || m.idade == null ? '' : String(m.idade).trim(), sexo: m.sexo || '', parentesco: (m.parentesco || '').trim() }));
    if (JSON.stringify(limpos) !== JSON.stringify(orig.membros || [])) p.membros = limpos;
    // datas de visita automáticas
    if (p.visita1_feita === true && !orig.visita1_em) { p.visita1_em = agoraISO(); p.visita1_por = S.quem; }
    if (p.cesta_entregue === true && !orig.cesta_em) { p.cesta_em = agoraISO(); p.cesta_por = S.quem; }
    return p;
  };
  $('#btSalvar').onclick = async () => {
    const p = coletar();
    if (nova) {
      if (vazio(p.responsavel)) return aviso('Escreva pelo menos o nome do responsável.');
      p.origem = 'manual'; p.cidade = p.cidade || 'Goiânia';
    }
    if (!Object.keys(p).length) { S.sujo = false; return aviso('Nada mudou.'); }
    await gravar('natal_salvar_familia', 'familias', f.id, p, nova ? { token: uid(), membros: [], ativo: true } : null);
    S.sujo = false; aviso(nova ? 'Família cadastrada ✓' : 'Salvo ✓');
    if (nova) location.hash = '#/f/' + f.id; else render();
  };
  if (nova) return;

  // ---- botões rápidos
  const rapido = async (patch, msg) => {
    if (S.sujo) { const p = coletar(); Object.assign(p, patch); patch = p; }
    await gravar('natal_salvar_familia', 'familias', f.id, patch); S.sujo = false; aviso(msg); render();
  };
  const bV1 = $('#btV1'); if (bV1) bV1.onclick = () => rapido({ visita1_feita: true, visita1_em: agoraISO(), visita1_por: S.quem }, '1ª visita registrada ✓');
  const bC = $('#btCesta'); if (bC) bC.onclick = () => { if (confirm('Confirmar: culto feito e cesta entregue para esta família?')) rapido({ culto_feito: true, cesta_entregue: true, cesta_em: agoraISO(), cesta_por: S.quem, visita1_feita: true, ...(orig.visita1_em ? {} : { visita1_em: agoraISO(), visita1_por: S.quem }) }, 'Cesta registrada ✓ Feliz Natal!'); };
  $('#btCopiaLink').onclick = async () => { const l = linkFamilia(f); try { await navigator.clipboard.writeText(msgMorador(f)); aviso('Mensagem com o link copiada ✓'); } catch (_) { prompt('Copie o link:', l); } };
  const bRem = $('#btRemover'); if (bRem) bRem.onclick = async () => { if (!confirm(`Remover ${f.responsavel} da campanha? (Fica guardada no histórico e pode ser recuperada pelo banco.)`)) return; await gravar('natal_salvar_familia', 'familias', f.id, { ativo: false }); S.familias = S.familias.filter(x => x.id !== f.id); guardarCache(); S.sujo = false; location.hash = '#/familias'; };
  $('#btHist').onclick = async () => {
    $('#hist').innerHTML = '<p class="muted peq">Carregando…</p>';
    try {
      const h = await chamar('natal_historico', { p_codigo: S.codigo, p_ref: f.id });
      $('#hist').innerHTML = (h || []).map(x => `<div class="diff"><b>${fmtData(x.em)}</b> · ${esc(x.quem || '')}<br><span class="muted">${esc(Object.keys(x.detalhe || {}).join(', '))}</span></div>`).join('') || '<p class="muted peq">Sem histórico.</p>';
    } catch (e) { $('#hist').innerHTML = `<p class="muted peq">${e.rede ? 'Sem sinal agora.' : esc(e.message)}</p>`; }
  };

  // ---- localização
  $('#btPorta').onclick = async () => {
    const info = $('#gpsInfo');
    info.innerHTML = '<p class="faixa azul">Pegando o GPS… fique parado na porta da casa.</p>';
    try {
      const pos = await capturarGPS((m, parar) => {
        info.innerHTML = `<p class="faixa azul">Precisão atual: ±${m.prec} m ${m.prec > 30 ? '(melhorando…)' : ''}</p><button class="btn contorno mini" id="btUsarJa">Usar assim mesmo</button>`;
        $('#btUsarJa').onclick = parar;
      });
      const { p, msg } = patchLocalizacao(orig, 'caravaneiro', pos.lat, pos.lng, pos.prec);
      await gravar('natal_salvar_familia', 'familias', f.id, p);
      const texto = `📍 Casa da família ${f.responsavel}${f.endereco ? '\n' + f.endereco : ''}${f.bairro ? ' – ' + f.bairro : ''}\n${linkMapa(pos.lat, pos.lng)}\n(gravada na porta por ${S.quem}, precisão ±${pos.prec} m)`;
      S.sujo = false; render();
      $('#gpsInfo').innerHTML = `<div class="faixa ${p.loc_divergente ? 'vermelho' : 'verde'}">${esc(msg)}</div>
        <a class="btn zap grande" href="https://wa.me/?text=${encodeURIComponent(texto)}" target="_blank" rel="noopener">💬 Enviar esta localização no meu WhatsApp</a>`;
      $('#gpsInfo').scrollIntoView({ behavior: 'smooth', block: 'center' });
    } catch (e) { info.innerHTML = `<p class="faixa vermelho">${esc(e.message)}</p>`; }
  };
  $('#btCola').onclick = async () => {
    const txt = $('#locCola').value.trim(); if (!txt) return aviso('Cole o link primeiro.');
    const c = lerLocalizacao(txt);
    const origem = ($('input[name=locQuem]:checked') || {}).value || 'familia';
    if (!c) {
      if (!/^https?:\/\//i.test(txt)) return aviso('Não reconheci uma localização nesse texto.');
      await gravar('natal_salvar_familia', 'familias', f.id, { loc_link: txt });
      S.sujo = false; render(); return aviso('Link guardado. (É um link encurtado: abra uma vez e grave na porta quando chegar.)', 5000);
    }
    const { p, msg } = patchLocalizacao(orig, origem, c.lat, c.lng, null);
    await gravar('natal_salvar_familia', 'familias', f.id, p); S.sujo = false; render(); aviso(msg, 5000);
  };
  if ((temLoc || f.fam_lat != null) && window.L) {
    setTimeout(() => {
      const el = $('#mapaMini'); if (!el) return;
      mapaObj = L.map(el, { zoomControl: true, attributionControl: false });
      L.tileLayer('https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png', { maxZoom: 19 }).addTo(mapaObj);
      const pts = [];
      if (temLoc) { L.circleMarker([f.lat, f.lng], { radius: 10, color: '#fff', weight: 2, fillColor: f.loc_origem === 'caravaneiro' ? '#2f7d57' : '#d69e2e', fillOpacity: 1 }).addTo(mapaObj).bindTooltip(f.loc_origem === 'caravaneiro' ? 'Gravada na porta' : 'Enviada pelo morador'); pts.push([f.lat, f.lng]); }
      if (f.fam_lat != null && f.loc_divergente) { L.circleMarker([f.fam_lat, f.fam_lng], { radius: 9, color: '#fff', weight: 2, fillColor: '#c53030', fillOpacity: 1 }).addTo(mapaObj).bindTooltip('Enviada pelo morador'); pts.push([f.fam_lat, f.fam_lng]); if (pts.length === 2) L.polyline(pts, { color: '#c53030', dashArray: '6 6' }).addTo(mapaObj); }
      if (pts.length > 1) mapaObj.fitBounds(pts, { padding: [30, 30] }); else mapaObj.setView(pts[0], 17);
    }, 30);
  }
}
function msgMorador(f) {
  return `Olá${f.responsavel && f.responsavel !== '(sem nome)' ? ', ' + primeiroNome(f.responsavel) : ''}! Aqui é da ${S.config.campanha || CAMPANHA_PADRAO} do Centro Espírita Irmão Áureo. 🎄\n` +
    `Para a nossa visita chegar certinho na sua casa, confira seus dados neste link e, quando estiver em casa, toque em "Enviar minha localização":\n${linkFamilia(f)}`;
}

/* ------------------------------------------------------------ lista de brinquedos */
function telaBrinquedos() {
  titulo('Brinquedos', 'Crianças até 12 anos por idade e sexo', true);
  const m = contarMembros(S.familias);
  const ks = Object.keys(m.brinquedos).sort((a, b) => parseInt(a) - parseInt(b) || a.localeCompare(b));
  const criancas = [];
  S.familias.forEach(f => (f.membros || []).forEach(x => { const i = idadeNum(x); if (i !== null && i < 13) criancas.push({ f, x, i }); }));
  criancas.sort((a, b) => a.i - b.i);
  $('#tela').innerHTML = `
  <div class="card"><h3>🎁 Quantidade por faixa</h3>${ks.map(k => `<div class="diff">${esc(k)}: <b>${m.brinquedos[k]}</b></div>`).join('') || '<p class="muted">Nenhuma criança com idade informada.</p>'}</div>
  <div class="card"><h3>Lista de crianças</h3>${criancas.map(c => `<div class="diff"><b>${esc(c.x.nome || '(sem nome)')}</b> · ${c.i} anos ${sexoCurto(c.x.sexo) || ''}<br><a href="#/f/${c.f.id}" class="peq">${esc(c.f.responsavel)}</a> ${c.f.brinquedos_entregues ? '<span class="selo verde">entregue</span>' : ''}</div>`).join('') || '<p class="muted">—</p>'}</div>
  <p class="muted peq">Moradores sem idade não entram aqui: ${m['sem idade']}. Vale perguntar na 1ª visita.</p>`;
}

/* ------------------------------------------------------------ mapa */
function telaMapa() {
  titulo('Mapa das casas');
  const eqs = equipes();
  $('#tela').innerHTML = `
  <div class="linha" style="margin-bottom:8px">
    ${eqs.length ? `<select id="mEquipe" class="cresce"><option value="">Todas as equipes</option>${eqs.map(e => `<option ${S.filtro.equipe === e ? 'selected' : ''}>${esc(e)}</option>`).join('')}</select>` : ''}
    <button class="btn sec mini" id="mEu">🎯 Onde estou</button>
  </div>
  <div id="mapa"></div>
  <div class="peq" style="margin-top:6px"><span class="leg"><i style="background:#c53030"></i>falta 1ª visita</span><span class="leg"><i style="background:#d69e2e"></i>1ª visita feita</span>
    <span class="leg"><i style="background:#2f7d57"></i>cesta entregue</span><span class="leg"><i style="background:#6b3fa0"></i>infortúnio oculto</span></div>
  <p class="muted peq" id="mSemLoc"></p>`;
  if (!window.L) { $('#mapa').innerHTML = '<p class="centro muted" style="padding:40px">O mapa precisa de internet para abrir.</p>'; return; }
  mapaObj = L.map('mapa', { attributionControl: false });
  L.tileLayer('https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png', { maxZoom: 19 }).addTo(mapaObj);
  const camada = L.layerGroup().addTo(mapaObj);
  const pintar = () => {
    camada.clearLayers(); const pts = [];
    const fs = S.familias.filter(f => !S.filtro.equipe || f.equipe === S.filtro.equipe);
    fs.filter(f => f.lat != null).forEach(f => {
      const s = situacao(f);
      L.circleMarker([f.lat, f.lng], { radius: 9, color: f.loc_divergente ? '#000' : '#fff', weight: 2, fillColor: s.pino, fillOpacity: 1 }).addTo(camada)
        .bindPopup(`<b>${esc(f.responsavel)}</b><br>${esc(f.endereco || '')}<br>${s.txt}${f.loc_divergente ? '<br><b>⚠️ localizações diferentes</b>' : ''}<br><a href="#/f/${f.id}">Abrir ficha</a> · <a href="${linkIr(f.lat, f.lng)}" target="_blank" rel="noopener">Ir</a>`);
      pts.push([f.lat, f.lng]);
    });
    S.infortunios.filter(i => i.lat != null).forEach(i => {
      L.circleMarker([i.lat, i.lng], { radius: 8, color: '#fff', weight: 2, fillColor: '#6b3fa0', fillOpacity: 1 }).addTo(camada)
        .bindPopup(`<b>${esc(i.nome)}</b> (infortúnio)<br>${i.cesta_entregue ? 'cesta entregue' : 'sem cesta'}<br><a href="#/i/${i.id}">Abrir</a> · <a href="${linkIr(i.lat, i.lng)}" target="_blank" rel="noopener">Ir</a>`);
      pts.push([i.lat, i.lng]);
    });
    if (pts.length) mapaObj.fitBounds(pts, { padding: [30, 30], maxZoom: 16 }); else mapaObj.setView([-16.6869, -49.2648], 12); // Goiânia
    const sem = fs.filter(f => f.lat == null).length;
    $('#mSemLoc').innerHTML = sem ? `${sem} família(s) ainda sem localização não aparecem no mapa. <a href="#/familias" id="mVerSem">Ver quais</a>` : '';
    const v = $('#mVerSem'); if (v) v.onclick = () => { S.filtro.status = 'sem_loc'; };
  };
  pintar();
  const me = $('#mEquipe'); if (me) me.onchange = () => { S.filtro.equipe = me.value; pintar(); };
  $('#mEu').onclick = () => {
    if (!navigator.geolocation) return aviso('GPS indisponível.');
    navigator.geolocation.getCurrentPosition(p => { const c = [p.coords.latitude, p.coords.longitude]; L.circleMarker(c, { radius: 7, color: '#1f5fa8', fillColor: '#4a90e2', fillOpacity: 1 }).addTo(camada).bindTooltip('Você'); mapaObj.setView(c, 16); },
      () => aviso('Não consegui sua posição.'), { enableHighAccuracy: true, timeout: 15000 });
  };
}

/* ------------------------------------------------------------ rota do dia */
function telaRota() {
  titulo('Rota do dia', 'Casas da equipe em ordem de proximidade');
  const eqs = equipes();
  const etapa = localStorage.getItem('natal_rota_etapa') || 'v1';
  const eq = S.filtro.equipe || S.equipe || '';
  $('#tela').innerHTML = `
  <div class="card">
    <label for="rEq">Equipe</label>
    <select id="rEq"><option value="">Todas as famílias</option>${eqs.map(e => `<option ${eq === e ? 'selected' : ''}>${esc(e)}</option>`).join('')}</select>
    <label for="rEt">Visita</label>
    <select id="rEt"><option value="v1" ${etapa === 'v1' ? 'selected' : ''}>1ª visita (conhecer a família)</option><option value="v2" ${etapa === 'v2' ? 'selected' : ''}>2ª visita (culto e cesta)</option></select>
    <button class="btn grande" id="rMontar" style="margin-top:12px">🚗 Montar rota a partir de onde estou</button>
  </div>
  <div id="rRes"></div>`;
  const montar = async (usarGPS) => {
    const e = $('#rEq').value, et = $('#rEt').value; localStorage.setItem('natal_rota_etapa', et);
    const pend = S.familias.filter(f => (!e || f.equipe === e) && (et === 'v1' ? !f.visita1_feita : !f.cesta_entregue));
    const com = pend.filter(f => f.lat != null), sem = pend.filter(f => f.lat == null);
    let origem = null;
    if (usarGPS) { $('#rRes').innerHTML = '<p class="faixa azul">Pegando sua posição…</p>'; try { origem = await new Promise((ok, no) => navigator.geolocation.getCurrentPosition(p => ok([p.coords.latitude, p.coords.longitude]), no, { enableHighAccuracy: true, timeout: 15000 })); } catch (_) { aviso('Sem GPS: montei a rota sem ponto de partida.'); } }
    // vizinho mais próximo
    const ordem = []; const resto = [...com]; let atual = origem || (resto[0] ? [resto[0].lat, resto[0].lng] : null);
    while (resto.length) { let mi = 0, md = Infinity; resto.forEach((f, i) => { const d = distancia(atual[0], atual[1], f.lat, f.lng); if (d < md) { md = d; mi = i; } }); const f = resto.splice(mi, 1)[0]; ordem.push({ f, d: md }); atual = [f.lat, f.lng]; }
    const blocos = []; for (let i = 0; i < ordem.length; i += 9) blocos.push(ordem.slice(i, i + 9));
    const linkBloco = (b, i) => { const pts = b.map(o => `${o.f.lat},${o.f.lng}`); const dest = pts.pop(); const ori = i === 0 && origem ? `&origin=${origem[0]},${origem[1]}` : ''; return `https://www.google.com/maps/dir/?api=1${ori}&destination=${dest}${pts.length ? '&waypoints=' + encodeURIComponent(pts.join('|')) : ''}&travelmode=driving`; };
    $('#rRes').innerHTML = `
      ${ordem.length ? blocos.map((b, i) => `<a class="btn grande" style="margin:6px 0" href="${linkBloco(b, i)}" target="_blank" rel="noopener">🧭 Abrir no Google Maps ${blocos.length > 1 ? `(parte ${i + 1}: casas ${i * 9 + 1}–${i * 9 + b.length})` : `(${b.length} casas)`}</a>`).join('') : ''}
      ${ordem.map((o, i) => `<a class="item" href="#/f/${o.f.id}"><div class="card"><div class="item-nome">${i + 1}. ${esc(o.f.responsavel)}</div><div class="muted peq">${esc(o.f.endereco || '')}${o.f.bairro ? ' · ' + esc(o.f.bairro) : ''}${isFinite(o.d) && (i > 0 || origem) ? ' · ' + fmtDist(o.d) + ' do ponto anterior' : ''}</div></div></a>`).join('')}
      ${!ordem.length && !sem.length ? '<p class="centro muted">Nenhuma casa pendente para esta equipe. 🎉</p>' : ''}
      ${sem.length ? `<h2>Sem localização (${sem.length})</h2><p class="muted peq">Use o endereço ou ligue antes. Ao chegar, grave a localização na porta.</p>` + sem.map(f => `<a class="item" href="#/f/${f.id}"><div class="card"><div class="item-nome">${esc(f.responsavel)}</div><div class="muted peq">${esc(f.endereco || 'sem endereço')}${f.bairro ? ' · ' + esc(f.bairro) : ''}</div></div></a>`).join('') : ''}`;
  };
  $('#rMontar').onclick = () => montar(true);
  $('#rEq').onchange = () => { S.filtro.equipe = $('#rEq').value; montar(false); };
  $('#rEt').onchange = () => montar(false);
  montar(false);
}

/* ------------------------------------------------------------ infortúnios ocultos */
function telaInfortunios() {
  titulo('Infortúnios ocultos', 'Pessoas não cadastradas que recebem as cestas que sobram');
  const I = [...S.infortunios].sort((a, b) => (a.cesta_entregue - b.cesta_entregue) || semAcento(a.nome).localeCompare(semAcento(b.nome)));
  const total = parseInt(S.config.total_cestas, 10) || 0, entregues = I.filter(i => i.cesta_entregue).length;
  $('#tela').innerHTML = `
  <div class="faixa ouro">${total ? `Sobram <b>${total - S.familias.length}</b> cestas para os infortúnios · já entregues <b>${entregues}</b> · ainda disponíveis <b>${Math.max(0, total - S.familias.length - entregues)}</b>` : `Já entregues a infortúnios: <b>${entregues}</b> (informe o total de cestas em Ajustes para ver as sobras).`}</div>
  <a class="btn roxo grande" href="#/i/nova">➕ Registrar pessoa / família em dificuldade</a>
  ${I.map(i => `<a class="item" href="#/i/${i.id}"><div class="card"><div class="item-nome">${esc(i.nome)}</div>
    <div class="muted peq">${esc([i.endereco, i.bairro].filter(Boolean).join(' · ') || 'sem endereço')}${i.pessoas ? ` · ${i.pessoas} pessoas` : ''}${i.indicado_por ? ` · indicado por ${esc(i.indicado_por)}` : ''}</div>
    <div style="margin-top:6px">${i.cesta_entregue ? `<span class="selo verde">cesta entregue ${fmtData(i.cesta_em, false)}</span>` : '<span class="selo roxo">aguardando cesta</span>'}${i.lat == null ? '<span class="selo vermelho">sem localização</span>' : '<span class="selo verde">📍</span>'}</div>
  </div></a>`).join('') || '<p class="centro muted">Nenhum registro ainda.</p>'}`;
}
function telaInfortunio(id) {
  const nova = id === 'nova';
  const orig = nova ? { id: uid() } : S.infortunios.find(i => i.id === id);
  if (!orig) { titulo('Infortúnio', '', true); $('#tela').innerHTML = '<p class="centro muted">Registro não encontrado.</p>'; return; }
  const it = { ...orig };
  titulo(nova ? 'Novo infortúnio oculto' : it.nome, 'Infortúnio oculto', true);
  let loc = it.lat != null ? { lat: it.lat, lng: it.lng, prec: it.loc_precisao } : null;
  $('#tela').innerHTML = `
  <div class="card" id="formInf">
    ${campo('nome', 'Nome (ou apelido / como é conhecido)', '', it.nome)}
    ${campo('endereco', 'Endereço / onde encontrar', '', it.endereco)}
    ${campo('bairro', 'Setor / Bairro', '', it.bairro)}
    ${campo('telefone', 'Telefone', 'inputmode=tel', it.telefone)}
    ${campo('referencia', 'Ponto de referência', '', it.referencia)}
    <div class="grade"><div><label>Pessoas</label><input data-c="pessoas" type="number" inputmode="numeric" min="0" value="${esc(it.pessoas ?? '')}"></div>
      <div><label>Crianças</label><input data-c="criancas" type="number" inputmode="numeric" min="0" value="${esc(it.criancas ?? '')}"></div></div>
    ${texto('situacao', 'Situação (o que está passando)', it.situacao)}
    ${campo('indicado_por', 'Quem indicou / encontrou', '', it.indicado_por ?? (nova ? S.quem : ''))}
    ${texto('obs', 'Observações', it.obs)}
    <hr>
    <p class="peq" id="iLoc">${loc ? `📍 Localização gravada${loc.prec ? ` (±${loc.prec} m)` : ''} · <a href="${linkIr(loc.lat, loc.lng)}" target="_blank" rel="noopener">Ir até lá</a>` : 'Sem localização.'}</p>
    <button class="btn sec" id="iGps">📍 Estou no local: gravar localização</button>
    <div id="iZap"></div>
    ${caixa('cesta_entregue', '🧺 Cesta entregue', it.cesta_entregue)}
    ${!nova ? `<hr><button class="btn contorno mini" id="iVirar">➡️ Passar para as famílias cadastradas</button>` : ''}
  </div>
  <div class="salvar-barra ${nova ? 'on' : ''}"><button class="btn roxo grande" id="iSalvar">💾 ${nova ? 'Registrar' : 'Salvar'}</button></div>`;
  $('#formInf').addEventListener('input', () => marcarSujo()); $('#formInf').addEventListener('change', () => marcarSujo());
  const coletar = () => {
    const p = {};
    $$('#formInf [data-c]').forEach(el => {
      const k = el.dataset.c; let v = el.type === 'checkbox' ? el.checked : el.value.trim();
      if (k === 'pessoas' || k === 'criancas') v = v === '' ? null : parseInt(v, 10);
      if (el.type === 'checkbox' ? !!orig[k] !== v : String(orig[k] ?? '') !== String(v ?? '')) p[k] = v === '' ? null : v;
    });
    if (loc && (loc.lat !== orig.lat || loc.lng !== orig.lng)) Object.assign(p, { lat: loc.lat, lng: loc.lng, loc_precisao: loc.prec });
    if (p.cesta_entregue === true) { p.cesta_em = agoraISO(); p.cesta_por = S.quem; }
    return p;
  };
  $('#iGps').onclick = async () => {
    $('#iLoc').textContent = 'Pegando o GPS…';
    try {
      loc = await capturarGPS(m => { $('#iLoc').textContent = `Precisão atual: ±${m.prec} m…`; });
      marcarSujo(); $('#iLoc').innerHTML = `📍 Localização pega (±${loc.prec} m). Toque em Salvar.`;
      const txt = `📍 Infortúnio oculto: ${$('[data-c=nome]').value || ''}\n${linkMapa(loc.lat, loc.lng)}`;
      $('#iZap').innerHTML = `<a class="btn zap mini" style="margin-top:8px" href="https://wa.me/?text=${encodeURIComponent(txt)}" target="_blank" rel="noopener">💬 Enviar no meu WhatsApp</a>`;
    } catch (e) { $('#iLoc').textContent = e.message; }
  };
  $('#iSalvar').onclick = async () => {
    const p = coletar();
    if (nova && vazio(p.nome)) return aviso('Escreva pelo menos um nome ou apelido.');
    if (!Object.keys(p).length) { S.sujo = false; return aviso('Nada mudou.'); }
    await gravar('natal_salvar_infortunio', 'infortunios', it.id, p, nova ? { ativo: true } : null);
    S.sujo = false; aviso('Salvo ✓'); location.hash = '#/infortunios';
  };
  const v = $('#iVirar'); if (v) v.onclick = async () => {
    if (!confirm(`Criar uma ficha de família para ${it.nome}? O registro de infortúnio continua guardado.`)) return;
    const nid = uid();
    await gravar('natal_salvar_familia', 'familias', nid, { responsavel: it.nome, endereco: it.endereco, bairro: it.bairro, telefone: it.telefone, referencia: it.referencia,
      relato: [it.situacao, it.obs].filter(Boolean).join('\n'), origem: 'infortunio', lat: it.lat, lng: it.lng, loc_precisao: it.loc_precisao, loc_origem: it.lat != null ? 'caravaneiro' : null,
      loc_em: it.lat != null ? (it.atualizado_em || agoraISO()) : null, cesta_entregue: !!it.cesta_entregue, cesta_em: it.cesta_em, cesta_por: it.cesta_por, conferir: true, cidade: 'Goiânia' }, { token: uid(), membros: [], ativo: true });
    await gravar('natal_salvar_infortunio', 'infortunios', it.id, { obs: [it.obs, 'Passou para as famílias cadastradas em ' + fmtData(agoraISO())].filter(Boolean).join('\n') });
    S.sujo = false; location.hash = '#/f/' + nid;
  };
}

/* ------------------------------------------------------------ correções enviadas pelos moradores */
const NOMES_CAMPOS = { endereco: 'Endereço', bairro: 'Bairro', cep: 'CEP', telefone: 'Telefone', telefone2: 'Outro telefone', referencia: 'Ponto de referência', membros: 'Moradores', recado: 'Recado do morador', localizacao: 'Localização' };
function telaCorrecoes() {
  titulo('Correções dos moradores', 'Aceite ou recuse o que cada família mandou', true);
  const lista = S.correcoes.map(c => ({ c, f: S.familias.find(f => f.id === c.familia_id) })).filter(x => x.f);
  $('#tela').innerHTML = (lista.length ? '' : '<p class="centro muted" style="margin-top:30px">Nenhuma correção esperando revisão.</p>') + lista.map(({ c, f }) => {
    const d = c.dados || {}; const linhas = [];
    ['endereco', 'bairro', 'cep', 'telefone', 'telefone2', 'referencia'].forEach(k => { if (k in d && String(d[k] ?? '') !== String(f[k] ?? '')) linhas.push(`<label class="check diff"><input type="checkbox" data-k="${k}" checked> <span><b>${NOMES_CAMPOS[k]}:</b> <s>${esc(f[k] || '—')}</s> → <ins>${esc(d[k] || '—')}</ins></span></label>`); });
    if (Array.isArray(d.membros) && JSON.stringify(d.membros.map(m => [m.nome, String(m.idade ?? ''), m.sexo, m.parentesco])) !== JSON.stringify((f.membros || []).map(m => [m.nome, String(m.idade ?? ''), m.sexo, m.parentesco])))
      linhas.push(`<label class="check diff"><input type="checkbox" data-k="membros" checked> <span><b>Moradores:</b><br>${d.membros.map(m => `${esc(m.nome)}${m.idade ? ', ' + esc(m.idade) + ' anos' : ''}${m.parentesco ? ' (' + esc(m.parentesco) + ')' : ''}`).join('<br>')}</span></label>`);
    if (d.lat != null) {
      const prev = f.lat != null && f.loc_origem === 'caravaneiro' ? distancia(d.lat, d.lng, f.lat, f.lng) : null;
      linhas.push(`<label class="check diff"><input type="checkbox" data-k="localizacao" checked> <span><b>Localização enviada pelo morador</b>${d.precisao ? ` (±${d.precisao} m)` : ''} · <a href="${linkMapa(d.lat, d.lng)}" target="_blank" rel="noopener">ver</a>${prev !== null ? `<br>${prev <= LIMITE_METROS ? `Bate com a gravada na porta (${fmtDist(prev)}) — não será usada.` : `⚠️ Está a ${fmtDist(prev)} da gravada na porta.`}` : ''}</span></label>`);
    }
    if (d.recado) linhas.push(`<div class="diff"><b>Recado:</b> ${esc(d.recado)}</div>`);
    return `<div class="card" data-id="${c.id}"><div class="item-nome"><a href="#/f/${f.id}">${esc(f.responsavel)}</a></div><div class="muted peq">enviado ${fmtData(c.criado_em)}</div>
      ${linhas.join('') || '<p class="muted peq">Morador confirmou os dados sem mudanças.</p>'}
      <div class="botoes"><button class="btn" data-ac="1">Aceitar marcados</button><button class="btn contorno" data-ac="0">Recusar tudo</button></div></div>`;
  }).join('');
  $$('#tela [data-ac]').forEach(b => b.onclick = async () => {
    const card = b.closest('[data-id]'); const c = S.correcoes.find(x => x.id === card.dataset.id); const f = S.familias.find(x => x.id === c.familia_id);
    const aceitar = b.dataset.ac === '1'; const d = c.dados || {}; let patch = {}, msg = '';
    if (aceitar) {
      $$('input[data-k]:checked', card).forEach(i => {
        const k = i.dataset.k;
        if (k === 'localizacao') { const r = patchLocalizacao(f, 'familia', d.lat, d.lng, d.precisao); Object.assign(patch, r.p); msg = r.msg; }
        else if (k === 'membros') patch.membros = d.membros.map(m => ({ nome: m.nome || '', idade: m.idade ?? '', sexo: m.sexo || '', parentesco: m.parentesco || '' }));
        else patch[k] = d[k];
      });
      if (d.recado) patch.relato = [f.relato, `Recado do morador (${fmtData(c.criado_em, false)}): ${d.recado}`].filter(Boolean).join('\n');
    }
    b.disabled = true;
    try {
      if (aceitar && Object.keys(patch).length) aplicarLocal('familias', f.id, patch);
      await chamar('natal_revisar_correcao', { p_codigo: S.codigo, p_quem: S.quem, p_id: c.id, p_aceitar: aceitar, p_patch: patch });
      S.correcoes = S.correcoes.filter(x => x.id !== c.id); guardarCache();
      aviso(aceitar ? (msg || 'Correção aceita ✓') : 'Correção recusada', 4000); render();
    } catch (e) { b.disabled = false; aviso(e.rede ? 'Sem sinal. Tente de novo quando tiver internet.' : 'Erro: ' + traduzErro(e.message), 4000); }
  });
}

/* ------------------------------------------------------------ importar planilha */
const MAPA_IMPORT = [
  ['grupo', 'Código / nº da família (agrupa as linhas)', ['codigo familia', 'cod familia', 'familia', 'id familia', 'n familia', 'numero familia', 'cod']],
  ['responsavel', 'Nome do responsável', ['responsavel', 'nome do responsavel', 'titular', 'nome responsavel']],
  ['cpf', 'CPF', ['cpf']], ['nis', 'NIS', ['nis', 'n nis', 'nº nis']],
  ['programa', 'Programa', ['programa', 'projeto']],
  ['endereco', 'Endereço', ['endereco', 'rua', 'logradouro', 'endereco completo']],
  ['bairro', 'Setor / Bairro', ['bairro', 'setor', 'setor bairro']], ['cep', 'CEP', ['cep']], ['cidade', 'Cidade', ['cidade', 'municipio']],
  ['telefone', 'Telefone', ['telefone', 'fone', 'celular', 'contato', 'whatsapp', 'tel']], ['referencia', 'Ponto de referência', ['referencia', 'ponto de referencia']],
  ['nome', 'Nome do morador (uma pessoa por linha)', ['nome', 'nome do morador', 'morador', 'membro', 'nome completo', 'assistido', 'participante']],
  ['idade', 'Idade', ['idade']], ['nascimento', 'Data de nascimento', ['nascimento', 'data de nascimento', 'data nasc', 'dt nasc', 'dn']],
  ['sexo', 'Sexo', ['sexo', 'genero']], ['parentesco', 'Parentesco', ['parentesco', 'grau de parentesco', 'vinculo', 'relacao']],
  ['moradia', 'Moradia (própria/alugada)', ['moradia', 'casa', 'tipo de moradia']], ['renda', 'Renda familiar', ['renda', 'renda familiar']],
  ['equipe', 'Equipe / caravana', ['equipe', 'caravana', 'grupo']]
];
function idadeDeNasc(v) {
  if (v instanceof Date) { const h = new Date(); let a = h.getFullYear() - v.getFullYear(); if (h < new Date(h.getFullYear(), v.getMonth(), v.getDate())) a--; return a >= 0 && a < 120 ? String(a) : ''; }
  const m = String(v ?? '').match(/(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{2,4})/); if (!m) return '';
  let ano = +m[3]; if (ano < 100) ano += ano > 30 ? 1900 : 2000;
  return idadeDeNasc(new Date(ano, +m[2] - 1, +m[1]));
}
function telaImportar() {
  titulo('Importar planilha', 'Excel da instituição', true);
  if (S.papel !== 'admin') { $('#tela').innerHTML = '<p class="faixa vermelho">Só a coordenação (código de administrador) pode importar.</p>'; return; }
  $('#tela').innerHTML = `
  <div class="card">
    <p class="peq">Escolha o arquivo Excel (.xlsx, .xls) ou CSV com as famílias. Pode ser <b>uma linha por família</b> ou <b>uma linha por pessoa</b> (aí o app junta as pessoas da mesma família pelo código da família ou pelo nome do responsável).</p>
    <input type="file" id="arq" accept=".xlsx,.xls,.csv,.ods">
    <p class="peq muted">Ao importar de novo, famílias que já existem (mesmo CPF, NIS ou nome do responsável) só ganham os dados que estiverem faltando. O que os caravaneiros corrigiram não é apagado.</p>
  </div>
  <div id="impPasso"></div>`;
  $('#arq').onchange = async e => {
    const file = e.target.files[0]; if (!file) return;
    $('#impPasso').innerHTML = '<p class="muted">Lendo a planilha…</p>';
    try {
      await carregarScript(XLSX_URL);
      const wb = XLSX.read(await file.arrayBuffer(), { type: 'array', cellDates: true });
      escolherAba(wb);
    } catch (err) { $('#impPasso').innerHTML = `<p class="faixa vermelho">${esc(err.message)}</p>`; }
  };
}
function escolherAba(wb) {
  const abas = wb.SheetNames;
  $('#impPasso').innerHTML = `<div class="card"><label>Aba da planilha</label><select id="aba">${abas.map(a => `<option>${esc(a)}</option>`).join('')}</select>
    <label>Linha do cabeçalho (títulos das colunas)</label><input id="linCab" type="number" min="1" value="1"><div id="impMapa"></div></div>`;
  const ler = () => {
    const ws = wb.Sheets[$('#aba').value];
    const todas = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', raw: false, dateNF: 'dd/mm/yyyy' });
    let lc = Math.max(1, parseInt($('#linCab').value, 10) || 1) - 1;
    // acha sozinho a linha do cabeçalho se a primeira estiver vazia
    if (lc === 0) { const i = todas.findIndex(r => r.filter(c => String(c).trim()).length >= 2); if (i > 0) { lc = i; $('#linCab').value = i + 1; } }
    const cab = (todas[lc] || []).map((c, i) => String(c).trim() || `Coluna ${i + 1}`);
    const linhas = todas.slice(lc + 1).filter(r => r.some(c => String(c).trim()));
    mapearColunas(cab, linhas);
  };
  $('#aba').onchange = ler; $('#linCab').onchange = ler; ler();
}
function mapearColunas(cab, linhas) {
  const usados = new Set();
  const palpite = (alts) => {
    const norm = cab.map(c => semAcento(c).replace(/[^a-z0-9 ]/g, ' ').replace(/\s+/g, ' ').trim());
    for (const a of alts) { const i = norm.findIndex((c, j) => !usados.has(j) && c === a); if (i >= 0) { usados.add(i); return i; } }
    for (const a of alts) { const i = norm.findIndex((c, j) => !usados.has(j) && c.includes(a)); if (i >= 0) { usados.add(i); return i; } }
    return -1;
  };
  const sel = {}; MAPA_IMPORT.forEach(([k, , alts]) => sel[k] = palpite(alts));
  $('#impMapa').innerHTML = `<h3 style="margin-top:14px">De qual coluna vem cada informação?</h3><p class="peq muted">${linhas.length} linhas com dados. Confira os palpites do app:</p>` +
    MAPA_IMPORT.map(([k, rot]) => `<label>${rot}</label><select data-imp="${k}"><option value="-1">— não tem —</option>${cab.map((c, i) => `<option value="${i}" ${sel[k] === i ? 'selected' : ''}>${esc(c)}${linhas[0] && linhas[0][i] ? ' · ex.: ' + esc(String(linhas[0][i]).slice(0, 30)) : ''}</option>`).join('')}</select>`).join('') +
    `<button class="btn grande" id="impPrev" style="margin-top:14px">Ver como vai ficar</button><div id="impRes"></div>`;
  $('#impPrev').onclick = () => {
    const col = {}; $$('[data-imp]').forEach(s => col[s.dataset.imp] = +s.value);
    const val = (r, k) => col[k] >= 0 ? String(r[col[k]] ?? '').trim() : '';
    if (col.responsavel < 0 && col.nome < 0) return aviso('Escolha pelo menos a coluna do responsável ou do nome.');
    const porPessoa = col.nome >= 0 && (col.grupo >= 0 || col.responsavel >= 0) && col.nome !== col.responsavel;
    const grupos = new Map(); let atualChave = null;
    linhas.forEach((r, idx) => {
      let chave;
      if (porPessoa) { chave = val(r, 'grupo') || semAcento(val(r, 'responsavel')); if (!chave) chave = atualChave; if (!chave) chave = 'linha' + idx; atualChave = chave; }
      else chave = 'linha' + idx;
      if (!grupos.has(chave)) grupos.set(chave, { linhas: [] });
      grupos.get(chave).linhas.push(r);
    });
    const novas = [], atualiza = [];
    for (const g of grupos.values()) {
      const r0 = g.linhas[0];
      const pega = k => { for (const r of g.linhas) { const v = val(r, k); if (v) return v; } return ''; };
      const fam = { programa: pega('programa'), responsavel: pega('responsavel') || val(r0, 'nome'), cpf: pega('cpf'), nis: pega('nis'), endereco: pega('endereco'), bairro: pega('bairro'),
        cep: pega('cep'), cidade: pega('cidade') || 'Goiânia', telefone: pega('telefone'), referencia: pega('referencia'), moradia: pega('moradia'), renda: pega('renda'), equipe: pega('equipe') };
      let membros = [];
      if (col.nome >= 0) membros = g.linhas.map(r => ({ nome: val(r, 'nome'), idade: val(r, 'idade') || idadeDeNasc(col.nascimento >= 0 ? r[col.nascimento] : ''), sexo: sexoCurto(val(r, 'sexo')), parentesco: val(r, 'parentesco') })).filter(m => m.nome);
      if (porPessoa) { const resp = membros.find(m => /respons|titular/.test(semAcento(m.parentesco))); if (!pega('responsavel') && resp) fam.responsavel = resp.nome; }
      else if (membros.length === 1 && semAcento(membros[0].nome) === semAcento(fam.responsavel) && !membros[0].idade && !membros[0].parentesco) membros = [];
      if (!fam.responsavel) continue;
      Object.keys(fam).forEach(k => { if (fam[k] === '') delete fam[k]; });
      fam.membros = membros;
      // já existe?
      const ex = S.familias.find(f => (fam.cpf && digitos(f.cpf) && digitos(f.cpf) === digitos(fam.cpf)) || (fam.nis && digitos(f.nis) && digitos(f.nis) === digitos(fam.nis)) || semAcento(f.responsavel) === semAcento(fam.responsavel));
      if (ex) {
        const p = {}; Object.keys(fam).forEach(k => { if (k !== 'membros' && vazio(ex[k]) && !vazio(fam[k])) p[k] = fam[k]; });
        const nomes = new Set((ex.membros || []).map(m => semAcento(m.nome)));
        const extra = membros.filter(m => !nomes.has(semAcento(m.nome)));
        if (extra.length) p.membros = [...(ex.membros || []), ...extra];
        if (Object.keys(p).length) atualiza.push({ id: ex.id, ...p });
      } else novas.push({ id: uid(), origem: 'importacao', ...fam });
    }
    $('#impRes').innerHTML = `<div class="card"><p><b>${novas.length}</b> famílias novas · <b>${atualiza.length}</b> já existentes vão ganhar dados que faltavam · ${novas.reduce((s, f) => s + f.membros.length, 0)} moradores nas novas.</p>
      ${novas.slice(0, 5).map(f => `<div class="diff"><b>${esc(f.responsavel)}</b> · ${esc(f.endereco || '')} · ${f.membros.length} moradores</div>`).join('')}${novas.length > 5 ? `<p class="muted peq">… e mais ${novas.length - 5}</p>` : ''}
      <button class="btn grande" id="impOk" ${novas.length + atualiza.length ? '' : 'disabled'}>📥 Importar agora</button></div>`;
    $('#impOk').onclick = async () => {
      const tudo = [...novas, ...atualiza]; const b = $('#impOk'); b.disabled = true;
      try {
        for (let i = 0; i < tudo.length; i += 50) {
          b.textContent = `Importando ${Math.min(i + 50, tudo.length)} de ${tudo.length}…`;
          await chamar('natal_importar', { p_codigo: S.codigo, p_quem: S.quem, p_lista: tudo.slice(i, i + 50) });
        }
        await recarregar(); aviso(`Importação concluída ✓ (${tudo.length})`, 4000); location.hash = '#/familias';
      } catch (e) { b.disabled = false; b.textContent = 'Tentar de novo'; aviso(e.rede ? 'Sem internet. Tente de novo.' : 'Erro: ' + traduzErro(e.message), 5000); }
    };
  };
}

/* ------------------------------------------------------------ exportar */
async function exportarExcel() {
  try {
    aviso('Montando o Excel…');
    await carregarScript(XLSX_URL);
    const F = [...S.familias].sort((a, b) => (a.codigo || 0) - (b.codigo || 0));
    const fams = F.map(f => { const c = contarMembros([f]); return {
      'Código': f.codigo, 'Programa': f.programa, 'Responsável': f.responsavel, 'CPF': f.cpf, 'NIS': f.nis, 'Endereço': f.endereco, 'Bairro': f.bairro, 'CEP': f.cep, 'Cidade': f.cidade,
      'Telefone': f.telefone, 'Telefone 2': f.telefone2, 'Referência': f.referencia, 'Equipe': f.equipe, 'Pessoas': c.pessoas, 'Crianças': c['criança'], 'Adolescentes': c.adolescente,
      'Jovens': c.jovem, 'Adultos': c.adulto, 'Idosos': c.idoso, 'Moradia': f.moradia, 'Pessoas na casa': f.pessoas_casa, 'Emprego': f.emprego, 'Salário': f.salario, 'Renda': f.renda, 'Benefícios': f.beneficios,
      'Latitude': f.lat, 'Longitude': f.lng, 'Link do mapa': f.lat != null ? linkMapa(f.lat, f.lng) : '', 'Localização': f.lat == null ? 'sem' : f.loc_divergente ? 'diferente do morador - conferir' : f.loc_confirmada ? 'confirmada' : f.loc_origem === 'caravaneiro' ? 'gravada na porta' : 'enviada pelo morador',
      '1ª visita': f.visita1_feita ? 'sim' : 'não', '1ª visita em': fmtData(f.visita1_em), '1ª visita por': f.visita1_por, 'Culto feito': f.culto_feito ? 'sim' : 'não', 'Cesta entregue': f.cesta_entregue ? 'sim' : 'não',
      'Cesta em': fmtData(f.cesta_em), 'Cesta por': f.cesta_por, 'Brinquedos entregues': f.brinquedos_entregues ? 'sim' : 'não', 'Dados a conferir': f.conferir ? 'sim' : 'não',
      'Relato': f.relato, 'Necessidades': f.necessidades, 'Brinquedos': f.brinquedos_obs, 'Obs. 1ª visita': f.visita1_obs, 'Obs. 2ª visita': f.visita2_obs, 'Link do morador': linkFamilia(f) }; });
    const pess = []; F.forEach(f => (f.membros || []).forEach(m => pess.push({ 'Código família': f.codigo, 'Responsável': f.responsavel, 'Nome': m.nome, 'Idade': m.idade, 'Faixa': faixa(idadeNum(m)), 'Sexo': m.sexo, 'Parentesco': m.parentesco })));
    const inf = S.infortunios.map(i => ({ 'Nome': i.nome, 'Endereço': i.endereco, 'Bairro': i.bairro, 'Telefone': i.telefone, 'Referência': i.referencia, 'Pessoas': i.pessoas, 'Crianças': i.criancas,
      'Situação': i.situacao, 'Indicado por': i.indicado_por, 'Link do mapa': i.lat != null ? linkMapa(i.lat, i.lng) : '', 'Cesta entregue': i.cesta_entregue ? 'sim' : 'não', 'Cesta em': fmtData(i.cesta_em), 'Obs.': i.obs }));
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(fams), 'Famílias');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(pess), 'Moradores');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(inf.length ? inf : [{ 'Nome': '' }]), 'Infortúnios ocultos');
    XLSX.writeFile(wb, `campanha_natal_${new Date().toISOString().slice(0, 10)}.xlsx`);
  } catch (e) { aviso('Não deu para gerar o Excel: ' + e.message, 4000); }
}
function baixarJSON(obj, nome) {
  const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([JSON.stringify(obj, null, 1)], { type: 'application/json' })); a.download = nome; a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 2000);
}

/* ------------------------------------------------------------ ajustes */
function telaAjustes() {
  titulo('Ajustes', '', true);
  const admin = S.papel === 'admin';
  $('#tela').innerHTML = `
  <div class="card">
    <h3>Você</h3>
    <label>Seu nome</label><input id="aNome" value="${esc(S.quem)}">
    <label>Sua equipe / caravana</label><input id="aEq" list="listaEquipes2" value="${esc(S.equipe)}"><datalist id="listaEquipes2">${equipes().map(e => `<option>${esc(e)}`).join('')}</datalist>
    <button class="btn" id="aSalvaEu" style="margin-top:10px">Salvar</button>
    <p class="peq muted">Acesso: ${admin ? 'coordenação (administrador)' : 'caravaneiro'} · ${MODO_LOCAL ? 'modo deste aparelho' : 'banco compartilhado'}</p>
  </div>
  ${admin ? `<div class="card">
    <h3>Coordenação</h3>
    <label>Nome da campanha</label><input id="aCamp" value="${esc(S.config.campanha || '')}">
    <label>Total de cestas de Natal</label><input id="aCestas" type="number" inputmode="numeric" min="0" value="${esc(S.config.total_cestas || '')}">
    <label>Novo código dos caravaneiros (deixe vazio para manter)</label><input id="aCodEq" autocomplete="off">
    <label>Novo código da coordenação (deixe vazio para manter)</label><input id="aCodAd" autocomplete="off">
    <button class="btn" id="aSalvaCfg" style="margin-top:10px">Salvar ajustes da campanha</button>
  </div>` : ''}
  <div class="card">
    <h3>Dados</h3>
    <div class="botoes">
      <button class="btn sec" id="aExcel">📤 Baixar Excel</button>
      <button class="btn sec" id="aBackup">💾 Baixar cópia (backup)</button>
      ${admin ? `<a class="btn sec largo" href="#/importar">📥 Importar planilha</a>` : ''}
      ${MODO_LOCAL && admin ? `<label class="btn contorno largo" style="margin:0">📂 Juntar cópia de outro aparelho<input type="file" id="aJunta" accept=".json" hidden></label>` : ''}
    </div>
  </div>
  <button class="btn contorno grande" id="aSair">Sair deste aparelho</button>
  <p class="centro muted peq" style="margin-top:16px">Campanha Natal com Jesus · app dos caravaneiros</p>`;
  $('#aSalvaEu').onclick = () => { S.quem = $('#aNome').value.trim() || S.quem; S.equipe = $('#aEq').value.trim(); localStorage.setItem('natal_quem', S.quem); localStorage.setItem('natal_minha_equipe', S.equipe); aviso('Salvo ✓'); titulo('Ajustes', '', true); };
  $('#aExcel').onclick = exportarExcel;
  $('#aBackup').onclick = () => baixarJSON({ tipo: 'campanha_natal_backup', em: agoraISO(), familias: S.familias, infortunios: S.infortunios, correcoes: S.correcoes, config: S.config }, `campanha_natal_backup_${new Date().toISOString().slice(0, 16).replace(/[:T]/g, '-')}.json`);
  $('#aSair').onclick = () => sair(false);
  const sc = $('#aSalvaCfg'); if (sc) sc.onclick = async () => {
    const cfg = { campanha: $('#aCamp').value.trim(), total_cestas: $('#aCestas').value.trim(), codigo_equipe: $('#aCodEq').value.trim(), codigo_admin: $('#aCodAd').value.trim() };
    if (cfg.codigo_equipe && cfg.codigo_equipe.length < 6) return aviso('Use um código com pelo menos 6 letras/números.');
    if (cfg.codigo_admin && cfg.codigo_admin.length < 8) return aviso('Código da coordenação: pelo menos 8 letras/números.');
    if (cfg.codigo_admin && !confirm(`O código da coordenação vai virar "${cfg.codigo_admin}". Anotou?`)) return;
    try {
      await chamar('natal_config', { p_codigo: S.codigo, p_quem: S.quem, p_cfg: cfg });
      if (cfg.codigo_admin) { S.codigo = cfg.codigo_admin; localStorage.setItem('natal_codigo', S.codigo); }
      await recarregar(); aviso('Ajustes salvos ✓' + (cfg.codigo_equipe ? ' Avise os caravaneiros do novo código.' : ''), 4000); render();
    } catch (e) { aviso(e.rede ? 'Sem internet.' : 'Erro: ' + traduzErro(e.message), 4000); }
  };
  const aj = $('#aJunta'); if (aj) aj.onchange = async e => {
    const file = e.target.files[0]; if (!file) return;
    try {
      const b = JSON.parse(await file.text()); if (b.tipo !== 'campanha_natal_backup') throw new Error('Arquivo não é uma cópia deste app.');
      const d = LocalDB.ler(); let n = 0;
      const juntar = (lista, vindos) => (vindos || []).forEach(v => { const i = d[lista].findIndex(x => x.id === v.id); if (i < 0) { d[lista].push(v); n++; } else if ((v.atualizado_em || '') > (d[lista][i].atualizado_em || '')) { d[lista][i] = v; n++; } });
      juntar('familias', b.familias); juntar('infortunios', b.infortunios); juntar('correcoes', b.correcoes);
      d.seq = Math.max(d.seq || 0, ...d.familias.map(f => f.codigo || 0)); LocalDB.gravar(d);
      await recarregar(); aviso(`${n} registro(s) juntados ✓`, 4000); render();
    } catch (err) { aviso('Erro: ' + err.message, 4000); }
  };
}

/* ============================================================ página do morador (link do WhatsApp) */
async function paginaMorador(token) {
  $('#menu').hidden = true; $('#statusRede').hidden = true;
  titulo('Natal com Jesus', 'Centro Espírita Irmão Áureo');
  const tela = $('#tela');
  tela.innerHTML = '<p class="centro muted" style="margin-top:40px">Carregando…</p>';
  let f;
  try { f = await chamar('natal_familia_publica', { p_token: token }); }
  catch (e) { tela.innerHTML = `<p class="faixa vermelho" style="margin-top:30px">${e.rede ? 'Sem internet agora. Tente de novo daqui a pouco.' : 'Não foi possível abrir: ' + esc(e.message)}</p>`; return; }
  if (!f) { tela.innerHTML = '<p class="faixa vermelho" style="margin-top:30px">Link inválido ou expirado. Fale com quem enviou.</p>'; return; }
  let membros = (f.membros || []).map(m => ({ ...m }));
  let loc = null;
  tela.innerHTML = `
  <div class="pub">
    <div class="logo">🎄</div>
    <h1 class="centro">Olá${f.responsavel ? ', ' + esc(primeiroNome(f.responsavel)) : ''}!</h1>
    <p class="centro">Somos da <b>${esc(f.campanha || CAMPANHA_PADRAO)}</b> do Centro Espírita Irmão Áureo. Confira os dados abaixo para a nossa visita chegar certinho na sua casa.</p>
    <div class="card">
      <h3>📍 Localização da sua casa</h3>
      <p class="peq">Faça isso <b>quando estiver dentro ou na porta de casa</b>. O celular vai pedir permissão para usar a localização: toque em <b>Permitir</b>.</p>
      <button class="btn grande" id="pLoc">📍 Enviar minha localização</button>
      <p class="peq" id="pLocInfo">${f.tem_localizacao ? 'Já temos uma localização da sua casa. Se estiver em casa agora, pode enviar de novo para confirmar.' : ''}</p>
    </div>
    <div class="card" id="pForm">
      <h3>🏠 Endereço e telefone</h3>
      ${campo('endereco', 'Endereço (rua, quadra, lote, casa)', '', f.endereco)}
      ${campo('bairro', 'Setor / Bairro', '', f.bairro)}
      ${campo('cep', 'CEP', 'inputmode=numeric', f.cep)}
      ${campo('referencia', 'Ponto de referência (perto de quê?)', '', f.referencia)}
      ${campo('telefone', 'Telefone / WhatsApp', 'inputmode=tel', f.telefone)}
      ${campo('telefone2', 'Outro telefone (de quem?)', 'inputmode=tel', f.telefone2)}
      <h3 style="margin-top:16px">👨‍👩‍👧 Quem mora na casa</h3>
      <div id="pMem"></div>
      <button class="btn sec mini" id="pAdd">➕ Adicionar pessoa</button>
      <label for="pRec">Quer deixar algum recado?</label>
      <textarea id="pRec" placeholder="Ex.: o portão é azul, chamar no portão de trás…"></textarea>
    </div>
    <button class="btn grande" id="pEnviar">✅ Enviar para a equipe</button>
    <p class="centro muted peq" style="margin:14px 0 30px">Seus dados são usados só pela equipe da campanha para as visitas e a entrega da cesta de Natal.</p>
  </div>`;
  const pintar = () => {
    $('#pMem').innerHTML = membros.map((m, i) => `<div class="membro" data-i="${i}">
      <div class="linha"><input class="cresce" data-m="nome" placeholder="Nome" value="${esc(m.nome)}"><button class="btn contorno mini" data-rem="${i}" aria-label="Tirar">✕</button></div>
      <div class="grade3" style="margin-top:6px"><input data-m="idade" type="number" inputmode="numeric" placeholder="Idade" value="${esc(m.idade ?? '')}">
      <select data-m="sexo"><option value="">Sexo</option><option value="M" ${sexoCurto(m.sexo) === 'M' ? 'selected' : ''}>M</option><option value="F" ${sexoCurto(m.sexo) === 'F' ? 'selected' : ''}>F</option></select>
      <input data-m="parentesco" placeholder="Parentesco" value="${esc(m.parentesco ?? '')}"></div></div>`).join('');
  };
  pintar();
  const pm = $('#pMem');
  const atualiza = e => { const b = e.target.closest('.membro'); if (b && e.target.dataset.m) membros[+b.dataset.i][e.target.dataset.m] = e.target.value; };
  pm.addEventListener('input', atualiza); pm.addEventListener('change', atualiza);
  pm.addEventListener('click', e => { const b = e.target.closest('[data-rem]'); if (b) { membros.splice(+b.dataset.rem, 1); pintar(); } });
  $('#pAdd').onclick = () => { membros.push({ nome: '', idade: '', sexo: '', parentesco: '' }); pintar(); };
  $('#pLoc').onclick = async () => {
    $('#pLocInfo').textContent = 'Pegando a localização… fique parado um instante.';
    try {
      loc = await capturarGPS((m, parar) => { $('#pLocInfo').innerHTML = `Precisão: ±${m.prec} m… <button class="btn contorno mini" id="pJa">Pronto</button>`; $('#pJa').onclick = parar; });
      $('#pLocInfo').innerHTML = `<span style="color:var(--verde);font-weight:700">✓ Localização pega (±${loc.prec} m).</span> Agora toque em <b>Enviar para a equipe</b> lá embaixo.`;
    } catch (e) { $('#pLocInfo').textContent = e.message; }
  };
  $('#pEnviar').onclick = async () => {
    const dados = {};
    $$('#pForm [data-c]').forEach(el => dados[el.dataset.c] = el.value.trim());
    dados.membros = membros.filter(m => !vazio(m.nome)).map(m => ({ nome: m.nome.trim(), idade: String(m.idade ?? '').trim(), sexo: m.sexo || '', parentesco: (m.parentesco || '').trim() }));
    const rec = $('#pRec').value.trim(); if (rec) dados.recado = rec;
    if (loc) Object.assign(dados, { lat: loc.lat, lng: loc.lng, precisao: loc.prec });
    const b = $('#pEnviar'); b.disabled = true; b.textContent = 'Enviando…';
    try {
      const ok = await chamar('natal_familia_enviar', { p_token: token, p_dados: dados });
      if (!ok) throw new Error('Não foi possível enviar agora. Tente mais tarde.');
      tela.innerHTML = `<div class="logo">⭐</div><h2 class="centro">Muito obrigado!</h2><p class="centro">Recebemos suas informações. ${loc ? 'Com a localização, nossa equipe vai chegar direitinho na sua casa.' : 'Se puder, abra este link de novo quando estiver em casa e envie a localização.'}</p><p class="centro">Que Jesus abençoe o seu lar. 🎄</p>`;
    } catch (e) { b.disabled = false; b.textContent = '✅ Enviar para a equipe'; aviso(e.rede ? 'Sem internet. Tente de novo.' : e.message, 4000); }
  };
}

/* ============================================================ início do app */
(function iniciar() {
  if ('serviceWorker' in navigator && location.protocol.startsWith('http')) navigator.serviceWorker.register('sw.js').catch(() => { });
  const token = new URLSearchParams(location.search).get('f');
  if (token) return paginaMorador(token);
  lerCache();
  render();
  if (S.codigo) recarregar(true).then(ok => { if (ok && !S.sujo && rotaAtual.nome !== 'mapa') render(); });
})();
