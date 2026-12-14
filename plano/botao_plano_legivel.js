// Botão "Baixar Plano BC" v3.5 (+ Comissões 41102115 e Frete intercompany 41102123, IDs 475/483 A CONFIRMAR: se estiverem errados o botão avisa e não salva; pasta guardada que sumiu/mudou: pede a pasta de novo; + ROL: linha Receita Líquida, C=343; painel de andamento; espera o Plano trocar a consulta e tenta até 4 vezes) – IDs fixos + grava os arquivos numa PASTA escolhida por você.
// 1º uso: o Chrome pede para escolher a pasta e permitir edição. Depois ele lembra (a pasta fica guardada neste navegador).
// Trocar a pasta: no console do Plano rode  indexedDB.deleteDatabase('bcPlanoBC')  e clique no botão de novo.
// Sem pasta (cancelou ou navegador sem suporte): salva na Downloads, como antes.
{
const IDS = {'41102106': 466, '41102108': 468, '41102109': 469, '41102111': 471, '41102115': 475, '41102123': 483, '42101201': 607, 'ROL': 343};
const CONTAS = [['41102106', 'Mão de obra de terceiros'], ['41102108', 'Peação / armazenagem'],
                ['41102109', 'Etiquetagem'], ['41102111', 'Combustível'], ['41102115', 'Comissões'], ['41102123', 'Frete intercompany'], ['42101201', 'Outras receitas de locação'], ['ROL', 'Receita líquida (várias contas 3...)']];
const PLAN = 31;
const EXP = 'COLE_AQUI_O_SEU_LINK_DE_EXPORTACAO_DO_PLANO';
const CORPO = 'type-post=ajax&full=1&lote=1&limparsession=1&version-system=plano&competencia-de=&competencia-ate=&not_pagination=1';
const idb = (modo, fn) => new Promise((ok, ko) => {
  const r = indexedDB.open('bcPlanoBC', 1);
  r.onupgradeneeded = () => r.result.createObjectStore('k');
  r.onerror = () => ko(r.error);
  r.onsuccess = () => { const db = r.result; const tx = db.transaction('k', modo); const q = fn(tx.objectStore('k'));
    tx.oncomplete = () => { db.close(); ok(q && q.result); }; tx.onerror = () => ko(tx.error); };
});
const obterPasta = async () => {
  if (!window.showDirectoryPicker) return null;
  let h = await idb('readonly', s => s.get('pasta'));
  if (h) {
    let ok = await h.queryPermission({ mode: 'readwrite' }) === 'granted' ||
             await h.requestPermission({ mode: 'readwrite' }) === 'granted';
    // a pasta guardada ainda existe? (foi movida, renomeada ou apagada -> NotFoundError: escolhe de novo)
    if (ok) { try { await h.keys().next(); return h; } catch (e) { ok = false; } }
    await idb('readwrite', s => s.delete('pasta'));
  }
  h = await showDirectoryPicker({ id: 'planoBC', mode: 'readwrite' });
  await idb('readwrite', s => s.put(h, 'pasta'));
  return h;
};
const salvar = async (pasta, nome, buf) => {
  if (pasta) {
    const grava = async () => {
      const fh = await pasta.getFileHandle(nome, { create: true });
      const w = await fh.createWritable(); await w.write(buf); await w.close();
    };
    try { await grava(); }
    catch (e) {
      // arquivo antigo preso (OneDrive/aberto): apaga e grava de novo uma vez
      if (e.name !== 'NotFoundError' && e.name !== 'InvalidStateError') throw e;
      try { await pasta.removeEntry(nome); } catch (e2) {}
      await grava();
    }
    return;
  }
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob([buf], { type: 'text/csv' }));
  a.download = nome; document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 10000);
};
// painel de andamento no canto da tela
const painel = (txt, fim) => {
  let p = document.getElementById('bcPlanoPainel');
  if (!p) {
    p = document.createElement('div'); p.id = 'bcPlanoPainel';
    p.style.cssText = 'position:fixed;top:16px;right:16px;z-index:2147483647;width:380px;max-width:90vw;padding:14px 16px;background:#fff;color:#1f1f1f;border-left:6px solid #0b57d0;border-radius:8px;box-shadow:0 6px 24px rgba(0,0,0,.25);font:14px/1.45 Segoe UI,Arial,sans-serif;white-space:pre-line';
    document.body.appendChild(p);
  }
  p.style.borderLeftColor = fim === 'ok' ? '#188038' : fim === 'erro' ? '#d93025' : '#0b57d0';
  p.textContent = txt;
  if (fim) {
    const b = document.createElement('button'); b.textContent = 'Fechar';
    b.style.cssText = 'display:block;margin-top:10px;padding:6px 14px;border:0;border-radius:6px;background:#0b57d0;color:#fff;cursor:pointer';
    b.onclick = () => p.remove(); p.appendChild(b);
  }
};
const principal = async (pasta) => {
  const tok = document.querySelector('meta[name="csrf-token"]')?.content || '';
  const log = [];
  let n = 0;
  for (const [conta, nome] of CONTAS) {
    n++;
    // o Plano demora um pouco para trocar a "última consulta" da sessão: espera e tenta de novo (até 4 vezes)
    let buf = null, achou = [], st = 0, okConta = false;
    for (let t = 1; t <= 4 && !okConta; t++) {
      painel('Baixar Plano BC: rodando... não feche esta aba\n\n' + log.join('\n') + (log.length ? '\n' : '') +
             '▶ ' + n + '/' + CONTAS.length + ' ' + conta + ' ' + nome + (t > 1 ? ' (tentativa ' + t + ' de 4)' : '') + '...');
      st = await new Promise(res => jQuery.ajax({
        url: '/performance/dre/lstdocumentos?PLANEJAMENTO=' + PLAN + '&RAA=0&TABELA=anual&COLUNA_SELECIONADO=RTOTAL&R_ACUMULADO=0&C=' + IDS[conta] + '&U=0&CC=0',
        type: 'POST', data: CORPO, headers: tok ? { 'X-CSRF-TOKEN': tok } : {}, complete: x => res(x.status) }));
      if (st >= 400) break;
      await new Promise(s => setTimeout(s, 2000 * t));
      const r = await fetch(EXP, { credentials: 'include' });
      buf = await r.arrayBuffer();
      const txt = new TextDecoder('latin1').decode(buf.slice(0, 4000));
      achou = [...new Set([...txt.matchAll(/=""(\d{8})/g)].map(m => m[1]))];
      // ROL é uma linha da DRE com várias contas: vale se todas forem de receita (começam com 3)
      okConta = r.status === 200 && (conta === 'ROL' ? achou.length >= 1 && achou.every(a => a[0] === '3')
                                                    : achou.length === 1 && achou[0] === conta);
      if (!okConta && achou.length === 0 && buf.byteLength < 2000) break;
    }
    if (st >= 400) { log.push(conta + ': a consulta falhou (' + st + '). A sessão caiu? Entre no Plano e rode de novo.'); break; }
    if (!okConta) {
      if (achou.length === 0 && buf && buf.byteLength < 2000) { log.push(conta + ': SEM DOCUMENTOS no período (nada salvo)'); continue; }
      log.push(conta + ': ERRO, depois de 4 tentativas o Plano ainda exportou ' + (achou.join(', ') || 'outra coisa') + '. Não salvei. Rode o botão de novo; se repetir, confira o número desta conta na linha IDS.');
      continue;
    }
    try { await salvar(pasta, 'plano_' + conta + '.csv', buf); }
    catch (e) {
      if (e.name === 'NotFoundError') {
        await idb('readwrite', s => s.delete('pasta')).catch(() => {});
        log.push(conta + ': ERRO, a pasta escolhida não existe mais (foi movida ou renomeada). Clique no botão de novo e escolha a pasta Plano_Exportacoes.');
        break;
      }
      log.push(conta + ': baixou mas NÃO consegui gravar na pasta (' + e.name + '). O arquivo está aberto no Excel?'); continue;
    }
    log.push(conta + ' ' + nome + ': OK (' + Math.round(buf.byteLength / 1024) + ' KB)');
    await new Promise(s => setTimeout(s, pasta ? 500 : 1500));
  }
  const temErro = log.some(l => l.includes('ERRO') || l.includes('falhou'));
  painel((temErro ? 'Baixar Plano BC: terminou COM ERRO' : 'Baixar Plano BC: concluído') + '\n\n' + log.join('\n') +
         '\n\nSalvos em: ' + (pasta ? 'pasta "' + pasta.name + '"' : 'Downloads') + ' (' + new Date().toLocaleTimeString() + ')' +
         '\nAgora: AtualizarBase / AtualizarBCs na Base_Plano_CD.', temErro ? 'erro' : 'ok');
};
(async () => {
  if (EXP.startsWith('COLE_AQUI')) { alert('Falta o link de exportação: gere o favorito com ferramentas/gerar_favorito.py (veja o README).'); return; }
  if (!location.hostname.endsWith('plano.allstrategy.com.br') || !window.jQuery) {
    alert('Abra a DRE do Plano (logado, com todas as unidades CD no filtro) e clique no botão de novo.'); return;
  }
  painel('Baixar Plano BC: iniciando...\n(se o Chrome perguntar pela pasta ou permissão, confirme)');
  let pasta = null;
  try { pasta = await obterPasta(); }
  catch (e) {
    if (e.name === 'AbortError') { if (!confirm('Nenhuma pasta escolhida. Salvar na pasta Downloads?')) { painel('Baixar Plano BC: cancelado. Nada foi baixado.', 'erro'); return; } }
    else {
      const b = document.createElement('button');
      b.textContent = 'Plano BC: clique aqui para liberar a pasta e baixar';
      b.style.cssText = 'position:fixed;top:20px;right:20px;z-index:2147483647;padding:14px 18px;font-size:15px;background:#0b57d0;color:#fff;border:0;border-radius:8px;box-shadow:0 4px 16px rgba(0,0,0,.3);cursor:pointer';
      b.onclick = async () => {
        b.remove(); let p = null;
        try { p = await obterPasta(); }
        catch (e2) { if (!confirm('Não consegui usar a pasta (' + e2.name + '). Salvar na pasta Downloads?')) return; }
        principal(p);
      };
      document.body.appendChild(b);
      painel('Baixar Plano BC: falta liberar a pasta.\nClique no botão azul abaixo (o Chrome precisa de um clique seu).');
      b.style.top = '170px'; return;
    }
  }
  principal(pasta);
})();
}
