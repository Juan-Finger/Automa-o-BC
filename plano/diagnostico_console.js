// Diagnóstico: cole no Console (F12) com a DRE do Plano aberta. Não mostra token nem dados sensíveis.
(async () => {
  const EXP = 'COLE_AQUI_O_SEU_LINK_DE_EXPORTACAO_DO_PLANO';
  const CORPO = 'type-post=ajax&full=1&lote=1&limparsession=1&version-system=plano&competencia-de=&competencia-ate=&not_pagination=1';
  const tok = document.querySelector('meta[name="csrf-token"]')?.content || '';
  const testes = [[466,'41102106'],[468,'41102108'],[469,'41102109'],[471,'41102111'],[607,'42101201']];
  const res = [];
  for (const [c, conta] of testes) {
    const x = await new Promise(ok => jQuery.ajax({
      url: '/performance/dre/lstdocumentos?PLANEJAMENTO=31&RAA=0&TABELA=anual&COLUNA_SELECIONADO=RTOTAL&R_ACUMULADO=0&C=' + c + '&U=0&CC=0',
      type: 'POST', data: CORPO, headers: tok ? {'X-CSRF-TOKEN': tok} : {}, complete: r => ok(r) }));
    const txt = x.responseText || '';
    await new Promise(s => setTimeout(s, 2000));
    const r = await fetch(EXP, {credentials: 'include'}); const buf = await r.arrayBuffer();
    const cab = new TextDecoder('latin1').decode(buf.slice(0, 4000));
    const veio = [...new Set([...cab.matchAll(/=""(\d{8})/g)].map(m => m[1]))].join(',');
    res.push({C: c, conta: conta, consulta: x.status, resposta_KB: Math.round(txt.length / 1024),
              tem_conta_na_resposta: txt.includes(conta), exportou: veio || '(nada)', export_KB: Math.round(buf.byteLength / 1024),
              inicio_resposta: txt.slice(0, 120).replace(/\s+/g, ' ')});
  }
  console.table(res);
})();
