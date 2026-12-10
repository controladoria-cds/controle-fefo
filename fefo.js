// Leitura dos 3 CSVs e regra FEFO. Sem DOM: roda no navegador e no node (teste.mjs).
(function () {
  const DIA = 86400000;

  function decodificar(buf) {
    try { return new TextDecoder('utf-8', { fatal: true }).decode(buf); }
    catch { return new TextDecoder('windows-1252').decode(buf); }
  }
  const linhas = (texto) => texto.replace(/^﻿/, '').split(/\r?\n/).filter((l) => l.trim()).map((l) => l.split(';'));
  const num = (v) => Number(String(v ?? '').replace(/\./g, '').replace(',', '.')) || 0;
  // "dd/mm/aaaa [hh:mm:ss]" -> milissegundos (UTC, só para comparar)
  function data(v) {
    const m = /^(\d\d)\/(\d\d)\/(\d{4})(?: (\d\d):(\d\d):(\d\d))?/.exec(v || '');
    return m ? Date.UTC(+m[3], m[2] - 1, +m[1], +(m[4] || 0), +(m[5] || 0), +(m[6] || 0)) : null;
  }
  const dia = (t) => Math.floor(t / DIA);

  function tipoDe(texto) {
    const cab = texto.slice(0, 600).split(/\r?\n/)[0];
    if (cab.includes('ETIQUETA PALETE')) return 'estoque';
    if (cab.includes('OE / VIAGEM')) return 'saidas';
    if (cab.includes('CUSTO_MEDIO')) return 'custos';
    return null;
  }

  function colunas(cab, nomes) {
    const c = cab.map((s) => s.trim());
    const o = {};
    for (const [chave, nome] of Object.entries(nomes)) {
      o[chave] = c.indexOf(nome);
      if (o[chave] < 0) throw new Error(`Coluna "${nome}" não encontrada. Exporte o relatório de novo, sem alterar colunas.`);
    }
    return o;
  }

  function lerEstoque(texto) {
    const [cab, ...resto] = linhas(texto);
    const c = colunas(cab, {
      etiqueta: 'ETIQUETA PALETE', local: 'LOCALIZAÇÃO', sku: 'COD. PRODUTO', desc: 'PRODUTO', cx: 'QTD CX',
      kg: 'PESO', val: 'DATA DE VALIDADE', situacao: 'SITUAÇÃO', criado: 'DATA DE CRIAÇÃO', area: 'ÁREA',
      locBloq: 'LOC. BLOQ.', bloqueio: 'BLOQUEIO ATUAL - GRUPO',
    });
    return resto.map((p) => ({
      etiqueta: p[c.etiqueta], local: p[c.local], sku: p[c.sku], desc: p[c.desc], cx: num(p[c.cx]), kg: num(p[c.kg]),
      val: data(p[c.val]), criado: data(p[c.criado]), area: p[c.area],
      livre: p[c.situacao] === 'D' && p[c.locBloq] === 'N' && !p[c.bloqueio],
    })).filter((e) => e.val !== null && e.criado !== null);
  }

  // O WMS não põe aspas: N. NF e PEDIDO com ";" criam colunas extras. As 15 primeiras são fixas;
  // o resto é ancorado na data do aviso de faturamento.
  function lerSaidas(texto) {
    const [cab, ...resto] = linhas(texto);
    colunas(cab.slice(0, 15), {
      op: 'OPERAÇÃO', sku: 'COD. PRODUTO', desc: 'DESCRIÇÃO', cx: 'QTDE', kg: 'PESO', val: 'VALIDADE', palete: 'PALETE', temp: 'TEMPERATURA', carga: 'CARGA', placa: 'PLACA',
    });
    const c = {};
    cab.forEach((n, i) => { c[n.trim()] = i; });
    const saidas = [];
    for (const p of resto) {
      if (p[c['OPERAÇÃO']] !== 'EXPEDICO') continue;
      const i = p.findIndex((v, j) => j >= 15 && /^\d\d\/\d\d\/\d{4} /.test(v));
      const val = data(p[c['VALIDADE']]);
      if (i < 0 || val === null) continue;
      saidas.push({
        sku: p[c['COD. PRODUTO']], desc: p[c['DESCRIÇÃO']], temp: p[c['TEMPERATURA']], cx: num(p[c['QTDE']]),
        kg: num(p[c['PESO']]), val, palete: p[c['PALETE']], carga: p[c['CARGA']], placa: p[c['PLACA']],
        nf: p[15], aviso: data(p[i]), cliente: p[i + 1],
      });
    }
    return saidas;
  }

  function lerCustos(texto) {
    const [cab, ...resto] = linhas(texto);
    const c = colunas(cab, { sku: 'CD_ITEM', custo: 'CUSTO_MEDIO' });
    const m = new Map();
    for (const p of resto) {
      const v = num(p[c.custo]);
      if (p[c.sku] && v > 0 && !m.has(p[c.sku])) m.set(p[c.sku], v);
    }
    return m;
  }

  // Quebra FEFO: expedição com validade X enquanto havia, no estoque livre das áreas escolhidas,
  // palete do mesmo produto, já criado antes do faturamento, vencendo pelo menos minDias antes de X
  // (e ainda não vencido no faturamento).
  function analisar({ saidas, estoque, custos }, { areas, minDias = 1 }) {
    const livres = new Map();
    for (const e of estoque) {
      if (!e.livre || !areas.has(e.area)) continue;
      if (!livres.has(e.sku)) livres.set(e.sku, []);
      livres.get(e.sku).push(e);
    }
    for (const l of livres.values()) l.sort((a, b) => a.val - b.val);

    const produtos = new Map();
    for (const s of saidas) {
      let p = produtos.get(s.sku);
      if (!p) produtos.set(s.sku, p = { sku: s.sku, desc: s.desc, temp: s.temp, kgExpedido: 0, kgFora: 0, cxFora: 0, saidas: [], parados: new Set(), maiorAtraso: 0 });
      p.kgExpedido += s.kg;
      const antigos = (livres.get(s.sku) || []).filter((e) =>
        dia(s.val) - dia(e.val) >= Math.max(1, minDias) && e.criado < s.aviso && dia(e.val) >= dia(s.aviso));
      if (!antigos.length) continue;
      const atraso = dia(s.val) - dia(antigos[0].val);
      p.saidas.push({ ...s, atraso });
      p.kgFora += s.kg;
      p.cxFora += s.cx;
      p.maiorAtraso = Math.max(p.maiorAtraso, atraso);
      antigos.forEach((e) => p.parados.add(e));
    }

    const todos = [...produtos.values()];
    const afetados = todos.filter((p) => p.saidas.length).map((p) => {
      const parados = [...p.parados].sort((a, b) => a.val - b.val);
      const kgParado = parados.reduce((t, e) => t + e.kg, 0);
      const custo = custos.get(p.sku) ?? null;
      // Só é "preterido" o que caberia na carga: o menor entre o que saiu errado e o que ficou.
      const kgPreterido = Math.min(p.kgFora, kgParado);
      return { ...p, parados, kgParado, kgPreterido, custo, valor: custo === null ? 0 : kgPreterido * custo, vence: parados[0].val };
    });
    return { produtos: afetados, todos };
  }

  const api = { decodificar, tipoDe, lerEstoque, lerSaidas, lerCustos, analisar, dia, data, num };
  globalThis.Fefo = api;
})();
