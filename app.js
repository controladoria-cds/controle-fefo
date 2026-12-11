(function () {
  const F = globalThis.Fefo;
  const $ = (s) => document.querySelector(s);
  const dados = {};
  const abertos = new Set();
  let visiveis = [];
  let limite = 50;
  let ordem = { chave: 'valor', desc: true };
  let hoje = 0; // dia da foto do estoque

  const nf = (casas) => new Intl.NumberFormat('pt-BR', { maximumFractionDigits: casas, minimumFractionDigits: casas });
  const inteiro = nf(0);
  const pct = nf(1);
  const reais = new Intl.NumberFormat('pt-BR', { style: 'currency', currency: 'BRL', maximumFractionDigits: 0 });
  const dataBR = new Intl.DateTimeFormat('pt-BR', { timeZone: 'UTC' });
  const d = (t) => dataBR.format(t);
  const kg = (v) => `${inteiro.format(v)} kg`;
  const dias = (n) => `${inteiro.format(n)}\u00a0${n === 1 ? 'dia' : 'dias'}`;
  const emDias = (t) => { const n = F.dia(t) - hoje; return n < 0 ? 'vencido' : n === 0 ? 'vence hoje' : dias(n); };

  function el(tag, attrs, ...filhos) {
    const n = document.createElement(tag);
    for (const [k, v] of Object.entries(attrs || {})) {
      if (k.startsWith('on')) n.addEventListener(k.slice(2), v);
      else if (v !== false && v != null) n.setAttribute(k, v === true ? '' : v);
    }
    n.append(...filhos);
    return n;
  }

  // Logos Seara e Controladoria CDs no topo (e no HTML exportado).
  const marcas = () => el('div', { class: 'marcas' },
    el('img', { src: globalThis.LOGOS.seara, alt: 'Seara' }), el('img', { src: globalThis.LOGOS.controladoria, alt: 'Controladoria Administrativa CDs' }));
  $('#marcas').replaceWith(marcas());

  // ---------- entrada ----------
  async function lerTexto(a) {
    const buf = await a.arrayBuffer();
    if (!/\.xlsx$/i.test(a.name)) return F.decodificar(buf);
    return (await Xlsx.ler(buf)).find(F.tipoDe) ?? ''; // a aba que for um dos relatórios
  }

  async function carregar(arquivos) {
    $('#erro').textContent = '';
    $('#progresso').textContent = 'Lendo arquivos';
    const problemas = [];
    for (const a of arquivos) {
      try {
        const texto = await lerTexto(a);
        const tipo = F.tipoDe(texto);
        if (!tipo) throw new Error('não é um dos 3 relatórios esperados.');
        const lido = { saidas: F.lerSaidas, estoque: F.lerEstoque, custos: F.lerCustos }[tipo](texto);
        if (!(lido.length ?? lido.size)) throw new Error('não tem linhas válidas.');
        dados[tipo] = lido;
        const li = $(`[data-tipo="${tipo}"]`);
        li.classList.add('ok');
        li.querySelector('em').textContent = 'Carregado';
      } catch (e) {
        problemas.push(`${a.name}: ${e.message}`);
      }
    }
    $('#erro').textContent = problemas.join('\n');
    const n = ['saidas', 'estoque', 'custos'].filter((t) => dados[t]).length;
    $('#progresso').textContent = n === 3 ? '' : `${n} de 3 carregados`;
    if (n === 3 && !problemas.length) abrirPainel();
  }

  $('#arquivos').addEventListener('change', (e) => { carregar([...e.target.files]); e.target.value = ''; });
  const zona = $('#soltar');
  for (const ev of ['dragover', 'drop']) window.addEventListener(ev, (e) => e.preventDefault());
  zona.addEventListener('dragover', () => zona.classList.add('sobre'));
  zona.addEventListener('dragleave', () => zona.classList.remove('sobre'));
  zona.addEventListener('drop', (e) => { zona.classList.remove('sobre'); carregar([...e.dataTransfer.files]); });
  $('#trocar').addEventListener('click', () => {
    $('#painel').hidden = true;
    $('#acoes').hidden = true;
    $('#entrada').hidden = false;
    $('#dia-salvo').hidden = true;
    vendo = null;
    desenharHistorico();
    $('#arquivos').focus();
  });

  // ---------- painel ----------
  const AREAS_PADRAO = ['ARMAZEM', 'PICKING'];
  const AREAS_NAO_VENDAVEIS = ['AVARIA', 'PERDA E DETERIORADOS', 'DOCAS'];

  function abrirPainel() {
    hoje = F.dia(dados.estoque.reduce((m, e) => Math.max(m, e.criado), 0));
    let ini = Infinity;
    let fim = 0;
    for (const s of dados.saidas) { ini = Math.min(ini, s.aviso); fim = Math.max(fim, s.aviso); }
    $('#periodo').textContent = `Faturamento de ${d(ini)} a ${d(fim)} | Estoque em ${d(hoje * 86400000)}`;

    const temp = $('[name="temp"]');
    temp.length = 1;
    [...new Set(dados.saidas.map((s) => s.temp))].sort().forEach((t) => temp.append(new Option(t.toLowerCase(), t)));

    const areas = [...new Set(dados.estoque.map((e) => e.area))].filter((a) => !AREAS_NAO_VENDAVEIS.includes(a)).sort();
    $('#areas').replaceChildren(...areas.map((a) => el('label', {},
      el('input', { type: 'checkbox', name: 'area', value: a, checked: AREAS_PADRAO.includes(a) }), a.toLowerCase())));

    exCliente.preencher(dados.saidas.map((s) => s.cliente));
    exLocal.preencher(dados.estoque.map((e) => e.srp).filter(Boolean));

    restaurar();
    $('#entrada').hidden = true;
    $('#painel').hidden = false;
    $('#acoes').hidden = false;
    atualizar();
    $('#conclusao').focus({ preventScroll: true });
  }

  const form = $('#filtros');
  form.addEventListener('input', () => { limite = 50; atualizar(); });
  form.addEventListener('submit', (e) => e.preventDefault());

  const normal = (s) => s.normalize('NFD').replace(/\p{Diacritic}/gu, '').toLowerCase();

  // ---------- exceto cliente / local ----------
  function filtroExceto(campo, lista, marcados) {
    const excluidos = new Set();
    let opcoes = new Set();

    function excluir(nome) {
      excluidos.add(nome);
      campo.value = '';
      limite = 50;
      desenhar();
      atualizar();
    }

    function desenhar() {
      marcados.replaceChildren(...[...excluidos].map((c) => el('li', {},
        el('button', {
          type: 'button', class: 'botao-leve', 'aria-label': `Voltar a considerar ${c}`,
          onclick: () => { excluidos.delete(c); desenhar(); atualizar(); campo.focus(); },
        }, `${c} ×`))));
    }

    // Escolher na lista dispara "insertReplacementText" (ou sem tipo); digitar só vale com Enter/saída do campo,
    // senão um nome que é começo de outro entraria no meio da digitação.
    campo.addEventListener('input', (e) => {
      if ((!e.inputType || e.inputType === 'insertReplacementText') && opcoes.has(campo.value)) excluir(campo.value);
    });
    function confirmar() {
      const termo = normal(campo.value.trim());
      if (!termo) return;
      const achados = [...opcoes].filter((c) => normal(c).includes(termo));
      const exato = achados.find((c) => normal(c) === termo);
      if (exato || achados.length === 1) excluir(exato || achados[0]);
    }
    campo.addEventListener('change', confirmar);
    campo.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); confirmar(); } });

    return {
      excluidos,
      preencher(valores) {
        opcoes = new Set(valores);
        lista.replaceChildren(...[...opcoes].sort((a, b) => a.localeCompare(b, 'pt-BR', { numeric: true })).map((c) => new Option(c)));
        excluidos.clear();
        desenhar();
      },
      definir(nomes) {
        excluidos.clear();
        nomes.filter((n) => opcoes.has(n)).forEach((n) => excluidos.add(n));
        desenhar();
      },
    };
  }
  const exCliente = filtroExceto($('#exceto'), $('#clientes'), $('#excluidos'));
  const exLocal = filtroExceto($('#exceto-local'), $('#locais'), $('#locais-excluidos'));

  // ---------- filtros salvos no navegador ----------
  const CHAVE = 'fefo-filtros';
  function salvar() {
    const f = new FormData(form);
    const v = { busca: f.get('busca'), temp: f.get('temp'), minDias: f.get('minDias'), areas: f.getAll('area'),
      cliente: [...exCliente.excluidos], local: [...exLocal.excluidos] };
    try { localStorage.setItem(CHAVE, JSON.stringify(v)); } catch { /* navegador sem armazenamento: segue sem salvar */ }
  }
  function restaurar() {
    let v;
    try { v = JSON.parse(localStorage.getItem(CHAVE)); } catch { return; }
    if (!v) return;
    form.elements.busca.value = v.busca ?? '';
    form.elements.temp.value = v.temp ?? ''; // valor que não existe mais vira "Todas"
    form.elements.minDias.value = v.minDias ?? form.elements.minDias.value;
    if (Array.isArray(v.areas)) form.querySelectorAll('[name="area"]').forEach((c) => { c.checked = v.areas.includes(c.value); });
    exCliente.definir(v.cliente ?? []);
    exLocal.definir(v.local ?? []);
  }

  // ---------- histórico (até 5 dias) ----------
  // Guarda a página inteira do dia (o mesmo HTML do "Exportar HTML") comprimida, e mostra no topo.
  const CHAVE_HIST = 'fefo-historico';
  const MAX_DIAS = 5;
  let atual = null; // aderência da tela, com os filtros de agora
  let vendo = null; // dia salvo aberto (ISO) ou null = hoje
  const lerHistorico = () => { try { return JSON.parse(localStorage.getItem(CHAVE_HIST)) || []; } catch { return []; } };
  const diaISO = () => new Date(hoje * 86400000).toISOString().slice(0, 10);
  const dataCurta = (iso) => d(Date.parse(iso)).slice(0, 5);
  const fluxo = async (entrada, TransformStream) => new Response(entrada.pipeThrough(new TransformStream)).arrayBuffer();
  async function comprimir(texto) {
    const b = new Uint8Array(await fluxo(new Blob([texto]).stream(), CompressionStream.bind(null, 'gzip')));
    let t = '';
    for (let i = 0; i < b.length; i += 8192) t += String.fromCharCode(...b.subarray(i, i + 8192));
    return btoa(t);
  }
  const descomprimir = async (b64) => new TextDecoder().decode(await fluxo(
    new Blob([Uint8Array.from(atob(b64), (c) => c.charCodeAt(0))]).stream(), DecompressionStream.bind(null, 'gzip')));

  $('#salvar-dia').addEventListener('click', async () => {
    if (!atual) return;
    const lista = lerHistorico().filter((h) => h.dia !== diaISO());
    lista.push({ dia: diaISO(), aderencia: atual.aderencia, gz: await comprimir(montarRelatorio()) });
    lista.sort((a, b) => a.dia.localeCompare(b.dia));
    try { localStorage.setItem(CHAVE_HIST, JSON.stringify(lista.slice(-MAX_DIAS))); }
    catch { $('#erro').textContent = 'Não foi possível salvar: o navegador está sem espaço.'; }
    desenharHistorico();
  });
  $('#limpar-historico').addEventListener('click', () => {
    if (!confirm('Apagar todo o histórico salvo neste navegador?')) return;
    try { localStorage.removeItem(CHAVE_HIST); } catch { /* ignora */ }
    verDia(null);
  });

  async function verDia(iso) {
    vendo = iso;
    const salvo = iso && lerHistorico().find((h) => h.dia === iso);
    if (iso && !salvo) vendo = null;
    const frame = $('#dia-salvo');
    $('#painel').hidden = !!vendo;
    frame.hidden = !vendo;
    if (vendo) {
      frame.srcdoc = await descomprimir(salvo.gz);
      frame.onload = () => { frame.style.height = `${frame.contentDocument.documentElement.scrollHeight}px`; };
    }
    desenharHistorico();
  }

  function desenharHistorico() {
    const lista = lerHistorico();
    $('#dias').hidden = $('#entrada').hidden === false;
    $('#salvar-dia').disabled = !atual;
    $('#salvar-dia').textContent = lista.some((h) => h.dia === diaISO()) ? 'Atualizar este dia' : 'Salvar este dia';
    $('#limpar-historico').hidden = !lista.length;
    const aba = (rotulo, iso) => el('button', { type: 'button', 'aria-pressed': String(vendo === iso), onclick: () => verDia(iso) }, rotulo);
    // A aba do dia atual é a da tela (com filtros): o salvo do mesmo dia não vira aba repetida.
    const rotulo = (dia, ader) => `${dataCurta(dia)} · ${ader == null ? '–' : `${pct.format(ader)}%`}`;
    $('#abas').replaceChildren(
      ...lista.filter((h) => h.dia !== diaISO()).map((h) => aba(rotulo(h.dia, h.aderencia), h.dia)),
      aba(rotulo(diaISO(), atual?.aderencia), null));
  }

  function atualizar() {
    salvar();
    const f = new FormData(form);
    const saidas = dados.saidas.filter((s) => !exCliente.excluidos.has(s.cliente));
    // Local vale para o estoque parado (a expedição não traz Local SRP).
    const estoque = dados.estoque.filter((e) => !exLocal.excluidos.has(e.srp));
    const r = F.analisar({ ...dados, saidas, estoque }, { areas: new Set(f.getAll('area')), minDias: Number(f.get('minDias')) });
    const termo = normal(String(f.get('busca')).trim());
    const passa = (p) => (!f.get('temp') || p.temp === f.get('temp')) && (!termo || normal(`${p.sku} ${p.desc}`).includes(termo));
    const todos = r.todos.filter(passa);
    visiveis = r.produtos.filter(passa);

    const soma = (l, k) => l.reduce((t, p) => t + p[k], 0);
    const expedido = soma(todos, 'kgExpedido');
    const fora = soma(visiveis, 'kgFora');
    const aderencia = expedido ? 100 * (1 - fora / expedido) : null;
    const semArea = !f.getAll('area').length;
    const valorExpedido = todos.reduce((t, p) => t + p.kgExpedido * (dados.custos.get(p.sku) ?? 0), 0);
    const semCusto = todos.filter((p) => !dados.custos.has(p.sku)).length;
    $('#conclusao').textContent = semArea ? 'Marque ao menos uma área de estoque'
      : !expedido ? 'Nenhuma expedição com esses filtros'
        : !visiveis.length ? 'Nenhuma divergência com esses filtros'
          : 'Divergências de FEFO';
    $('#k-aderencia').textContent = semArea || aderencia === null ? '–' : `${pct.format(aderencia)}%`;
    $('#k-exp-kg').textContent = kg(expedido);
    $('#k-exp-valor').textContent = reais.format(valorExpedido);
    $('#k-div-kg').textContent = semArea ? '–' : kg(fora);
    $('#k-div-valor').textContent = semArea ? '–' : reais.format(soma(visiveis, 'valor'));
    $('#k-produtos').textContent = semArea ? '–' : inteiro.format(visiveis.length);
    $('#k-produtos-total').textContent = `de ${inteiro.format(todos.length)} expedidos`;
    $('#sem-custo').textContent = semCusto ? ` (${semCusto} sem custo)` : '';
    $('#baixar').disabled = !visiveis.length;
    atual = semArea || aderencia === null ? null : { aderencia, kgFora: fora, valor: soma(visiveis, 'valor'), produtos: visiveis.length };
    desenharHistorico();
    desenharGrafico();
    desenharTop();
    desenharTabela();
  }

  // Faixas de diferença de validade: separa erro de poucos dias de quebra grave.
  const FAIXAS = [[1, 3, '1 a 3 dias'], [4, 6, '4 a 6 dias'], [7, 14, '7 a 14 dias'], [15, 29, '15 a 29 dias'], [30, Infinity, '30 dias ou mais']];

  function desenharGrafico() {
    const pesos = FAIXAS.map(() => 0);
    for (const p of visiveis) {
      for (const s of p.saidas) pesos[FAIXAS.findIndex(([a, b]) => s.atraso >= a && s.atraso <= b)] += s.kg;
    }
    const total = pesos.reduce((t, v) => t + v, 0);
    $('#bloco-grafico').hidden = !total;
    if (!total) return;
    const maior = Math.max(...pesos);
    const i = pesos.indexOf(maior);
    $('#titulo-grafico').textContent = `${pct.format(100 * maior / total)}% do peso divergente tem diferença de ${FAIXAS[i][2]}`;
    $('#grafico').replaceChildren(...FAIXAS.map(([, , nome], j) => el('li', {},
      el('span', {}, nome),
      el('span', { class: 'trilho' }, barra(pesos[j] / maior)),
      el('span', { class: 'valor' }, kg(pesos[j])))));
  }

  // Desempate pelo peso: 100% de 2.000 kg vem antes de 100% de 5 kg.
  function desenharTop() {
    const parte = (p) => (p.kgExpedido ? p.kgFora / p.kgExpedido : 0);
    const top = [...visiveis].sort((a, b) => parte(b) - parte(a) || b.kgFora - a.kgFora).slice(0, 10);
    $('#bloco-top').hidden = !top.length;
    if (!top.length) return;
    const totais = visiveis.filter((p) => parte(p) >= 0.9995).length;
    $('#titulo-top').textContent = totais > 1
      ? `${totais} produtos tiveram 100% do peso divergente`
      : `Top ${top.length}: de ${pct.format(100 * parte(top[0]))}% a ${pct.format(100 * parte(top[top.length - 1]))}% do peso divergente`;
    $('#ajuda-top').textContent = totais > 1
      ? 'Nesses produtos, toda expedição saiu com validade mais nova que a de um palete que ficou no CD. Nenhum quilo respeitou o FEFO.'
      : 'Ordenado pelo % do peso expedido que saiu divergente';
    // A barra mostra o peso: entre os primeiros o % costuma empatar em 100 e não diferencia nada.
    const maior = Math.max(...top.map((p) => p.kgFora));
    // Saiu: a validade mais nova expedida. Ficou: a mais antiga parada no CD.
    const linha = (classe, nome, trilho, ...valores) => el('li', { class: classe },
      nome, el('span', { class: 'trilho' }, ...trilho), ...valores.map((v) => el('span', { class: 'valor' }, v)));
    $('#top').replaceChildren(
      linha('cab', el('span', { class: 'nome' }, 'Produto'), [], '%', 'Peso', 'Val. que saiu', 'Peso que ficou', 'Val. que ficou', 'Local'),
      ...top.map((p) => linha(false, el('span', { class: 'nome', title: `${p.sku} - ${p.desc}` }, `${p.sku} - ${p.desc}`),
        [barra(p.kgFora / maior)], `${pct.format(100 * parte(p))}%`, kg(p.kgFora),
        d(p.saidas.reduce((m, s) => Math.max(m, s.val), 0)), kg(p.kgParado), d(p.vence), locais(p))));
  }

  // Local SRP dos paletes com a validade mais antiga (a da coluna "Val. que ficou").
  const locais = (p) => [...new Set(p.parados.filter((e) => F.dia(e.val) === F.dia(p.vence)).map((e) => e.srp).filter(Boolean))].join(', ') || '-';

  function barra(fracao) {
    const i = el('i');
    i.style.width = `${100 * fracao}%`;
    return i;
  }

  const COLUNAS = [
    ['desc', 'Produto'], ['vence', 'Vence em'], ['maiorAtraso', 'Maior diferença'],
    ['kgFora', 'Peso divergente'], ['kgParado', 'Peso parado'], ['valor', 'Valor divergente'],
  ];

  function ordenados() {
    const { chave, desc } = ordem;
    return [...visiveis].sort((a, b) => (desc ? -1 : 1) *
      (typeof a[chave] === 'string' ? a[chave].localeCompare(b[chave], 'pt-BR') : a[chave] - b[chave]));
  }

  function desenharTabela() {
    $('#tabela thead tr').replaceChildren(...COLUNAS.map(([chave, rotulo]) => el('th', {
      scope: 'col', class: chave === 'desc' ? false : 'num',
      'aria-sort': ordem.chave === chave ? (ordem.desc ? 'descending' : 'ascending') : false,
    }, el('button', {
      type: 'button', 'data-col': chave,
      onclick: () => {
        ordem = { chave, desc: ordem.chave === chave ? !ordem.desc : !['desc', 'vence'].includes(chave) };
        desenharTabela();
        $(`[data-col="${chave}"]`).focus();
      },
    }, rotulo))));

    const lista = ordenados();
    const linhas = [];
    for (const p of lista.slice(0, limite)) {
      const aberto = abertos.has(p.sku);
      linhas.push(el('tr', { class: aberto ? 'aberta' : false },
        el('th', { scope: 'row' }, el('button', {
          type: 'button', class: 'expandir', 'data-sku': p.sku, 'aria-expanded': String(aberto),
          onclick: () => {
            if (aberto) abertos.delete(p.sku); else abertos.add(p.sku);
            desenharTabela();
            $(`[data-sku="${CSS.escape(p.sku)}"]`).focus();
          },
        }, `${p.sku} - ${p.desc}`), el('small', {}, p.temp.toLowerCase())),
        el('td', { class: F.dia(p.vence) - hoje <= 15 ? 'num urgente' : 'num' }, emDias(p.vence)),
        el('td', { class: 'num' }, dias(p.maiorAtraso)),
        el('td', { class: 'num' }, kg(p.kgFora)),
        el('td', { class: 'num' }, kg(p.kgParado)),
        el('td', { class: 'num' }, p.custo === null ? 'sem custo' : reais.format(p.valor))));
      if (aberto) linhas.push(el('tr', { class: 'detalhe' }, el('td', { colspan: COLUNAS.length }, detalhe(p))));
    }
    if (!lista.length) linhas.push(el('tr', {}, el('td', { colspan: COLUNAS.length, class: 'vazio' }, 'Nenhum produto com esses filtros')));
    $('#tabela tbody').replaceChildren(...linhas);
    $('#mais').hidden = lista.length <= limite;
    $('#mais').textContent = `Mostrar mais (${lista.length - limite} restantes)`;
  }

  function mini(titulo, cabec, corpo) {
    return el('div', {}, el('h4', {}, titulo),
      el('div', { class: 'rolagem alta', tabindex: '0', role: 'region', 'aria-label': titulo },
        el('table', {},
          el('thead', {}, el('tr', {}, ...cabec.map((c) => el('th', { scope: 'col' }, c)))),
          el('tbody', {}, ...corpo.map((l) => el('tr', {}, ...l.map((v) => el('td', {}, v))))))));
  }

  // Peso por data de validade, da mais antiga para a mais nova. FEFO certo: o que saiu fica acima do que ficou.
  function linhaDoTempo(p) {
    const porDia = new Map();
    const somar = (t, campo, peso) => {
      const l = porDia.get(F.dia(t)) || { t, ficou: 0, saiu: 0 };
      l[campo] += peso;
      porDia.set(F.dia(t), l);
    };
    p.parados.forEach((e) => somar(e.val, 'ficou', e.kg));
    p.saidas.forEach((s) => somar(s.val, 'saiu', s.kg));
    const datas = [...porDia.values()].sort((a, b) => a.t - b.t);
    const maior = Math.max(...datas.map((l) => Math.max(l.ficou, l.saiu)));
    const celulaBarra = (peso, classe) => el('td', { class: classe }, ...(peso ? [el('span', { class: 'par' },
      el('span', { class: 'trilho' }, barra(Math.max(0.01, peso / maior))),
      el('span', { class: 'valor' }, kg(peso)))] : []));
    return el('div', { class: 'tempo' },
      el('h4', {}, `Saiu produto até ${dias(p.maiorAtraso)} mais novo que o parado no CD`),
      el('table', {},
        el('thead', {}, el('tr', {}, ...['Validade (antiga para nova)', 'Ficou no CD', 'Saiu na frente'].map((c) => el('th', { scope: 'col' }, c)))),
        el('tbody', {}, ...datas.map((l) => el('tr', {},
          el('th', { scope: 'row' }, d(l.t)), celulaBarra(l.ficou, 'ficou'), celulaBarra(l.saiu, 'saiu'))))));
  }

  function detalhe(p) {
    const saidas = [...p.saidas].sort((a, b) => b.atraso - a.atraso);
    return el('div', { class: 'comparar' },
      linhaDoTempo(p),
      mini(`Paletes mais antigos em estoque (${p.parados.length})`,
        ['Validade', 'Local', 'Etiqueta do palete', 'Área', 'Caixas', 'Peso'],
        p.parados.map((e) => [d(e.val), e.local, e.etiqueta, e.area.toLowerCase(), inteiro.format(e.cx), kg(e.kg)])),
      mini(`Expedido com validade mais nova (${saidas.length})`,
        ['Validade', 'Diferença (dias)', 'Palete', 'Carga', 'NF', 'Faturado em', 'Cliente', 'Caixas', 'Peso'],
        saidas.map((s) => [d(s.val), inteiro.format(s.atraso), s.palete, s.carga, s.nf, d(s.aviso), s.cliente, inteiro.format(s.cx), kg(s.kg)])));
  }

  $('#mais').addEventListener('click', () => { limite += 50; desenharTabela(); });

  // ---------- exportação ----------
  // Texto iniciado por = + - @ viraria fórmula no Excel; etiqueta longa viraria notação científica.
  const celula = (v) => {
    if (typeof v === 'number') return String(v);
    let t = String(v ?? '');
    if (/^\d{12,}$/.test(t)) return `="${t}"`;
    if (/^[=+\-@\t\r]/.test(t)) t = `'${t}`;
    return /[;"\n]/.test(t) ? `"${t.replace(/"/g, '""')}"` : t;
  };

  $('#baixar').addEventListener('click', () => {
    const linhas = [['Código', 'Produto', 'Etiqueta do palete', 'Local', 'Área', 'Validade', 'Dias para vencer', 'Caixas', 'Peso (kg)', 'Validade mais nova que saiu']];
    for (const p of ordenados()) {
      const nova = d(p.saidas.reduce((m, s) => Math.max(m, s.val), 0));
      for (const e of p.parados) {
        linhas.push([p.sku, p.desc, e.etiqueta, e.local, e.area, d(e.val), F.dia(e.val) - hoje, e.cx, String(e.kg).replace('.', ','), nova]);
      }
    }
    baixarArquivo('\uFEFF' + linhas.map((l) => l.map(celula).join(';')).join('\r\n'), 'text/csv;charset=utf-8', 'fefo-paletes-para-expedir.csv');
  });

  // ---------- relatório HTML para divulgar ----------
  // Um arquivo só, sem script: abre em qualquer navegador (e no celular). Leva os filtros da tela.
  function criterios() {
    const f = new FormData(form);
    const temp = f.get('temp');
    const busca = String(f.get('busca')).trim();
    return [
      `Diferença mínima: ${$('[name="minDias"]').selectedOptions[0].text}`,
      `estoque: ${f.getAll('area').join(', ').toLowerCase() || 'nenhum'}`,
      temp && `temperatura: ${temp.toLowerCase()}`,
      exLocal.excluidos.size && `sem os locais: ${[...exLocal.excluidos].join(', ')}`,
      busca && `busca: ${busca}`,
      exCliente.excluidos.size && `sem os clientes: ${[...exCliente.excluidos].join(', ')}`,
    ].filter(Boolean).join(' | ');
  }

  function montarRelatorio() {
    const copia = (s) => { const n = $(s).cloneNode(true); n.removeAttribute('id'); return n; };
    const grafico = copia('#bloco-grafico');
    const top = copia('#bloco-top');

    const produtos = ordenados().map((p) => el('details', {},
      el('summary', {},
        el('span', {}, el('b', {}, `${p.sku} - ${p.desc}`)),
        el('span', {}, F.dia(p.vence) > hoje ? `Vence em ${emDias(p.vence)}` : emDias(p.vence)),
        el('span', {}, `Divergente ${kg(p.kgFora)}`),
        el('span', {}, `Parado ${kg(p.kgParado)}`),
        el('span', {}, p.custo === null ? 'sem custo' : reais.format(p.valor))),
      detalhe(p)));

    const corpo = el('body', {},
      el('header', { class: 'topo' }, marcas(), el('h1', {}, 'Controle FEFO ', el('span', {}, 'CD MI')), el('p', {}, $('#periodo').textContent)),
      el('main', {},
        el('h2', {}, $('#conclusao').textContent),
        el('p', { class: 'criterios' }, criterios()),
        copia('.indicadores'),
        ...[grafico, top].filter((n) => !n.hidden),
        el('section', { class: 'bloco relatorio' },
          el('h3', {}, 'Produtos divergentes'),
          el('p', { class: 'ajuda' }, 'Divergente: expedido com validade mais nova havendo palete mais antigo em estoque'),
          ...produtos)));

    const cabeca = el('head', {},
      el('meta', { charset: 'utf-8' }),
      el('meta', { name: 'viewport', content: 'width=device-width, initial-scale=1' }),
      el('title', {}, `FEFO CD MI - estoque de ${d(hoje * 86400000)}`),
      copia('link[rel="icon"]'),
      copia('style'));
    return `<!doctype html>\n<html lang="pt-BR">${cabeca.outerHTML}${corpo.outerHTML}</html>`;
  }

  function baixarArquivo(conteudo, tipo, nome) {
    const a = el('a', { href: URL.createObjectURL(new Blob([conteudo], { type: tipo })), download: nome });
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 1000);
  }

  $('#exportar').addEventListener('click', () => {
    baixarArquivo(montarRelatorio(), 'text/html;charset=utf-8', `fefo-cd-mi-${new Date(hoje * 86400000).toISOString().slice(0, 10)}.html`);
  });

  globalThis.montarRelatorio = montarRelatorio; // usado no teste pelo console
  globalThis.carregarArquivos = carregar; // usado no teste pelo console
})();
