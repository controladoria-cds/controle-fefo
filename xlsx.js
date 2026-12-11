// .xlsx -> um texto por aba, no mesmo formato dos CSVs (";", 1.050,5 vira 1050,5, data dd/mm/aaaa hh:mm:ss).
// Sem biblioteca: ZIP lido à mão + DecompressionStream. shortcut: sem ZIP64 (arquivo > 4 GB).
(function () {
  async function descompactar(buf) {
    const v = new DataView(buf);
    let fim = buf.byteLength - 22;
    while (fim >= 0 && v.getUint32(fim, true) !== 0x06054b50) fim--;
    if (fim < 0) throw new Error('arquivo Excel corrompido.');
    const arquivos = {};
    let p = v.getUint32(fim + 16, true);
    for (let i = v.getUint16(fim + 10, true); i > 0; i--) {
      const metodo = v.getUint16(p + 10, true);
      const tam = v.getUint32(p + 20, true);
      const nNome = v.getUint16(p + 28, true);
      const local = v.getUint32(p + 42, true);
      const nome = new TextDecoder().decode(new Uint8Array(buf, p + 46, nNome));
      const ini = local + 30 + v.getUint16(local + 26, true) + v.getUint16(local + 28, true);
      arquivos[nome] = async () => {
        const dados = new Blob([new Uint8Array(buf, ini, tam)]);
        const fluxo = metodo ? dados.stream().pipeThrough(new DecompressionStream('deflate-raw')) : dados.stream();
        // sem prefixo de namespace: há geradores que escrevem <x:row>
        return (await new Response(fluxo).text()).replace(/<(\/?)\w+:/g, '<$1');
      };
      p += 46 + nNome + v.getUint16(p + 30, true) + v.getUint16(p + 32, true);
    }
    return arquivos;
  }

  const ENTIDADES = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
  const xml = (s) => s.replace(/&(#x?)?(\w+);/g, (m, num, c) =>
    num ? String.fromCodePoint(parseInt(c, num === '#x' ? 16 : 10)) : ENTIDADES[c] ?? m);
  const textos = (s) => xml([...s.replace(/<rPh[\s\S]*?<\/rPh>/g, '').matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)].map((m) => m[1]).join(''));
  const attr = (s, nome) => new RegExp(`\\s${nome}="([^"]*)"`).exec(s)?.[1];
  const elementos = (s, tag) => [...s.matchAll(new RegExp(`<${tag}(\\s[^>]*?)?(?:/>|>([\\s\\S]*?)</${tag}>)`, 'g'))].map((m) => [m[1] || '', m[2] || '']);

  // para cada estilo de célula: é data?
  function estilosDeData(estilos) {
    const proprios = {};
    for (const [a] of elementos(estilos, 'numFmt')) proprios[attr(a, 'numFmtId')] = xml(attr(a, 'formatCode') || '');
    const xfs = /<cellXfs[\s\S]*?<\/cellXfs>/.exec(estilos)?.[0] || '';
    return elementos(xfs, 'xf').map(([a]) => {
      const id = +attr(a, 'numFmtId');
      return (id >= 14 && id <= 22) || /[dy]/i.test((proprios[id] || '').replace(/"[^"]*"|\[[^\]]*\]|\\./g, ''));
    });
  }

  const dois = (n) => String(n).padStart(2, '0');
  function dataExcel(serial) {
    const d = new Date(Math.round((serial - 25569) * 86400) * 1000);
    return `${dois(d.getUTCDate())}/${dois(d.getUTCMonth() + 1)}/${d.getUTCFullYear()} ${dois(d.getUTCHours())}:${dois(d.getUTCMinutes())}:${dois(d.getUTCSeconds())}`;
  }

  async function ler(buf) {
    const zip = await descompactar(buf);
    const abrir = async (nome) => (zip[nome] ? zip[nome]() : '');
    const comuns = elementos(await abrir('xl/sharedStrings.xml'), 'si').map(([, c]) => textos(c));
    const ehData = estilosDeData(await abrir('xl/styles.xml'));
    const abas = Object.keys(zip).filter((n) => /^xl\/worksheets\/[^/]+\.xml$/.test(n)).sort();
    if (!abas.length) throw new Error('não é uma planilha .xlsx.');

    return Promise.all(abas.map(async (aba) => elementos(await abrir(aba), 'row').map(([, linha]) => {
      const celulas = [];
      for (const [a, c] of elementos(linha, 'c')) {
        const letras = /^[A-Z]+/.exec(attr(a, 'r') || '')?.[0];
        const col = letras ? [...letras].reduce((n, l) => n * 26 + l.charCodeAt(0) - 64, 0) - 1 : celulas.length;
        const tipo = attr(a, 't');
        const v = /<v(?:\s[^>]*)?>([\s\S]*?)<\/v>/.exec(c)?.[1];
        let valor = '';
        if (tipo === 'inlineStr') valor = textos(c);
        else if (v === undefined) valor = '';
        else if (tipo === 's') valor = comuns[+v] ?? '';
        else if (tipo && tipo !== 'n') valor = xml(v);
        else if (ehData[+attr(a, 's') || 0]) valor = dataExcel(+v);
        else valor = String(+v).replace('.', ',');
        celulas[col] = valor.replace(/[\r\n]+/g, ' ');
      }
      return Array.from(celulas, (x) => x ?? '').join(';');
    }).join('\n')));
  }

  globalThis.Xlsx = { ler };
})();
