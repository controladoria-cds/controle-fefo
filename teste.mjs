// node --test teste.mjs  (só dados fictícios)
import test from 'node:test';
import assert from 'node:assert/strict';
import './fefo.js';
import './xlsx.js';
import { deflateRawSync } from 'node:zlib';
const F = globalThis.Fefo;

const estoque = F.lerEstoque([
  'ETIQUETA PALETE;LOCALIZAÇÃO;COD. PRODUTO;PRODUTO;QTD CX;PESO;DATA DE VALIDADE;SITUAÇÃO;DATA DE CRIAÇÃO;ÁREA;LOC. BLOQ.;BLOQUEIO ATUAL - GRUPO',
  'A;C01;1;X;10;100,000;01/03/2027;D;01/12/2026 08:00:00;ARMAZEM;N;',
  'BLOQ;C01;1;X;10;100,000;01/01/2027;D;01/12/2026 08:00:00;ARMAZEM;N;20 - QUALIDADE',
  'DEPOIS;C01;1;X;10;100,000;01/02/2027;D;11/12/2026 08:00:00;ARMAZEM;N;',
  'AVARIA;C01;1;X;10;100,000;01/02/2027;D;01/12/2026 08:00:00;AVARIA;N;',
  'VENCIDO;C01;1;X;10;100,000;01/12/2026;D;01/11/2026 08:00:00;ARMAZEM;N;',
].join('\n'));

const cab = 'FILIAL;OE / VIAGEM;PLACA;CARGA;OPERAÇÃO;SIF;COD. PRODUTO;DESCRIÇÃO;QTDE;PESO;DT PRODUÇÃO;VALIDADE;SHELF;TEMPERATURA;PALETE;N. NF;PEDIDO;DT AVISO FATURAMENTO;CLIENTE';
const linha = (op, val, nfs = '10;20') => `573;1;ABC;9;${op};0;1;X;5;1.050,500;01/12/2026 00:00:00;${val} 00:00:00;3;SECO;P1;${nfs};09/12/2026 10:00:00;CLIENTE A`;
const saidas = F.lerSaidas([cab, linha('EXPEDICO', '01/05/2027'), linha('EXPEDICO', '01/05/2027', '10;11;12;20'), linha('EXPEDICO', '01/03/2027'), linha('RECEBIMENTO', '01/05/2027')].join('\n'));

test('leitura: só expedição, NF com ";" não desloca colunas', () => {
  assert.equal(saidas.length, 3);
  assert.equal(saidas[1].cliente, 'CLIENTE A');
  assert.equal(saidas[0].kg, 1050.5);
});

test('quebra só contra estoque livre, na área, existente no faturamento e não vencido', () => {
  const r = F.analisar({ saidas, estoque, custos: new Map([['1', 10]]) }, { areas: new Set(['ARMAZEM']) });
  const [p] = r.produtos;
  assert.deepEqual(p.parados.map((e) => e.etiqueta), ['A']);
  assert.equal(p.saidas.length, 2); // mesma validade do parado não é quebra
  assert.equal(p.maiorAtraso, 61);
  assert.equal(p.valor, 21010); // 2 x 1050,5 kg divergentes x 10
});

test('diferença mínima de dias filtra', () => {
  const r = F.analisar({ saidas, estoque, custos: new Map() }, { areas: new Set(['ARMAZEM']), minDias: 90 });
  assert.equal(r.produtos.length, 0);
});

test('arquivo é reconhecido pelo cabeçalho', () => {
  assert.equal(F.tipoDe(cab), 'saidas');
  assert.equal(F.tipoDe('CD_ITEM;CUSTO_MEDIO'), 'custos');
  assert.equal(F.tipoDe('outra;coisa'), null);
});

// ZIP mínimo: o suficiente para montar um .xlsx fictício
function zip(arquivos) {
  const locais = [];
  const central = [];
  let pos = 0;
  for (const [nome, conteudo] of Object.entries(arquivos)) {
    const dados = deflateRawSync(conteudo);
    const l = Buffer.alloc(30);
    l.writeUInt32LE(0x04034b50, 0); l.writeUInt16LE(8, 8); l.writeUInt32LE(dados.length, 18); l.writeUInt16LE(nome.length, 26);
    const c = Buffer.alloc(46);
    c.writeUInt32LE(0x02014b50, 0); c.writeUInt16LE(8, 10); c.writeUInt32LE(dados.length, 20); c.writeUInt16LE(nome.length, 28); c.writeUInt32LE(pos, 42);
    locais.push(l, Buffer.from(nome), dados);
    central.push(c, Buffer.from(nome));
    pos += 30 + nome.length + dados.length;
  }
  const f = Buffer.alloc(22);
  f.writeUInt32LE(0x06054b50, 0); f.writeUInt16LE(central.length / 2, 10); f.writeUInt32LE(pos, 16);
  return new Uint8Array(Buffer.concat([...locais, ...central, f])).buffer;
}

test('estoque: LOC. SRP é opcional', () => {
  const cab = 'ETIQUETA PALETE;LOCALIZAÇÃO;COD. PRODUTO;PRODUTO;QTD CX;PESO;DATA DE VALIDADE;SITUAÇÃO;DATA DE CRIAÇÃO;ÁREA;LOC. BLOQ.;BLOQUEIO ATUAL - GRUPO;LOC. SRP';
  assert.equal(F.lerEstoque(`${cab}\nA;C01;1;X;10;1,0;01/03/2027;D;01/12/2026 08:00:00;ARMAZEM;N;;1135`)[0].srp, '1135');
  assert.equal(estoque[0].srp, '');
});

test('xlsx: texto, número, data, célula vazia', async () => {
  const [texto] = await globalThis.Xlsx.ler(zip({
    'xl/sharedStrings.xml': '<sst><si><t>CD_ITEM</t></si><si><r><t>CUSTO_</t></r><r><t>MEDIO</t></r></si></sst>',
    'xl/styles.xml': '<styleSheet><cellXfs><xf numFmtId="0"/><xf numFmtId="14"/></cellXfs></styleSheet>',
    'xl/worksheets/sheet1.xml': '<worksheet><sheetData><row><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>'
      + '<row><c r="A2"><v>123</v></c><c r="B2" s="0"/><c r="C2" t="n"><v>1050.5</v></c><c r="D2" s="1"><v>46082.5</v></c><c r="E2" t="inlineStr"><is><t>A &amp; B</t></is></c></row></sheetData></worksheet>',
  }));
  assert.equal(texto, 'CD_ITEM;CUSTO_MEDIO\n123;;1050,5;01/03/2026 12:00:00;A & B');
  assert.equal(F.tipoDe(texto), 'custos');
});
