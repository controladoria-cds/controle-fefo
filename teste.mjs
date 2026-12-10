// node --test teste.mjs  (só dados fictícios)
import test from 'node:test';
import assert from 'node:assert/strict';
import './fefo.js';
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
  assert.equal(p.kgPreterido, 100);
  assert.equal(p.valor, 1000);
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
