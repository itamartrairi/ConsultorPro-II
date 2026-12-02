/**
 * Testes da leitura da planilha de atendimentos.
 * Rode com: npx tsx test/importarAtendimentos.test.ts
 */
import {
  lerLinhasDeAtendimento,
  casarCliente,
  dataDaCelula,
  horaDaCelula,
  tipoDoAtendimento,
  type EmpresaParaCasar
} from '../src/lib/domain/importarAtendimentos';

function assert(cond: boolean, msg: string) {
  if (!cond) throw new Error(`FAIL: ${msg}`);
  console.log(`  OK: ${msg}`);
}

console.log('--- importarAtendimentos ---');

assert(dataDaCelula(new Date(Date.UTC(2026, 10, 19))) === '2026-11-19', 'data vinda como Date (UTC)');
assert(dataDaCelula('21/11/2026') === '2026-11-21', 'data em texto dd/mm/aaaa');
assert(dataDaCelula(46345) === '2026-11-19', 'data como número serial do Excel');
assert(horaDaCelula(new Date(Date.UTC(1899, 11, 30, 7, 0))) === '07:00', 'hora vinda como Date');
assert(horaDaCelula(0.375) === '09:00', 'hora como fração do dia');
assert(horaDaCelula('7:00') === '07:00', 'hora em texto');
assert(horaDaCelula('13h') === '13:00', 'hora "13h"');

const planilha: unknown[][] = [
  ['Data', 'Início', 'Fim', 'Instrutor', 'Área', 'Atendimento', 'Cliente', 'CPF', 'Telefone', 'Local (Cozinha)', 'Município'],
  ['19/11/2026', '07:00', '09:00', 'Itamar', null, 'Atendimento 1', 'Sulamita Silvana da Mota Sales', '036.654.553-16', '', 'Cozinha', 'Paraipaba'],
  ['19/11/2026', '17:00', '19:00', 'Itamar', 'Finanças', 'Atendimento 1', 'Adriana M. de Souza da Silva', '143.359.328-98', '', 'Cozinha', 'Paraipaba'],
  [null, null, null, null, null, null, null, null, null, null, null]
];
const linhas = lerLinhasDeAtendimento(planilha);
assert(linhas.length === 2, 'lê as duas linhas preenchidas e ignora a vazia');
assert(linhas[0].data === '2026-11-19' && linhas[0].horaInicio === '07:00' && linhas[0].horaFim === '09:00', 'campos de data e hora');
assert(linhas[1].cpf === '14335932898', 'CPF só com dígitos');
assert(linhas[1].linha === 3, 'guarda o número da linha da planilha');

const empresas: EmpresaParaCasar[] = [
  { id: 'adriana', nome: 'Adriana Maria de Sousa da Silva' },
  { id: 'sulamita', nome: 'Sulamita Silvana da Mota Sales', cpfRepresentante: '036.654.553-16' },
  { id: 'regina', nome: 'Regina Feijo Pinto - Viver e Brilhar' },
  { id: 'rita1', nome: 'Rita Clecia Chaves Pinheiro' },
  { id: 'rita2', nome: 'Rita Clécia Chaves Pinheiro' },
  { id: 'maria1', nome: 'Maria Silva Lourenço' },
  { id: 'maria2', nome: 'Maria Silvana da Silva' }
];

const r1 = casarCliente('Sulamita', '036.654.553-16', empresas);
assert(r1.tipo === 'encontrado' && r1.empresaId === 'sulamita' && r1.criterio === 'cpf', 'casa pelo CPF');
const r2 = casarCliente('Regina Feijo Pinto', '', empresas);
assert(r2.tipo === 'encontrado' && r2.empresaId === 'regina', 'casa pelo nome sem o complemento');
const r3 = casarCliente('Adriana M. de Souza da Silva', '143.359.328-98', empresas);
assert(r3.tipo === 'encontrado' && r3.empresaId === 'adriana' && r3.criterio === 'aproximado', 'casa por primeiro e último nome');
const r4 = casarCliente('Rita Clecia Chaves Pinheiro', '', empresas);
assert(r4.tipo === 'ambiguo' && r4.candidatos.length === 2, 'cadastro duplicado vira "ambíguo"');
const r5 = casarCliente('Maria Silva Lourenço', '', empresas);
assert(r5.tipo === 'encontrado' && r5.empresaId === 'maria1', 'não confunde Maria Silva Lourenço com Maria Silvana da Silva');
assert(casarCliente('Fulano de Tal', '', empresas).tipo === 'nao_encontrado', 'cliente inexistente');

assert(tipoDoAtendimento('Atendimento 1') === 'Sessão de Diagnóstico', 'Atendimento 1 = sessão de diagnóstico');
assert(tipoDoAtendimento('Atendimento 3') === 'Acompanhamento', 'Atendimento 3 = acompanhamento');

console.log('Todos os testes de importarAtendimentos passaram com sucesso!');

import { empresasParecidas } from '../src/lib/domain/importarAtendimentos';
console.log('--- empresasParecidas ---');
const base: EmpresaParaCasar[] = [
  { id: '1', nome: 'Rita Clecia Chaves Pinheiro', cpfRepresentante: '001.183.143-65' },
  { id: '2', nome: 'Cicera Farias da Silva - Renascer' }
];
assert(empresasParecidas({ razaoSocial: 'Rita Clécia Chaves Pinheiro' }, base).length === 1, 'acusa nome igual com acento diferente');
assert(empresasParecidas({ razaoSocial: 'Outra Pessoa', cpfRepresentante: '00118314365' }, base).length === 1, 'acusa CPF repetido');
assert(empresasParecidas({ razaoSocial: 'Cícera Farias da Silva' }, base).length === 1, 'acusa nome igual sem o complemento');
assert(empresasParecidas({ razaoSocial: 'Maria Nova' }, base).length === 0, 'nome novo não acusa');
assert(empresasParecidas({ id: '1', razaoSocial: 'Rita Clecia Chaves Pinheiro' }, base).length === 0, 'não compara o cadastro com ele mesmo');
console.log('Todos os testes de empresasParecidas passaram com sucesso!');
