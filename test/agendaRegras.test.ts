/**
 * Testes das regras de agenda (sem domingo, sem choque de horário).
 * Rode com: npx tsx test/agendaRegras.test.ts
 */
import {
  ehDomingo,
  ajustarParaDiaDeAtendimento,
  horariosSeCruzam,
  encontrarConflitos,
  validarAgendamento,
  validarListaDeAtendimentos,
  type Agendamento
} from '../src/lib/domain/agendaRegras';
import { getActivityDateStr } from '../src/lib/formatters/dates';

function assert(cond: boolean, msg: string) {
  if (!cond) throw new Error(`FAIL: ${msg}`);
  console.log(`  OK: ${msg}`);
}

console.log('--- agendaRegras ---');

// 29/11/2026 é domingo; 30/11/2026 é segunda
assert(ehDomingo('2026-11-29') === true, '29/11/2026 é domingo');
assert(ehDomingo('2026-11-30') === false, '30/11/2026 não é domingo');
assert(ajustarParaDiaDeAtendimento('2026-11-29') === '2026-11-30', 'domingo vai para a segunda');
assert(ajustarParaDiaDeAtendimento('2026-11-28') === '2026-11-28', 'sábado continua sábado');

const a: Agendamento = { id: 'a', data: '2026-11-19', horaInicio: '07:00', horaFim: '09:00', cliente: 'Sulamita' };
const b: Agendamento = { id: 'b', data: '2026-11-19', horaInicio: '09:00', horaFim: '11:00', cliente: 'Maria Angélica' };
const c: Agendamento = { id: 'c', data: '2026-11-19', horaInicio: '08:30', horaFim: '10:00', cliente: 'Nilza' };
const d: Agendamento = { id: 'd', data: '2026-11-20', horaInicio: '08:30', horaFim: '10:00', cliente: 'Nilza' };

assert(horariosSeCruzam(a, b) === false, 'horários encostados (09:00) não se cruzam');
assert(horariosSeCruzam(a, c) === true, '07–09 cruza com 08:30–10');
assert(horariosSeCruzam(a, d) === false, 'dias diferentes não se cruzam');

assert(encontrarConflitos(c, [a, b, d]).length === 2, 'conflita com dois atendimentos do dia');
assert(encontrarConflitos({ ...a }, [a]).length === 0, 'não conflita consigo mesmo (mesmo id)');
assert(encontrarConflitos(c, [{ ...a, status: 'Cancelado' }]).length === 0, 'cancelado não ocupa horário');

assert(validarAgendamento(b, [a]).length === 0, 'agendamento válido passa');
assert(validarAgendamento({ ...b, data: '2026-11-29' }, []).some(e => e.includes('domingo')), 'bloqueia domingo');
assert(validarAgendamento(c, [a]).some(e => e.includes('Horário ocupado')), 'bloqueia choque de horário');
assert(validarAgendamento({ ...b, horaFim: '08:00' }, []).some(e => e.includes('hora de fim')), 'fim antes do início é inválido');

const lista: Agendamento[] = [a, b, c, { data: '2026-11-29', horaInicio: '07:00', horaFim: '08:00', cliente: 'X' }];
const problemas = validarListaDeAtendimentos(lista);
assert(problemas.filter(p => p.tipo === 'conflito').length === 2, 'lista: Nilza cruza com Sulamita e Maria Angélica');
assert(problemas.filter(p => p.tipo === 'domingo').length === 1, 'lista: aponta o domingo');

// Datas automáticas das atividades nunca caem no domingo
for (let i = 0; i < 10; i++) {
  assert(!ehDomingo(getActivityDateStr('2026-11-29', i)), `atividade ${i + 1} de um diagnóstico em domingo não cai no domingo`);
}
assert(getActivityDateStr('2026-11-21', 0) === '2026-11-21', 'atividade 1 fica na data do diagnóstico (sábado)');
assert(getActivityDateStr('2026-11-21', 1) === '2026-11-28', 'atividade 2 uma semana depois');

console.log('Todos os testes de agendaRegras passaram com sucesso!');
