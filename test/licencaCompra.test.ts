import assert from 'node:assert/strict';
import { aplicarCompra, buscarCompra, idDaConta, lerResposta } from '../src/lib/licencaCompra';
import { addDaysIso, computeLicenseDaysLeft } from '../src/lib/licenseDays';

const mem: Record<string, string> = {};
(globalThis as any).localStorage = { getItem: (k: string) => mem[k] ?? null, setItem: (k: string, v: string) => { mem[k] = v; }, removeItem: (k: string) => { delete mem[k]; } };
const diaDe = (n: number) => Math.floor((Date.now() - Date.UTC(2025, 0, 1)) / 86400000) + n;
let resposta: any = {}; const pedidos: any[] = [];
(globalThis as any).fetch = async (_u: string, o: any) => {
  if (resposta === null) throw new Error('sem rede');
  const c = JSON.parse(o.body); pedidos.push(c);
  return { ok: true, json: async () => (resposta[c.email] || { status: 'sem_compra' }) };
};

(async () => {
  const id = await idDaConta('uid1');
  assert.match(id, /^[A-HJ-NP-Z2-9]{8}$/);
  assert.equal(id, await idDaConta('uid1'));
  assert.notEqual(id, await idDaConta('uid2'));

  const vencido = { tipoPlano: 'Teste', diasTeste: 30, dataCadastro: new Date(Date.now() - 60 * 86400000).toISOString() };
  assert.ok(computeLicenseDaysLeft(vencido) <= 0);

  // Compra em outro e-mail: o do cadastro não tem compra, o informado tem.
  resposta = { 'outro@x.com': { status: 'ativa', plano: 'mensal', anual: true, dias: diaDe(370) } };
  let c = await buscarCompra(['Outro@x.com ', 'login@x.com'], 'uid1');
  assert.equal(pedidos[0].app, 'CPR');
  const liberado = aplicarCompra(vencido, c);
  assert.equal(liberado.tipoPlano, 'Anual');
  assert.ok(computeLicenseDaysLeft(liberado) >= 370);

  // Servidor fora do ar: vale a última confirmação; reembolso apaga.
  resposta = null;
  assert.equal((await buscarCompra(['outro@x.com'], 'uid1')).status, 'ativa');
  assert.equal((await buscarCompra(['outro@x.com'], 'uid2')).status, 'offline');
  resposta = { 'outro@x.com': { status: 'cancelada' } };
  c = await buscarCompra(['outro@x.com'], 'uid1');
  assert.equal(c.status, 'cancelada');
  assert.equal(aplicarCompra(vencido, c), vencido);
  resposta = null;
  assert.equal((await buscarCompra(['outro@x.com'], 'uid1')).status, 'offline');

  // Último dia com folga ainda abre; o seguinte não.
  assert.ok(computeLicenseDaysLeft(aplicarCompra(vencido, lerResposta({ status: 'ativa', plano: 'mensal', dias: diaDe(0) }))) >= 1);
  // Nunca encurta o que o administrador liberou nem mexe em Definitiva.
  const manual = { tipoPlano: 'Anual', validadeLicenca: addDaysIso(200) };
  assert.equal(aplicarCompra(manual, lerResposta({ status: 'ativa', plano: 'mensal', dias: diaDe(30) })), manual);
  assert.equal(aplicarCompra({ tipoPlano: 'Definitiva' }, lerResposta({ status: 'ativa', plano: 'mensal', dias: 1 })).tipoPlano, 'Definitiva');
  assert.equal(lerResposta({ erro: 'app' }).status, 'offline');
  console.log('Todos os testes de licencaCompra passaram com sucesso!');
})().catch(e => { console.error(e); process.exit(1); });
