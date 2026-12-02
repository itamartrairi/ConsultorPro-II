/**
 * Testes da aplicação de modelo ao relatório (usada no botão "Aplicar" e na aplicação em lote).
 * Rode com: npx tsx test/modelosAplicacao.test.ts
 */
import { aplicarModeloAoRelatorio, definirComoPadrao, idDoModeloPadrao, type ModeloRelatorio } from '../src/lib/domain/modelosRelatorio';
import { ehDomingo } from '../src/lib/domain/agendaRegras';

function assert(cond: boolean, msg: string) {
  if (!cond) throw new Error(`FAIL: ${msg}`);
  console.log(`  OK: ${msg}`);
}

console.log('--- modelos: aplicação ---');

const modelo: ModeloRelatorio = {
  id: 'mei',
  nome: 'Modelo Padrão — Comercio_Mei',
  categoria: 'Comercio_Mei',
  descricao: '',
  atividades: [
    { nome: 'Diagnóstico e implantação de aplicativo de gestão financeira', cargaHoraria: '2h', solucaoProposta: 'Implantar app', resultadoEsperado: 'App em uso' } as any,
    { nome: 'Treinamento de uso do aplicativo', cargaHoraria: '1h' } as any,
    { nome: 'Geração de relatório final', cargaHoraria: '1h' } as any
  ]
};

// 29/11/2026 é domingo
const r = aplicarModeloAoRelatorio(modelo, '2026-11-29', { cargaHoraria: '34h', solucoesIndicadas: 'PROBLEMAS IDENTIFICADOS:\n• Falta de caixa\n\nSOLUÇÕES / AÇÕES PROPOSTAS:\n• antiga' } as any);
assert(r.atividades.length === 3, 'mantém as 3 atividades do modelo');
assert(r.cargaFormatada === '4hs', 'carga total 2h + 1h + 1h = 4hs');
assert(r.dadosConsultoria.cargaHoraria === '4hs', 'atualiza a carga horária da consultoria');
assert(r.atividades.every(a => a.status === 'Pendente'), 'atividades começam pendentes');
assert(r.atividades.every(a => !ehDomingo(a.dataInicio!) && !ehDomingo(a.dataFim!)), 'nenhuma data cai no domingo');
assert(r.atividades[0].dataInicio === '2026-11-30', 'diagnóstico no domingo → 1ª atividade na segunda');
assert(r.dadosConsultoria.solucoesIndicadas!.startsWith('PROBLEMAS IDENTIFICADOS:\n• Falta de caixa'), 'preserva os problemas identificados do cliente');
assert(r.dadosConsultoria.solucoesIndicadas!.includes('Atividade 1 (Diagnóstico e implantação'), 'lista as soluções do modelo');
assert(!r.dadosConsultoria.solucoesIndicadas!.includes('antiga'), 'substitui as soluções antigas');

const lista: ModeloRelatorio[] = [
  { ...modelo, id: 'antigo', nome: 'Antigo' },
  { ...modelo, id: 'novo', nome: 'Novo' }
];
assert(idDoModeloPadrao(lista, 'Comercio_Mei') === 'antigo', 'padrão é o primeiro do segmento');
assert(idDoModeloPadrao(definirComoPadrao(lista, 'novo'), 'comércio_mei') === 'novo', 'definir como padrão troca o padrão');

console.log('Todos os testes de modelosAplicacao passaram com sucesso!');
