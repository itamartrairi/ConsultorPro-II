/**
 * Modelos de consultoria (plano de trabalho) usados para REPLICAR planos entre clientes
 * do mesmo segmento. Ficam no navegador (e entram no backup) na chave abaixo.
 *
 * Quando um plano é gerado para um segmento que ainda não tem modelo, o app cria
 * automaticamente um "Modelo Padrão" daquele segmento a partir do plano gerado.
 */
import type { AtividadeCronograma, DadosConsultoria } from '../../types/domain';
import { estruturarPlano, horasDe, horasDeTexto } from './planoAcao';
import { getActivityDateStr } from '../formatters/dates';
import { ajustarParaDiaDeAtendimento } from './agendaRegras';

export interface ModeloRelatorio {
  id: string;
  nome: string;
  categoria: string;
  descricao: string;
  atividades: AtividadeCronograma[];
  padraoAutomatico?: boolean;
  criadoEm?: string;
}

export const MODELOS_STORAGE_KEY = 'custom_modelos_relatorio_v2';
/** Evento disparado quando a lista de modelos muda (a tela de cronograma recarrega). */
export const MODELOS_EVENTO = 'modelos-relatorio-atualizados';

const norm = (s: unknown) =>
  String(s ?? '')
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .trim();

export function carregarModelos(padroes: ModeloRelatorio[]): ModeloRelatorio[] {
  try {
    const salvo = localStorage.getItem(MODELOS_STORAGE_KEY);
    if (salvo) {
      const lista = JSON.parse(salvo);
      if (Array.isArray(lista) && lista.length) return lista;
    }
  } catch {
    /* usa os padrões */
  }
  return padroes;
}

export function salvarModelos(lista: ModeloRelatorio[]): void {
  try {
    localStorage.setItem(MODELOS_STORAGE_KEY, JSON.stringify(lista));
  } catch (e) {
    console.warn('[Modelos] Não foi possível salvar os modelos:', e);
  }
  try {
    window.dispatchEvent(new CustomEvent(MODELOS_EVENTO));
  } catch {
    /* ambiente sem window */
  }
}

/** Modelo do segmento: categoria igual ao segmento (ignora acentos e maiúsculas). */
export function encontrarModeloDoSegmento(lista: ModeloRelatorio[], segmento?: string): ModeloRelatorio | undefined {
  const alvo = norm(segmento);
  if (!alvo || alvo === 'geral') return undefined;
  return lista.find((m) => norm(m.categoria) === alvo) || lista.find((m) => m.padraoAutomatico && norm(m.nome).includes(alvo));
}

/** Remove dados específicos do cliente (datas, status, evidências, KPIs) para servir de modelo. */
export function paraModelo(atividades: AtividadeCronograma[]): AtividadeCronograma[] {
  return (atividades || []).map((a, i) => {
    const { dataInicio, dataFim, horaInicio, horaFim, evidencias, progressoKPI, metaKPI, ...resto } = a as any;
    return { ...resto, status: 'Pendente', ordem: i } as AtividadeCronograma;
  });
}

export function criarModeloPadrao(segmento: string, atividades: AtividadeCronograma[], cargaHoraria?: string | number): ModeloRelatorio {
  const nomeSegmento = String(segmento || 'Geral').trim() || 'Geral';
  const validas = (atividades || []).filter((a) => a && (a.nome || a.solucaoProposta));
  const estrutura = validas.length > 0
    ? validas
    : estruturarPlano(atividades, cargaHoraria ?? atividades.reduce((s, a) => s + horasDe(a), 0));
  const horas = estrutura.reduce((s, a) => s + horasDe(a), 0);
  return {
    id: `padrao_${norm(nomeSegmento).replace(/[^a-z0-9]+/g, '_')}_${Date.now()}`,
    nome: `Modelo Padrão — ${nomeSegmento}`,
    categoria: nomeSegmento,
    descricao:
      `Modelo criado automaticamente a partir do diagnóstico (${horas}h, ${estrutura.length} atividades): ` +
      'diagnóstico, devolutiva, ferramentas de gestão, solução dos problemas críticos do segmento, análise final e relatório. ' +
      'Use "Aplicar" ou "Replicar" para reutilizar em outros clientes deste segmento.',
    atividades: paraModelo(estrutura),
    padraoAutomatico: true,
    criadoEm: new Date().toISOString(),
  };
}

/**
 * Garante que o segmento tenha um modelo. Se não houver, cria o "Modelo Padrão" a partir
 * das atividades informadas e salva. Retorna o modelo e se ele foi criado agora.
 */
export function garantirModeloPadrao(
  segmento: string | undefined,
  atividades: AtividadeCronograma[],
  cargaHoraria: string | number | undefined,
  padroes: ModeloRelatorio[]
): { modelo?: ModeloRelatorio; criado: boolean } {
  const seg = String(segmento || '').trim();
  if (!seg || norm(seg) === 'geral' || !atividades?.length) return { criado: false };
  const lista = carregarModelos(padroes);
  const existente = encontrarModeloDoSegmento(lista, seg);
  if (existente) return { modelo: existente, criado: false };
  const modelo = criarModeloPadrao(seg, atividades, cargaHoraria);
  salvarModelos([...lista, modelo]);
  return { modelo, criado: true };
}

/**
 * Marca qual modelo é o padrão do segmento (o primeiro que `encontrarModeloDoSegmento` devolve).
 * Usado para mostrar o selo "Padrão" e para escolher o modelo na aplicação em lote.
 */
export function idDoModeloPadrao(lista: ModeloRelatorio[], segmento?: string): string | undefined {
  return encontrarModeloDoSegmento(lista, segmento)?.id;
}

/** Coloca o modelo escolhido como padrão do segmento (passa a ser o primeiro da lista). */
export function definirComoPadrao(lista: ModeloRelatorio[], id: string): ModeloRelatorio[] {
  const alvo = lista.find((m) => m.id === id);
  if (!alvo) return lista;
  return [alvo, ...lista.filter((m) => m.id !== id)];
}

export interface ResultadoAplicacaoModelo {
  atividades: AtividadeCronograma[];
  dadosConsultoria: DadosConsultoria;
  cargaFormatada: string;
}

/**
 * Monta o relatório de um diagnóstico a partir de um modelo: as atividades do modelo
 * (datas a partir da data do diagnóstico, uma por semana, nunca no domingo), a carga horária
 * total e os textos de soluções e resultados esperados.
 */
export function aplicarModeloAoRelatorio(
  modelo: ModeloRelatorio,
  dataDiagnostico: unknown,
  dadosAtuais?: DadosConsultoria | null
): ResultadoAplicacaoModelo {
  const atvsModelo = Array.isArray(modelo?.atividades) ? modelo.atividades : [];
  const totalHoras = atvsModelo.reduce((acc, a) => acc + horasDeTexto(a?.cargaHoraria), 0);
  const cargaFormatada = totalHoras > 0
    ? `${totalHoras}hs`
    : (dadosAtuais?.cargaHoraria || `${atvsModelo.length * 4}hs`);

  const atividades: AtividadeCronograma[] = atvsModelo.map((s, idx) => {
    const padrao = getActivityDateStr(dataDiagnostico, idx);
    const inicio = ajustarParaDiaDeAtendimento(s.dataInicio || padrao);
    const fim = ajustarParaDiaDeAtendimento(s.dataFim || s.dataInicio || padrao);
    return {
      ...s,
      ordem: idx,
      status: 'Pendente',
      dataInicio: inicio,
      dataFim: fim,
      evidencias: []
    } as AtividadeCronograma;
  });

  const solucoesLista = atividades
    .filter((s) => s && (s.nome || s.solucaoProposta))
    .map((s, i) => `• Atividade ${i + 1} (${s.nome}): ${s.solucaoProposta || s.descricao || s.nome}`)
    .join('\n');

  const resultadosLista = atividades
    .map((s) => (s.resultadoEsperado || s.solucaoProposta || s.nome || '').trim())
    .filter(Boolean)
    .map((r) => (r.startsWith('•') ? r : `• ${r}`))
    .join('\n');

  let probsHeader = 'PROBLEMAS IDENTIFICADOS:\n• Necessidade de organização das rotinas financeiras, controle por ciclo e apuração de resultados\n\n';
  if (dadosAtuais?.solucoesIndicadas?.includes('PROBLEMAS IDENTIFICADOS:')) {
    probsHeader = dadosAtuais.solucoesIndicadas.split('SOLUÇÕES / AÇÕES PROPOSTAS:')[0];
  }

  return {
    atividades,
    cargaFormatada,
    dadosConsultoria: {
      ...(dadosAtuais || {}),
      cargaHoraria: cargaFormatada,
      solucoesIndicadas: `${probsHeader}SOLUÇÕES / AÇÕES PROPOSTAS:\n${solucoesLista}`,
      resultadosEsperados: resultadosLista
    } as DadosConsultoria
  };
}
