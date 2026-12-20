/**
 * Ligação das ferramentas do método com as tabelas do app:
 *   empresas (cadastro), diagnosticos, tarefas_plano (Plano de Ação/Kanban),
 *   agenda_eventos (Agenda) e documentos_metodo (as próprias ferramentas).
 *
 * Leitura: tudo do cliente escolhido é carregado em tempo real (onSnapshot), então o que
 * muda no Kanban ou na Agenda aparece na ferramenta sem recarregar.
 * Escrita: as ferramentas criam tarefas no Plano de Ação e compromissos na Agenda, com as
 * mesmas regras do resto do app (sem domingo e sem horário cruzado com outro cliente).
 */
import { useEffect, useState } from 'react';
import { db } from '../../firebase';
import {
  collection, query, where, onSnapshot, addDoc, doc, setDoc, deleteDoc, getDocs, getWorkspaceUid,
} from '../../lib/firestoreOwned';
import type { Diagnostico, Empresa } from '../../types/domain';
import { validarAgendamento } from '../../lib/domain/agendaRegras';
import type { Campo, DocumentoMetodo, Ferramenta, ValorCampo } from './tipos';
import { FERRAMENTAS } from './ferramentas';

export const COLECAO = 'documentos_metodo';
const CHAVE_LOCAL = 'documentos_metodo_local';

export interface Tarefa {
  id: string;
  empresaId?: string;
  diagnosticoId?: string;
  problema?: string;
  acoes?: string;
  solucaoSugerida?: string;
  area?: string;
  status?: string;
  prioridade?: string;
  responsavel?: string;
  dataInicio?: any;
  dataFim?: any;
  dataVencimento?: any;
}

export interface EventoAgenda {
  id: string;
  titulo: string;
  data: string;
  horaInicio: string;
  horaFim: string;
  empresaId?: string | null;
  status?: string;
  tipo?: string;
}

export interface DadosCliente {
  empresa?: Empresa;
  diagnosticos: Diagnostico[];
  tarefas: Tarefa[];
  agenda: EventoAgenda[];
  /** Todos os compromissos do consultor (para conferir choque de horário). */
  agendaGeral: EventoAgenda[];
  documentos: DocumentoMetodo[];
  carregando: boolean;
}

// ───────────────────────── utilidades ─────────────────────────

export function dataISO(v: any): string {
  if (!v) return '';
  try {
    if (typeof v === 'string') return v.slice(0, 10);
    if (typeof v?.toDate === 'function') return v.toDate().toISOString().slice(0, 10);
    if (typeof v?.seconds === 'number') return new Date(v.seconds * 1000).toISOString().slice(0, 10);
    if (v instanceof Date) return v.toISOString().slice(0, 10);
  } catch {}
  return '';
}

export function dataBR(v: any): string {
  const iso = dataISO(v);
  if (!iso || iso.length < 10) return '';
  const [a, m, d] = iso.split('-');
  return `${d}/${m}/${a}`;
}

const hojeISO = () => {
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
};

function lerLocal(): DocumentoMetodo[] {
  try { return JSON.parse(localStorage.getItem(CHAVE_LOCAL) || '[]'); } catch { return []; }
}
function gravarLocal(lista: DocumentoMetodo[]) {
  try { localStorage.setItem(CHAVE_LOCAL, JSON.stringify(lista)); } catch {}
}

// ───────────────────────── leitura em tempo real ─────────────────────────

/** Carrega tudo o que está ligado a um cliente. */
export function useDadosCliente(empresaId: string | null, empresas: Empresa[], diagnosticos: Diagnostico[]): DadosCliente {
  const [tarefas, setTarefas] = useState<Tarefa[]>([]);
  const [agendaGeral, setAgendaGeral] = useState<EventoAgenda[]>([]);
  const [documentos, setDocumentos] = useState<DocumentoMetodo[]>([]);
  const [carregando, setCarregando] = useState(false);

  useEffect(() => {
    const uid = getWorkspaceUid();
    if (!empresaId) { setTarefas([]); setDocumentos([]); return; }
    if (!uid) {
      setTarefas([]);
      setDocumentos(lerLocal().filter(d => d.empresaId === empresaId));
      return;
    }
    setCarregando(true);
    const desligar: (() => void)[] = [];
    desligar.push(onSnapshot(
      query(collection(db, 'tarefas_plano'), where('ownerId', '==', uid), where('empresaId', '==', empresaId)),
      snap => { setTarefas(snap.docs.map(d => ({ id: d.id, ...(d.data() as any) }))); setCarregando(false); },
      () => setCarregando(false),
    ));
    desligar.push(onSnapshot(
      query(collection(db, COLECAO), where('ownerId', '==', uid), where('empresaId', '==', empresaId)),
      snap => setDocumentos(snap.docs.map(d => ({ id: d.id, ...(d.data() as any) }))),
      () => setDocumentos(lerLocal().filter(d => d.empresaId === empresaId)),
    ));
    return () => desligar.forEach(f => f());
  }, [empresaId]);

  useEffect(() => {
    const uid = getWorkspaceUid();
    if (!uid) return;
    return onSnapshot(
      query(collection(db, 'agenda_eventos'), where('ownerId', '==', uid)),
      snap => setAgendaGeral(snap.docs.map(d => ({ id: d.id, ...(d.data() as any) }))),
      () => {},
    );
  }, []);

  const empresa = empresas.find(e => e.id === empresaId);
  const diags = diagnosticos
    .filter(d => d.empresaId === empresaId)
    .sort((a, b) => dataISO(b.dataDiagnostico).localeCompare(dataISO(a.dataDiagnostico)));
  const agenda = agendaGeral
    .filter(e => e.empresaId === empresaId)
    .sort((a, b) => (a.data + a.horaInicio).localeCompare(b.data + b.horaInicio));

  return { empresa, diagnosticos: diags, tarefas, agenda, agendaGeral, documentos, carregando };
}

/** Lista todos os documentos do método do consultor (para a lista de cada ferramenta). */
export function useDocumentosMetodo(ferramentaId?: string) {
  const [docs, setDocs] = useState<DocumentoMetodo[]>([]);
  const [carregando, setCarregando] = useState(true);
  useEffect(() => {
    const uid = getWorkspaceUid();
    if (!uid) {
      setDocs(lerLocal().filter(d => !ferramentaId || d.ferramenta === ferramentaId));
      setCarregando(false);
      return;
    }
    return onSnapshot(
      query(collection(db, COLECAO), where('ownerId', '==', uid)),
      snap => {
        const lista = snap.docs.map(d => ({ id: d.id, ...(d.data() as any) })) as DocumentoMetodo[];
        setDocs(lista.filter(d => !ferramentaId || d.ferramenta === ferramentaId));
        setCarregando(false);
      },
      () => {
        setDocs(lerLocal().filter(d => !ferramentaId || d.ferramenta === ferramentaId));
        setCarregando(false);
      },
    );
  }, [ferramentaId]);
  return { docs, carregando };
}

// ───────────────────────── gravação dos documentos ─────────────────────────

export async function salvarDocumento(d: DocumentoMetodo): Promise<DocumentoMetodo> {
  const uid = getWorkspaceUid();
  const agora = new Date().toISOString();
  const base = { ...d, atualizadoEm: agora, criadoEm: d.criadoEm || agora };
  if (!uid) {
    const lista = lerLocal();
    const id = d.id || `local_${Date.now()}`;
    const salvo = { ...base, id };
    gravarLocal([...lista.filter(x => x.id !== id), salvo]);
    return salvo;
  }
  const { id, ...dados } = base;
  const limpo = JSON.parse(JSON.stringify({ ...dados, ownerId: uid }));
  if (id && !id.startsWith('local_')) {
    await setDoc(doc(db, COLECAO, id), limpo);
    return { ...base, id, ownerId: uid };
  }
  const ref = await addDoc(collection(db, COLECAO), limpo);
  return { ...base, id: ref.id, ownerId: uid };
}

export async function excluirDocumento(id: string) {
  if (id.startsWith('local_') || !getWorkspaceUid()) {
    gravarLocal(lerLocal().filter(x => x.id !== id));
    return;
  }
  await deleteDoc(doc(db, COLECAO, id));
}

// ───────────────────────── valores automáticos ─────────────────────────

const ultimoDoc = (dados: DadosCliente, ferramenta: string, exceto?: string) =>
  dados.documentos
    .filter(d => d.ferramenta === ferramenta && d.id !== exceto)
    .sort((a, b) => (b.atualizadoEm || '').localeCompare(a.atualizadoEm || ''))[0];

function linhaDeTarefa(t: Tarefa): Record<string, string> {
  return {
    acao: t.acoes || t.solucaoSugerida || t.problema || '',
    problema: t.problema || '',
    area: t.area || '',
    responsavel: t.responsavel || '',
    inicio: dataBR(t.dataInicio),
    prazo: dataBR(t.dataVencimento || t.dataFim),
    status: t.status || 'Pendente',
    prioridade: t.prioridade || '',
  };
}

function progressoTexto(tarefas: Tarefa[]): string {
  if (!tarefas.length) return 'Nenhuma tarefa no Plano de Ação ainda.';
  const concl = tarefas.filter(t => t.status === 'Concluído').length;
  const andamento = tarefas.filter(t => t.status === 'Em Andamento').length;
  const hoje = hojeISO();
  const atrasadas = tarefas.filter(t => t.status !== 'Concluído' && dataISO(t.dataVencimento || t.dataFim) && dataISO(t.dataVencimento || t.dataFim) < hoje).length;
  const pct = Math.round((concl / tarefas.length) * 100);
  return `${pct}% concluído — ${concl} de ${tarefas.length} tarefas concluídas, ${andamento} em andamento${atrasadas ? `, ${atrasadas} atrasada(s)` : ''}.`;
}

/** Resumo automático do checklist de entrega. */
export function conferenciaAutomatica(dados: DadosCliente): { item: string; ok: boolean; detalhe: string }[] {
  const tem = (f: string) => dados.documentos.some(d => d.ferramenta === f);
  const concl = dados.tarefas.filter(t => t.status === 'Concluído').length;
  const realizadas = dados.agenda.filter(e => e.status === 'Realizado').length;
  const diag = dados.diagnosticos[0];
  return [
    { item: 'Diagnóstico registrado', ok: !!diag, detalhe: diag ? `Último em ${dataBR(diag.dataDiagnostico)}${diag.status ? ` (${diag.status})` : ''}` : 'Nenhum diagnóstico deste cliente' },
    { item: 'Plano de Ação com tarefas', ok: dados.tarefas.length > 0, detalhe: `${dados.tarefas.length} tarefa(s)` },
    { item: 'Tarefas concluídas', ok: dados.tarefas.length > 0 && concl === dados.tarefas.length, detalhe: progressoTexto(dados.tarefas) },
    { item: 'Encontros realizados na Agenda', ok: realizadas > 0, detalhe: `${realizadas} realizado(s) de ${dados.agenda.length} agendado(s)` },
    { item: 'Proposta registrada', ok: tem('proposta'), detalhe: tem('proposta') ? 'Sim' : 'Ainda não' },
    { item: 'Contrato registrado', ok: tem('contrato'), detalhe: tem('contrato') ? 'Sim' : 'Ainda não' },
    { item: 'Indicadores medidos', ok: tem('indicadores'), detalhe: tem('indicadores') ? 'Sim' : 'Ainda não' },
  ];
}

export interface Contexto {
  dados: DadosCliente;
  consultor: { nome: string; email: string };
  docAtualId?: string;
}

/** Valor automático para um campo, ou undefined quando a fonte não tem dado. */
export function resolverFonte(campo: Campo, ctx: Contexto): ValorCampo | undefined {
  const fonte = campo.fonte;
  if (!fonte) return undefined;
  const { dados, consultor } = ctx;
  const e: any = dados.empresa || {};
  const diag: any = dados.diagnosticos[0];
  const txt = (v: any) => (v === undefined || v === null || v === '' ? undefined : String(v));

  switch (fonte) {
    case 'hoje': return hojeISO();
    case 'empresa.nome': return txt(e.nomeFantasia || e.nome);
    case 'empresa.razaoSocial': return txt(e.razaoSocial || e.nome);
    case 'empresa.cnpj': return txt(e.cnpj || e.cpfRepresentante);
    case 'empresa.representante': return txt(e.representante);
    case 'empresa.email': return txt(e.email);
    case 'empresa.telefone': return txt(e.celular || e.telefoneFixo);
    case 'empresa.endereco': return txt(e.enderecoComercial);
    case 'empresa.segmento': return txt([e.tipoEmpresa, e.ramoAtividade || e.cnaePrincipalDescricao].filter(Boolean).join(' — '));
    case 'empresa.tempoMercado': return txt(e.mesAnoAbertura || dataBR(e.dataAberturaReceita));
    case 'consultor.nome': return txt(consultor.nome);
    case 'consultor.email': return txt(consultor.email);
    case 'diag.resumo': return txt(diag?.resumoExecutivoAI || diag?.justificativaMaturidadeAI);
    case 'diag.maturidade': return txt(diag?.nivelMaturidadeAI);
    case 'diag.areas': return txt((diag?.areasDiagnostico || []).join(', '));
    case 'tarefas.problemas': {
      const probs = Array.from(new Set(dados.tarefas.map(t => t.problema).filter(Boolean)));
      return probs.length ? probs.map(p => `• ${p}`).join('\n') : undefined;
    }
    case 'tarefas.pendentes': {
      const pend = dados.tarefas.filter(t => t.status !== 'Concluído');
      return pend.length ? pend.map(t => `• ${linhaDeTarefa(t).acao}${t.responsavel ? ` (${t.responsavel})` : ''} — ${t.status || 'Pendente'}`).join('\n') : undefined;
    }
    case 'tarefas.progresso': return progressoTexto(dados.tarefas);
    case 'tarefas.tabela': return dados.tarefas.length ? dados.tarefas.map(linhaDeTarefa) : undefined;
    case 'agenda.tabela':
      return dados.agenda.length
        ? dados.agenda.map(ev => ({ data: dataBR(ev.data), horario: `${ev.horaInicio || ''}–${ev.horaFim || ''}`, titulo: ev.titulo, status: ev.status || '' }))
        : undefined;
    case 'checklist.auto':
      return conferenciaAutomatica(dados).map(c => `${c.ok ? '✔' : '○'} ${c.item}: ${c.detalhe}`).join('\n');
  }

  if (fonte.startsWith('doc.')) {
    const [, ferramenta, campoId] = fonte.split('.');
    const origem = ultimoDoc(dados, ferramenta, ctx.docAtualId);
    const valor = origem?.dados?.[campoId];
    if (valor === undefined || valor === '' || (Array.isArray(valor) && !valor.length)) return undefined;
    // Lista de marcações (checks) virando linhas de tabela: uma linha por item marcado.
    if (campo.tipo === 'tabela' && Array.isArray(valor) && typeof valor[0] === 'string') {
      const primeira = campo.colunas?.[0]?.id || 'item';
      return (valor as string[]).map(v => ({ [primeira]: v }));
    }
    if (campo.tipo !== 'tabela' && Array.isArray(valor)) {
      return typeof valor[0] === 'string' ? (valor as string[]).join(', ') : undefined;
    }
    return valor;
  }
  return undefined;
}

export function vazio(v: ValorCampo | undefined): boolean {
  if (v === undefined || v === null) return true;
  if (typeof v === 'string') return v.trim() === '';
  if (Array.isArray(v)) {
    if (!v.length) return true;
    if (typeof v[0] === 'object') return (v as Record<string, string>[]).every(l => Object.values(l || {}).every(x => !String(x || '').trim()));
  }
  return false;
}

/** Dados iniciais de um documento novo: padrões da ferramenta + valores automáticos. */
export function dadosIniciais(f: Ferramenta, ctx: Contexto): Record<string, ValorCampo> {
  const out: Record<string, ValorCampo> = {};
  for (const s of f.secoes) for (const c of s.campos) {
    const auto = resolverFonte(c, ctx);
    if (auto !== undefined) out[c.id] = auto;
    else if (c.tipo === 'tabela') out[c.id] = (c.linhasPadrao || []).map(l => ({ ...l }));
    else if (c.tipo === 'checks') out[c.id] = [];
    else out[c.id] = '';
  }
  return out;
}

/** Campos de uma ferramenta que estão ligados a outra tabela. */
export const camposConectados = (f: Ferramenta) => f.secoes.flatMap(s => s.campos).filter(c => !!c.fonte);

/** Nome legível da origem de um campo automático. */
export function nomeDaFonte(fonte: string): string {
  if (fonte === 'hoje') return 'data de hoje';
  if (fonte.startsWith('empresa.')) return 'cadastro do cliente';
  if (fonte.startsWith('consultor.')) return 'seu perfil';
  if (fonte.startsWith('diag.')) return 'último diagnóstico';
  if (fonte.startsWith('tarefas.')) return 'Plano de Ação';
  if (fonte.startsWith('agenda.')) return 'Agenda';
  if (fonte.startsWith('checklist.')) return 'dados do projeto';
  if (fonte.startsWith('doc.')) {
    const f = FERRAMENTAS.find(x => x.id === fonte.split('.')[1]);
    return f ? f.titulo : 'outra ferramenta';
  }
  return 'dados do app';
}

// ───────────────────────── envio para outras tabelas ─────────────────────────

const normalizarPrioridade = (p?: string): 'Alta' | 'Média' | 'Baixa' => {
  const v = (p || '').toLowerCase();
  if (v.startsWith('alt')) return 'Alta';
  if (v.startsWith('baix')) return 'Baixa';
  return v ? 'Média' : 'Alta';
};

/** Converte dd/mm/aaaa ou aaaa-mm-dd em aaaa-mm-dd. */
function paraISO(v?: string): string {
  if (!v) return '';
  const s = v.trim();
  const br = s.match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  if (br) return `${br[3]}-${br[2]}-${br[1]}`;
  return /^\d{4}-\d{2}-\d{2}/.test(s) ? s.slice(0, 10) : '';
}

/**
 * Cria no Plano de Ação (tarefas_plano) uma tarefa para cada linha preenchida da tabela.
 * Linhas cuja ação já existe no Plano deste cliente não são duplicadas.
 */
export async function enviarParaPlano(f: Ferramenta, documento: DocumentoMetodo, dados: DadosCliente): Promise<{ criadas: number; ignoradas: number }> {
  const cfg = f.tabelaParaPlano;
  const uid = getWorkspaceUid();
  if (!cfg) return { criadas: 0, ignoradas: 0 };
  if (!uid) throw new Error('Entre com sua conta (modo nuvem) para enviar tarefas ao Plano de Ação.');
  const linhas = (documento.dados[cfg.campoId] as Record<string, string>[] | undefined) || [];
  const existentes = new Set(dados.tarefas.map(t => (t.acoes || t.problema || '').trim().toLowerCase()));
  const diagnosticoId = dados.diagnosticos[0]?.id || '';
  let criadas = 0;
  let ignoradas = 0;
  for (const l of linhas) {
    const acao = (l[cfg.colunaAcao] || '').trim();
    if (!acao) continue;
    if (existentes.has(acao.toLowerCase())) { ignoradas++; continue; }
    const prazo = paraISO(cfg.colunaPrazo ? l[cfg.colunaPrazo] : '');
    await addDoc(collection(db, 'tarefas_plano'), {
      ownerId: uid,
      empresaId: documento.empresaId,
      diagnosticoId,
      idProblema: `metodo_${f.id}_${documento.id}`,
      problema: acao,
      solucaoSugerida: l.porque || l.objetivo || acao,
      acoes: acao,
      area: (cfg.colunaArea ? l[cfg.colunaArea] : '') || 'Geral',
      status: 'Pendente',
      prioridade: normalizarPrioridade(cfg.colunaPrioridade ? l[cfg.colunaPrioridade] : ''),
      dataInicio: hojeISO(),
      ...(prazo ? { dataFim: prazo, dataVencimento: prazo } : {}),
      responsavel: (cfg.colunaResponsavel ? l[cfg.colunaResponsavel] : '') || 'Consultor',
      comentarios: `Criada a partir de "${cfg.origem}" (${documento.titulo}).`,
      origemMetodo: { ferramenta: f.id, documentoId: documento.id },
    });
    existentes.add(acao.toLowerCase());
    criadas++;
  }
  return { criadas, ignoradas };
}

/** Agenda a reunião do documento na Agenda, conferindo domingo e choque de horário. */
export async function agendarNaAgenda(f: Ferramenta, documento: DocumentoMetodo, dados: DadosCliente): Promise<string> {
  const cfg = f.agendamento;
  const uid = getWorkspaceUid();
  if (!cfg) throw new Error('Esta ferramenta não agenda reuniões.');
  if (!uid) throw new Error('Entre com sua conta (modo nuvem) para usar a Agenda.');
  const data = String(documento.dados[cfg.data] || '');
  const horaInicio = String(documento.dados[cfg.horaInicio] || '');
  const horaFim = String(documento.dados[cfg.horaFim] || '');
  const jaAgendado = documento.sincronizacoes?.agendaEventoId;
  const outros = dados.agendaGeral
    .filter(ev => ev.id !== jaAgendado && ev.status !== 'Cancelado')
    .map(ev => ({ ...ev, cliente: ev.titulo }));
  const erros = validarAgendamento(
    { data, horaInicio, horaFim, empresaId: documento.empresaId, cliente: documento.empresaNome },
    outros,
  );
  if (erros.length) throw new Error(erros.join('\n'));
  const payload = {
    titulo: `${cfg.titulo} — ${documento.empresaNome}`,
    data, horaInicio, horaFim,
    empresaId: documento.empresaId,
    diagnosticoId: dados.diagnosticos[0]?.id || null,
    tipo: cfg.tipo,
    descricao: `Agendado pela ferramenta "${f.titulo}" (${documento.titulo}).`,
    status: 'Agendado',
    ownerId: uid,
  };
  if (jaAgendado) {
    await setDoc(doc(db, 'agenda_eventos', jaAgendado), payload, { merge: true });
    return jaAgendado;
  }
  const ref = await addDoc(collection(db, 'agenda_eventos'), payload);
  return ref.id;
}

/** Usado pelo checklist geral: quantos documentos de cada ferramenta o cliente tem. */
export async function contarDocumentos(empresaId: string): Promise<Record<string, number>> {
  const uid = getWorkspaceUid();
  const lista = uid
    ? (await getDocs(query(collection(db, COLECAO), where('ownerId', '==', uid), where('empresaId', '==', empresaId)))).docs.map(d => d.data() as any)
    : lerLocal().filter(d => d.empresaId === empresaId);
  return lista.reduce((acc: Record<string, number>, d: any) => { acc[d.ferramenta] = (acc[d.ferramenta] || 0) + 1; return acc; }, {});
}
