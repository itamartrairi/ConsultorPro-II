import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  ArrowLeft, Plus, Save, Printer, RefreshCw, Trash2, Copy, Send, CalendarPlus, Link2,
  Building2, FileSpreadsheet, Layout, CalendarDays, Layers, CheckCircle2, Circle, X,
} from 'lucide-react';
import type { Diagnostico, Empresa } from '../../types/domain';
import { Ilustracao, corDoTema } from '../../components/hub/Ilustracao';
import { FERRAMENTAS, ferramentaPorId } from './ferramentas';
import type { Campo, DocumentoMetodo, Ferramenta, ValorCampo } from './tipos';
import {
  useDadosCliente, useDocumentosMetodo, salvarDocumento, excluirDocumento, dadosIniciais,
  resolverFonte, vazio, nomeDaFonte, enviarParaPlano, agendarNaAgenda, dataBR, conferenciaAutomatica,
  type Contexto,
} from './dadosConectados';
import { imprimirDocumento } from './imprimir';
import { FiltroEmpresas, FILTRO_VAZIO, empresaPassaFiltro, type FiltroEmpresasValor } from '../../components/hub/FiltroEmpresas';

interface Props {
  ferramentaId: string;
  empresas: Empresa[];
  diagnosticos: Diagnostico[];
  user: any;
  onVoltar: () => void;
  onAbrirPlano?: () => void;
  onAbrirAgenda?: () => void;
  onAbrirFerramenta?: (id: string, empresaId?: string) => void;
  /** Cliente já escolhido ao chegar de outra ferramenta. */
  empresaInicialId?: string;
  /** Filtro de Tipo/Nome da Empresa, guardado no App para valer em todas as ferramentas. */
  filtro?: FiltroEmpresasValor;
  onFiltro?: (f: FiltroEmpresasValor) => void;
  tiposEmpresa?: string[];
}

const inputCls = 'w-full rounded-xl border border-slate-200 bg-white px-3 py-2 text-sm text-slate-700 focus:outline-none focus:ring-2 focus:ring-emerald-200 focus:border-emerald-400';

function CampoEditor({ campo, valor, onChange }: { campo: Campo; valor: ValorCampo | undefined; onChange: (v: ValorCampo) => void }) {
  switch (campo.tipo) {
    case 'textarea':
      return <textarea className={inputCls + ' min-h-[84px]'} value={(valor as string) || ''} placeholder={campo.placeholder} onChange={e => onChange(e.target.value)} />;
    case 'data':
      return <input type="date" className={inputCls} value={(valor as string) || ''} onChange={e => onChange(e.target.value)} />;
    case 'hora':
      return <input type="time" className={inputCls} value={(valor as string) || ''} onChange={e => onChange(e.target.value)} />;
    case 'numero':
      return <input type="number" className={inputCls} value={(valor as string) || ''} placeholder={campo.placeholder} onChange={e => onChange(e.target.value)} />;
    case 'moeda':
      return (
        <div className="relative">
          <span className="absolute left-3 top-1/2 -translate-y-1/2 text-xs font-bold text-slate-400">R$</span>
          <input className={inputCls + ' pl-9'} inputMode="decimal" value={(valor as string) || ''} placeholder="0,00" onChange={e => onChange(e.target.value)} />
        </div>
      );
    case 'select':
      return (
        <select className={inputCls} value={(valor as string) || ''} onChange={e => onChange(e.target.value)}>
          <option value="">Selecione…</option>
          {(campo.opcoes || []).map(o => <option key={o} value={o}>{o}</option>)}
        </select>
      );
    case 'checks': {
      const marcados = (valor as string[]) || [];
      return (
        <div className="flex flex-wrap gap-2">
          {(campo.opcoes || []).map(o => {
            const on = marcados.includes(o);
            return (
              <button key={o} type="button"
                onClick={() => onChange(on ? marcados.filter(x => x !== o) : [...marcados, o])}
                className={`flex items-center gap-1.5 px-3 py-1.5 rounded-full text-xs font-semibold border transition-all ${on ? 'bg-emerald-600 text-white border-emerald-600' : 'bg-white text-slate-500 border-slate-200 hover:border-emerald-300'}`}>
                {on ? <CheckCircle2 size={13} /> : <Circle size={13} />} {o}
              </button>
            );
          })}
        </div>
      );
    }
    case 'tabela': {
      const linhas = (valor as Record<string, string>[]) || [];
      const cols = campo.colunas || [];
      const set = (i: number, col: string, v: string) => onChange(linhas.map((l, j) => (j === i ? { ...l, [col]: v } : l)));
      return (
        <div className="overflow-x-auto rounded-xl border border-slate-200">
          <table className="w-full text-sm min-w-[560px]">
            <thead className="bg-slate-50">
              <tr>
                {cols.map(c => <th key={c.id} style={{ width: c.largura }} className="text-left px-2 py-2 text-[11px] font-black uppercase tracking-wide text-slate-500">{c.label}</th>)}
                <th className="w-8" />
              </tr>
            </thead>
            <tbody>
              {linhas.map((l, i) => (
                <tr key={i} className="border-t border-slate-100 align-top">
                  {cols.map(c => (
                    <td key={c.id} className="p-1">
                      {c.tipo === 'select' ? (
                        <select className="w-full rounded-lg border border-transparent hover:border-slate-200 bg-transparent px-2 py-1.5 text-sm" value={l[c.id] || ''} onChange={e => set(i, c.id, e.target.value)}>
                          <option value="">—</option>
                          {(c.opcoes || []).map(o => <option key={o}>{o}</option>)}
                        </select>
                      ) : c.tipo === 'data' ? (
                        <input type="date" className="w-full rounded-lg border border-transparent hover:border-slate-200 bg-transparent px-2 py-1.5 text-sm" value={l[c.id] || ''} onChange={e => set(i, c.id, e.target.value)} />
                      ) : (
                        <textarea rows={1} className="w-full resize-y rounded-lg border border-transparent hover:border-slate-200 focus:border-emerald-300 bg-transparent px-2 py-1.5 text-sm focus:outline-none" value={l[c.id] || ''} onChange={e => set(i, c.id, e.target.value)} />
                      )}
                    </td>
                  ))}
                  <td className="p-1">
                    <button type="button" title="Remover linha" onClick={() => onChange(linhas.filter((_, j) => j !== i))} className="p-1.5 rounded-lg text-slate-300 hover:text-rose-500 hover:bg-rose-50"><X size={14} /></button>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
          <button type="button" onClick={() => onChange([...linhas, Object.fromEntries(cols.map(c => [c.id, '']))])}
            className="w-full flex items-center justify-center gap-1.5 py-2 text-xs font-bold text-emerald-600 hover:bg-emerald-50 border-t border-slate-100">
            <Plus size={14} /> Adicionar linha
          </button>
        </div>
      );
    }
    default:
      return <input className={inputCls} value={(valor as string) || ''} placeholder={campo.placeholder} onChange={e => onChange(e.target.value)} />;
  }
}

export default function FerramentaMetodoView({ ferramentaId, empresas, diagnosticos, user, onVoltar, onAbrirPlano, onAbrirAgenda, onAbrirFerramenta, empresaInicialId, filtro: filtroExterno, onFiltro, tiposEmpresa }: Props) {
  const ferramenta = ferramentaPorId(ferramentaId) as Ferramenta;
  const cor = corDoTema(ferramenta.tema);
  const { docs, carregando } = useDocumentosMetodo(ferramentaId);
  const [atual, setAtual] = useState<DocumentoMetodo | null>(null);
  const [empresaId, setEmpresaId] = useState<string>('');
  // Cliente fixado ao chegar de outra ferramenta (aparece como etiqueta removível).
  const [filtroEmpresa, setFiltroEmpresa] = useState('');
  const [filtroLocal, setFiltroLocal] = useState<FiltroEmpresasValor>(FILTRO_VAZIO);
  const filtro = filtroExterno || filtroLocal;
  const setFiltro = onFiltro || setFiltroLocal;
  const [salvando, setSalvando] = useState(false);
  const [aviso, setAviso] = useState<{ tipo: 'ok' | 'erro'; texto: string } | null>(null);
  const preenchidos = useRef<Set<string>>(new Set());

  const dados = useDadosCliente(empresaId || null, empresas, diagnosticos);
  const consultor = { nome: user?.displayName || '', email: user?.email || '' };
  const ctx: Contexto = { dados, consultor, docAtualId: atual?.id };
  const empresasOrdenadas = useMemo(() => [...empresas].sort((a, b) => (a.nome || '').localeCompare(b.nome || '')), [empresas]);
  const nomeEmpresa = (id: string) => { const e = empresas.find(x => x.id === id); return e ? (e.nomeFantasia || e.nome) : ''; };

  useEffect(() => { setAtual(null); setEmpresaId(''); setFiltroEmpresa(empresaInicialId || ''); }, [ferramentaId, empresaInicialId]);

  // Quando os dados ligados chegam (Plano, Agenda, outras ferramentas), completa os campos
  // automáticos que ainda estão vazios — uma vez por campo, para não desfazer o que o consultor apagou.
  useEffect(() => {
    if (!atual || !empresaId) return;
    let mudou = false;
    const novo = { ...atual.dados };
    for (const s of ferramenta.secoes) for (const c of s.campos) {
      if (!c.fonte || preenchidos.current.has(c.id) || !vazio(novo[c.id])) continue;
      const v = resolverFonte(c, ctx);
      if (v !== undefined && !vazio(v)) { novo[c.id] = v; mudou = true; preenchidos.current.add(c.id); }
    }
    if (mudou) setAtual({ ...atual, dados: novo });
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [dados.tarefas, dados.documentos, dados.agenda, dados.empresa, dados.diagnosticos.length, empresaId]);

  const mostrar = (tipo: 'ok' | 'erro', texto: string) => { setAviso({ tipo, texto }); window.setTimeout(() => setAviso(null), 6000); };

  const novoDocumento = (empId = '') => {
    preenchidos.current = new Set();
    setEmpresaId(empId);
    const base: DocumentoMetodo = {
      id: '', ferramenta: ferramenta.id, empresaId: empId, empresaNome: nomeEmpresa(empId),
      titulo: `${ferramenta.titulo}${empId ? ` — ${nomeEmpresa(empId)}` : ''}`,
      dados: dadosIniciais(ferramenta, { ...ctx, dados: { ...dados, empresa: empresas.find(e => e.id === empId) } }),
      status: 'Rascunho', criadoEm: '', atualizadoEm: '',
    };
    setAtual(base);
  };

  const abrir = (d: DocumentoMetodo) => {
    preenchidos.current = new Set(Object.keys(d.dados || {}));
    setEmpresaId(d.empresaId);
    setAtual({ ...d, dados: { ...dadosIniciais(ferramenta, ctx), ...d.dados } });
  };

  const trocarEmpresa = (id: string) => {
    if (!atual) return;
    preenchidos.current = new Set();
    setEmpresaId(id);
    const e = empresas.find(x => x.id === id);
    const limpo: Record<string, ValorCampo> = { ...atual.dados };
    // Ao trocar de cliente, os campos ligados ao cadastro/diagnóstico/plano do cliente anterior são refeitos.
    for (const s of ferramenta.secoes) for (const c of s.campos) if (c.fonte && c.fonte !== 'hoje' && !c.fonte.startsWith('consultor.')) {
      limpo[c.id] = c.tipo === 'tabela' ? [] : c.tipo === 'checks' ? [] : '';
      const v = resolverFonte(c, { ...ctx, dados: { ...dados, empresa: e, tarefas: [], documentos: [], agenda: [], diagnosticos: diagnosticos.filter(d => d.empresaId === id) } });
      if (v !== undefined) { limpo[c.id] = v; preenchidos.current.add(c.id); }
      else if (c.tipo === 'tabela' && c.linhasPadrao) limpo[c.id] = c.linhasPadrao.map(l => ({ ...l }));
    }
    setAtual({ ...atual, empresaId: id, empresaNome: e ? (e.nomeFantasia || e.nome) : '', titulo: `${ferramenta.titulo}${e ? ` — ${e.nomeFantasia || e.nome}` : ''}`, dados: limpo });
  };

  const setCampo = (id: string, v: ValorCampo) => atual && setAtual({ ...atual, dados: { ...atual.dados, [id]: v } });

  const sincronizarTudo = () => {
    if (!atual) return;
    const novo = { ...atual.dados };
    let n = 0;
    for (const s of ferramenta.secoes) for (const c of s.campos) {
      const v = resolverFonte(c, ctx);
      if (v !== undefined && JSON.stringify(v) !== JSON.stringify(novo[c.id])) { novo[c.id] = v; n++; }
    }
    setAtual({ ...atual, dados: novo });
    mostrar('ok', n ? `${n} campo(s) atualizado(s) com os dados mais recentes.` : 'Tudo já está atualizado.');
  };

  const salvar = async (extra?: Partial<DocumentoMetodo>): Promise<DocumentoMetodo | null> => {
    if (!atual) return null;
    if (!empresaId) { mostrar('erro', 'Escolha o cliente antes de salvar.'); return null; }
    setSalvando(true);
    try {
      const salvo = await salvarDocumento({ ...atual, ...extra, empresaId, empresaNome: nomeEmpresa(empresaId) });
      setAtual(salvo);
      mostrar('ok', 'Salvo.');
      return salvo;
    } catch (e: any) {
      mostrar('erro', `Não foi possível salvar: ${e?.message || e}`);
      return null;
    } finally {
      setSalvando(false);
    }
  };

  const enviarPlano = async () => {
    const salvo = await salvar();
    if (!salvo) return;
    try {
      const r = await enviarParaPlano(ferramenta, salvo, dados);
      await salvarDocumento({ ...salvo, sincronizacoes: { ...salvo.sincronizacoes, tarefasCriadas: (salvo.sincronizacoes?.tarefasCriadas || 0) + r.criadas, tarefasEm: new Date().toISOString() } });
      mostrar('ok', r.criadas
        ? `${r.criadas} tarefa(s) criada(s) no Plano de Ação${r.ignoradas ? ` (${r.ignoradas} já existia(m))` : ''}.`
        : r.ignoradas ? 'Essas ações já estão no Plano de Ação.' : 'Preencha a coluna de ação antes de enviar.');
    } catch (e: any) { mostrar('erro', e?.message || String(e)); }
  };

  const agendar = async () => {
    const salvo = await salvar();
    if (!salvo) return;
    try {
      const id = await agendarNaAgenda(ferramenta, salvo, dados);
      const final = await salvarDocumento({ ...salvo, sincronizacoes: { ...salvo.sincronizacoes, agendaEventoId: id, agendaEm: new Date().toISOString() } });
      setAtual(final);
      mostrar('ok', 'Compromisso salvo na Agenda.');
    } catch (e: any) { mostrar('erro', e?.message || String(e)); }
  };

  const duplicar = (d: DocumentoMetodo) => {
    preenchidos.current = new Set(Object.keys(d.dados || {}));
    setEmpresaId(d.empresaId);
    setAtual({ ...d, id: '', titulo: `${d.titulo} (cópia)`, criadoEm: '', atualizadoEm: '', sincronizacoes: {} });
  };

  const remover = async (d: DocumentoMetodo) => {
    if (!window.confirm(`Excluir "${d.titulo}"? Tarefas e compromissos já criados a partir dele continuam no Plano e na Agenda.`)) return;
    try { await excluirDocumento(d.id); if (atual?.id === d.id) setAtual(null); } catch (e: any) { mostrar('erro', e?.message || String(e)); }
  };

  const Aviso = aviso && (
    <div className={`fixed bottom-6 right-6 z-[80] max-w-sm whitespace-pre-line rounded-2xl px-4 py-3 text-sm font-semibold shadow-xl ${aviso.tipo === 'ok' ? 'bg-emerald-600 text-white' : 'bg-rose-600 text-white'}`}>
      {aviso.texto}
    </div>
  );

  // ───────────────────────── LISTA ─────────────────────────
  if (!atual) {
    const empresasFiltradas = empresasOrdenadas.filter(e => empresaPassaFiltro(e, filtro));
    const clienteDoNovo = filtroEmpresa || (empresasFiltradas.length === 1 && (filtro.tipo || filtro.busca) ? empresasFiltradas[0].id : '');
    const lista = docs
      .filter(d => !filtroEmpresa || d.empresaId === filtroEmpresa)
      .filter(d => empresaPassaFiltro(empresas.find(e => e.id === d.empresaId), filtro, d.empresaNome))
      .sort((a, b) => (b.atualizadoEm || '').localeCompare(a.atualizadoEm || ''));
    return (
      <div className="space-y-6 pb-16">
        {Aviso}
        <button onClick={onVoltar} className="flex items-center gap-2 text-sm font-bold text-slate-500 hover:text-emerald-600"><ArrowLeft size={16} /> Voltar</button>
        <div className="rounded-3xl overflow-hidden bg-white border border-slate-100 shadow-sm">
          <Ilustracao cena={ferramenta.cena} tema={ferramenta.tema} icone={ferramenta.icone} altura={150} />
          <div className="p-6 flex flex-col md:flex-row md:items-end gap-4 justify-between">
            <div>
              <h2 className="text-2xl font-black text-slate-800 tracking-tight">{ferramenta.titulo}</h2>
              <p className="text-slate-500 text-sm mt-1 max-w-2xl">{ferramenta.resumo}</p>
              <p className="text-xs text-slate-400 mt-2 flex items-center gap-1.5"><Link2 size={12} /> Ligada a: {Array.from(new Set(ferramenta.secoes.flatMap(s => s.campos).filter(c => c.fonte).map(c => nomeDaFonte(c.fonte!)))).join(', ') || 'cadastro do cliente'}{ferramenta.tabelaParaPlano ? ', envia tarefas ao Plano de Ação' : ''}{ferramenta.agendamento ? ', agenda reuniões' : ''}.</p>
            </div>
            <div className="flex gap-2">
              <button onClick={() => novoDocumento(clienteDoNovo)} className="flex items-center gap-2 px-4 py-2 rounded-xl text-white font-bold text-sm shadow-md whitespace-nowrap" style={{ background: cor.forte }}>
                <Plus size={16} /> Novo
              </button>
            </div>
          </div>
        </div>

        <FiltroEmpresas valor={filtro} onChange={setFiltro} empresas={empresas} tipos={tiposEmpresa}
          resumo={`${lista.length} documento(s) · ${empresasFiltradas.length} cliente(s)`} />
        {filtroEmpresa && (
          <div className="flex items-center gap-2 text-xs">
            <span className="font-bold text-slate-500">Cliente:</span>
            <span className="flex items-center gap-1.5 px-3 py-1 rounded-full bg-emerald-50 text-emerald-700 font-bold">
              {nomeEmpresa(filtroEmpresa)}
              <button type="button" title="Mostrar todos os clientes" onClick={() => setFiltroEmpresa('')} className="hover:text-rose-600"><X size={12} /></button>
            </span>
          </div>
        )}

        {carregando ? (
          <p className="text-sm text-slate-400 text-center py-10">Carregando…</p>
        ) : lista.length === 0 ? (
          <div className="text-center py-14 bg-white rounded-3xl border border-dashed border-slate-200">
            <p className="text-slate-500 font-semibold">{filtroEmpresa ? 'Nenhum documento deste cliente ainda.' : (filtro.tipo || filtro.busca) ? 'Nenhum documento encontrado com esses filtros.' : 'Nenhum documento ainda.'}</p>
            <button onClick={() => novoDocumento(clienteDoNovo)} className="mt-3 text-sm font-bold" style={{ color: cor.forte }}>Criar o primeiro</button>
          </div>
        ) : (
          <div className="grid sm:grid-cols-2 xl:grid-cols-3 gap-4">
            {lista.map(d => (
              <div key={d.id} className="bg-white rounded-2xl border border-slate-100 p-5 hover:shadow-lg transition-all cursor-pointer group" onClick={() => abrir(d)}>
                <div className="flex items-start justify-between gap-3">
                  <div className="min-w-0">
                    <p className="font-black text-slate-800 truncate">{d.empresaNome || 'Sem cliente'}</p>
                    <p className="text-xs text-slate-400 mt-0.5">Atualizado em {dataBR(d.atualizadoEm)}</p>
                  </div>
                  <span className={`text-[10px] font-black uppercase px-2 py-1 rounded-full ${d.status === 'Concluído' ? 'bg-emerald-50 text-emerald-600' : 'bg-amber-50 text-amber-600'}`}>{d.status || 'Rascunho'}</span>
                </div>
                {(d.sincronizacoes?.tarefasCriadas || d.sincronizacoes?.agendaEventoId) && (
                  <p className="text-[11px] text-slate-500 mt-3 flex items-center gap-1.5"><Link2 size={11} />
                    {d.sincronizacoes?.tarefasCriadas ? `${d.sincronizacoes.tarefasCriadas} tarefa(s) no Plano` : ''}
                    {d.sincronizacoes?.tarefasCriadas && d.sincronizacoes?.agendaEventoId ? ' · ' : ''}
                    {d.sincronizacoes?.agendaEventoId ? 'reunião na Agenda' : ''}
                  </p>
                )}
                <div className="flex gap-1 mt-4 opacity-70 group-hover:opacity-100" onClick={e => e.stopPropagation()}>
                  <button title="Imprimir / PDF" onClick={() => imprimirDocumento(ferramenta, d)} className="p-2 rounded-lg hover:bg-slate-100 text-slate-500"><Printer size={15} /></button>
                  <button title="Duplicar" onClick={() => duplicar(d)} className="p-2 rounded-lg hover:bg-slate-100 text-slate-500"><Copy size={15} /></button>
                  <button title="Excluir" onClick={() => remover(d)} className="p-2 rounded-lg hover:bg-rose-50 text-rose-400"><Trash2 size={15} /></button>
                </div>
              </div>
            ))}
          </div>
        )}
      </div>
    );
  }

  // ───────────────────────── EDITOR ─────────────────────────
  const outrasFerramentas = FERRAMENTAS.filter(f => f.id !== ferramenta.id);
  const docsDoCliente = (fid: string) => dados.documentos.filter(d => d.ferramenta === fid);
  const ultimoDiag = dados.diagnosticos[0];
  const concl = dados.tarefas.filter(t => t.status === 'Concluído').length;
  const proximo = dados.agenda.find(e => e.data >= new Date().toISOString().slice(0, 10) && e.status !== 'Cancelado');

  return (
    <div className="space-y-5 pb-20">
      {Aviso}
      {/* Barra de ações */}
      <div className="sticky top-0 z-20 -mx-2 px-2 py-3 bg-slate-50/95 backdrop-blur flex flex-wrap items-center gap-2">
        <button onClick={() => setAtual(null)} className="flex items-center gap-2 text-sm font-bold text-slate-500 hover:text-emerald-600 mr-2"><ArrowLeft size={16} /> Voltar</button>
        <select className={inputCls.replace('w-full', 'w-60')} value={empresaId} onChange={e => trocarEmpresa(e.target.value)}>
          <option value="">Escolha o cliente…</option>
          {empresasOrdenadas.filter(e => e.id === empresaId || empresaPassaFiltro(e, { tipo: filtro.tipo, busca: '' })).map(e => <option key={e.id} value={e.id}>{e.nomeFantasia || e.nome}</option>)}
        </select>
        <select className={inputCls.replace('w-full', 'w-36')} value={atual.status || 'Rascunho'} onChange={e => setAtual({ ...atual, status: e.target.value as any })}>
          <option>Rascunho</option><option>Concluído</option>
        </select>
        <div className="flex-1" />
        <button onClick={sincronizarTudo} disabled={!empresaId} className="flex items-center gap-1.5 px-3 py-2 rounded-xl border border-slate-200 bg-white text-sm font-bold text-slate-600 hover:border-emerald-300 disabled:opacity-40"><RefreshCw size={15} /> Sincronizar dados</button>
        {ferramenta.tabelaParaPlano && (
          <button onClick={enviarPlano} disabled={!empresaId || salvando} className="flex items-center gap-1.5 px-3 py-2 rounded-xl border border-emerald-200 bg-emerald-50 text-sm font-bold text-emerald-700 hover:bg-emerald-100 disabled:opacity-40"><Send size={15} /> Enviar ao Plano de Ação</button>
        )}
        {ferramenta.agendamento && (
          <button onClick={agendar} disabled={!empresaId || salvando} className="flex items-center gap-1.5 px-3 py-2 rounded-xl border border-sky-200 bg-sky-50 text-sm font-bold text-sky-700 hover:bg-sky-100 disabled:opacity-40"><CalendarPlus size={15} /> {atual.sincronizacoes?.agendaEventoId ? 'Atualizar na Agenda' : 'Agendar na Agenda'}</button>
        )}
        <button onClick={() => imprimirDocumento(ferramenta, { ...atual, empresaNome: nomeEmpresa(empresaId) })} className="flex items-center gap-1.5 px-3 py-2 rounded-xl border border-slate-200 bg-white text-sm font-bold text-slate-600 hover:border-slate-300"><Printer size={15} /> Imprimir / PDF</button>
        <button onClick={() => salvar()} disabled={salvando} className="flex items-center gap-1.5 px-4 py-2 rounded-xl text-white text-sm font-bold shadow-md disabled:opacity-60" style={{ background: cor.forte }}><Save size={15} /> {salvando ? 'Salvando…' : 'Salvar'}</button>
      </div>

      {!empresaId ? (
        <div className="text-center py-16 bg-white rounded-3xl border border-dashed border-slate-200">
          <Building2 className="mx-auto text-slate-300" size={40} />
          <p className="text-slate-600 font-bold mt-3">Escolha o cliente no topo.</p>
          <p className="text-slate-400 text-sm">Os dados do cadastro, diagnóstico, Plano de Ação e Agenda dele serão puxados automaticamente.</p>
        </div>
      ) : (
        <>
          {/* Painel de dados conectados */}
          <div className="grid grid-cols-2 lg:grid-cols-5 gap-3">
            {[
              { icone: Building2, titulo: 'Cadastro', valor: dados.empresa?.nomeFantasia || dados.empresa?.nome || '—', sub: dados.empresa?.cnpj || dados.empresa?.tipoEmpresa || '' },
              { icone: FileSpreadsheet, titulo: 'Diagnósticos', valor: String(dados.diagnosticos.length), sub: ultimoDiag ? `Último: ${dataBR(ultimoDiag.dataDiagnostico)}` : 'Nenhum ainda' },
              { icone: Layout, titulo: 'Plano de Ação', valor: `${concl}/${dados.tarefas.length}`, sub: 'tarefas concluídas', acao: onAbrirPlano },
              { icone: CalendarDays, titulo: 'Agenda', valor: String(dados.agenda.length), sub: proximo ? `Próximo: ${dataBR(proximo.data)} ${proximo.horaInicio}` : 'Sem encontro futuro', acao: onAbrirAgenda },
              { icone: Layers, titulo: 'Ferramentas', valor: String(dados.documentos.length), sub: 'documentos do método' },
            ].map(c => (
              <button key={c.titulo} type="button" onClick={c.acao} disabled={!c.acao}
                className="text-left bg-white rounded-2xl border border-slate-100 p-4 enabled:hover:border-emerald-200 enabled:hover:shadow-md transition-all">
                <div className="flex items-center gap-2 text-[11px] font-black uppercase tracking-wide text-slate-400"><c.icone size={14} /> {c.titulo}</div>
                <div className="text-lg font-black text-slate-800 mt-1 truncate">{c.valor}</div>
                <div className="text-xs text-slate-400 truncate">{c.sub}</div>
              </button>
            ))}
          </div>

          {/* Atalhos para as outras ferramentas deste cliente */}
          <div className="flex flex-wrap gap-2">
            {outrasFerramentas.map(f => {
              const n = docsDoCliente(f.id).length;
              return (
                <button key={f.id} type="button" onClick={() => onAbrirFerramenta?.(f.id, empresaId)}
                  className={`flex items-center gap-1.5 px-3 py-1.5 rounded-full text-xs font-bold border ${n ? 'bg-white border-emerald-200 text-emerald-700' : 'bg-white border-slate-200 text-slate-400'}`}>
                  <f.icone size={13} /> {f.titulo}{n ? ` · ${n}` : ''}
                </button>
              );
            })}
          </div>

          {ferramenta.id === 'checklist' && (
            <div className="bg-white rounded-3xl border border-slate-100 p-6">
              <h3 className="font-black text-slate-800 mb-3">Situação do projeto (automático)</h3>
              <div className="grid md:grid-cols-2 gap-2">
                {conferenciaAutomatica(dados).map(c => (
                  <div key={c.item} className={`flex items-start gap-2 rounded-xl p-3 ${c.ok ? 'bg-emerald-50' : 'bg-slate-50'}`}>
                    {c.ok ? <CheckCircle2 size={18} className="text-emerald-600 shrink-0" /> : <Circle size={18} className="text-slate-300 shrink-0" />}
                    <div><p className="text-sm font-bold text-slate-700">{c.item}</p><p className="text-xs text-slate-500">{c.detalhe}</p></div>
                  </div>
                ))}
              </div>
            </div>
          )}

          {ferramenta.secoes.map(secao => (
            <div key={secao.id} className="bg-white rounded-3xl border border-slate-100 p-6">
              <h3 className="font-black text-slate-800 text-lg">{secao.titulo}</h3>
              {secao.ajuda && <p className="text-xs text-slate-400 mt-0.5">{secao.ajuda}</p>}
              <div className="grid md:grid-cols-2 gap-4 mt-4">
                {secao.campos.map(c => (
                  <div key={c.id} className={c.largo || c.tipo === 'tabela' || c.tipo === 'checks' ? 'md:col-span-2' : ''}>
                    <div className="flex items-center justify-between gap-2 mb-1.5">
                      <label className="text-xs font-bold text-slate-600">{c.label}</label>
                      {c.fonte && (
                        <button type="button" title="Puxar de novo o valor mais recente"
                          onClick={() => { const v = resolverFonte(c, ctx); if (v !== undefined) setCampo(c.id, v); else mostrar('erro', `Ainda não há dado em "${nomeDaFonte(c.fonte!)}" para este campo.`); }}
                          className="flex items-center gap-1 text-[10px] font-bold px-2 py-0.5 rounded-full border"
                          style={{ color: cor.texto, borderColor: cor.suave, background: cor.de }}>
                          <Link2 size={10} /> {nomeDaFonte(c.fonte)} <RefreshCw size={10} />
                        </button>
                      )}
                    </div>
                    <CampoEditor campo={c} valor={atual.dados[c.id]} onChange={v => setCampo(c.id, v)} />
                  </div>
                ))}
              </div>
            </div>
          ))}
        </>
      )}
    </div>
  );
}
