import React, { useMemo, useState } from 'react';
import * as XLSX from 'xlsx';
import { AlertCircle, CheckCircle2, FileSpreadsheet, Upload, X } from 'lucide-react';
import { addDoc, collection } from '../lib/firestoreOwned';
import { db } from '../firebase';
import { Button } from './Button';
import {
  lerLinhasDeAtendimento,
  casarCliente,
  tipoDoAtendimento,
  type LinhaAtendimento,
  type EmpresaParaCasar
} from '../lib/domain/importarAtendimentos';
import { validarListaDeAtendimentos, formatarDataBR, type Agendamento } from '../lib/domain/agendaRegras';

interface DiagnosticoMin {
  id: string;
  empresaId: string;
  dataDiagnostico?: any;
}

interface EventoExistente extends Agendamento {
  id: string;
  empresaId?: string | null;
}

interface Props {
  empresas: EmpresaParaCasar[];
  diagnosticos: DiagnosticoMin[];
  eventosExistentes: EventoExistente[];
  user: any;
  onClose: () => void;
}

type Situacao = 'ok' | 'ja_existe' | 'sem_cliente' | 'domingo' | 'conflito' | 'horario';

const ROTULO: Record<Situacao, string> = {
  ok: 'Pronto para importar',
  ja_existe: 'Já está na agenda',
  sem_cliente: 'Escolha o cliente',
  domingo: 'Domingo',
  conflito: 'Choque de horário',
  horario: 'Horário inválido'
};

/**
 * Importa a planilha de atendimentos (.xlsx/.csv) para a Agenda do Consultor.
 * Cada linha vira um compromisso. Antes de gravar, mostra a prévia e bloqueia
 * domingos, horários inválidos e atendimentos que se cruzam.
 */
export const ImportarAtendimentosModal: React.FC<Props> = ({ empresas, diagnosticos, eventosExistentes, user, onClose }) => {
  const [linhas, setLinhas] = useState<LinhaAtendimento[]>([]);
  const [nomeArquivo, setNomeArquivo] = useState('');
  const [erroLeitura, setErroLeitura] = useState('');
  // Escolhas manuais: nome do cliente na planilha → id da empresa
  const [escolhas, setEscolhas] = useState<Record<string, string>>({});
  const [importando, setImportando] = useState(false);
  const [resultado, setResultado] = useState<string>('');

  const lerArquivo = async (file: File) => {
    setErroLeitura('');
    setResultado('');
    try {
      const buffer = await file.arrayBuffer();
      // cellDates: false → datas e horas chegam como números do Excel (evita erro de fuso nas horas)
      const wb = XLSX.read(buffer, { type: 'array', cellDates: false });
      const aba = wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(aba, { header: 1, raw: true, defval: null }) as unknown[][];
      const lidas = lerLinhasDeAtendimento(rows);
      if (lidas.length === 0) {
        setErroLeitura('Não encontrei as colunas Data, Início e Cliente na primeira aba da planilha.');
      }
      setLinhas(lidas);
      setNomeArquivo(file.name);
      setEscolhas({});
    } catch (e) {
      console.error('[Importar atendimentos]', e);
      setErroLeitura('Não foi possível ler o arquivo. Use uma planilha .xlsx ou .csv.');
    }
  };

  const nomeEmpresa = (id?: string | null) => empresas.find((e) => e.id === id)?.nome || '';

  // Associação automática de cada cliente da planilha (uma vez por nome)
  const casamentos = useMemo(() => {
    const mapa = new Map<string, ReturnType<typeof casarCliente>>();
    linhas.forEach((l) => {
      const chave = l.cliente;
      if (!mapa.has(chave)) mapa.set(chave, casarCliente(l.cliente, l.cpf, empresas));
    });
    return mapa;
  }, [linhas, empresas]);

  const empresaDaLinha = (l: LinhaAtendimento): string => {
    if (escolhas[l.cliente] !== undefined) return escolhas[l.cliente];
    const c = casamentos.get(l.cliente);
    return c && c.tipo === 'encontrado' ? c.empresaId : '';
  };

  const analise = useMemo(() => {
    const existentes = eventosExistentes.map((ev) => ({ ...ev, cliente: nomeEmpresa(ev.empresaId) || ev.titulo }));
    // Linhas que já estão na agenda (mesmo cliente, dia e hora de início) não são duplicadas
    const jaExiste = (l: LinhaAtendimento, empresaId: string) =>
      eventosExistentes.some((ev) => ev.data === l.data && ev.horaInicio === l.horaInicio && (ev.empresaId || '') === empresaId);
    const novas = linhas.map((l) => ({ l, empresaId: empresaDaLinha(l) }));
    const candidatas = novas.filter(({ l, empresaId }) => !jaExiste(l, empresaId));
    const problemas = validarListaDeAtendimentos(
      candidatas.map(({ l }) => ({ data: l.data, horaInicio: l.horaInicio, horaFim: l.horaFim, cliente: l.cliente })),
      existentes
    );
    const porLinha = new Map<number, { situacao: Situacao; mensagens: string[] }>();
    candidatas.forEach(({ l }, i) => {
      const doItem = problemas.filter((p) => p.indice === i);
      const situacao: Situacao = doItem.some((p) => p.tipo === 'domingo')
        ? 'domingo'
        : doItem.some((p) => p.tipo === 'horario')
          ? 'horario'
          : doItem.some((p) => p.tipo === 'conflito')
            ? 'conflito'
            : 'ok';
      porLinha.set(l.linha, { situacao, mensagens: doItem.map((p) => p.mensagem) });
    });
    return novas.map(({ l, empresaId }) => {
      if (jaExiste(l, empresaId)) return { l, empresaId, situacao: 'ja_existe' as Situacao, mensagens: [] as string[] };
      const r = porLinha.get(l.linha)!;
      if (r.situacao === 'ok' && !empresaId) return { l, empresaId, situacao: 'sem_cliente' as Situacao, mensagens: [] };
      return { l, empresaId, ...r };
    });
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [linhas, escolhas, casamentos, eventosExistentes, empresas]);

  const prontas = analise.filter((a) => a.situacao === 'ok');
  const clientesPendentes = Array.from(new Set(analise.filter((a) => !a.empresaId).map((a) => a.l.cliente)));
  const contagem = (s: Situacao) => analise.filter((a) => a.situacao === s).length;

  const diagnosticoDaEmpresa = (empresaId: string): string | null => {
    const lista = diagnosticos.filter((d) => d.empresaId === empresaId);
    if (lista.length === 0) return null;
    const seg = (d: DiagnosticoMin) => {
      const v = d.dataDiagnostico;
      if (!v) return 0;
      if (typeof v === 'string') return new Date(v).getTime() || 0;
      if (v.seconds) return v.seconds * 1000;
      return 0;
    };
    return [...lista].sort((a, b) => seg(b) - seg(a))[0].id;
  };

  const importar = async () => {
    if (prontas.length === 0 || !user?.uid) return;
    setImportando(true);
    const hoje = new Date();
    const hojeStr = `${hoje.getFullYear()}-${String(hoje.getMonth() + 1).padStart(2, '0')}-${String(hoje.getDate()).padStart(2, '0')}`;
    let ok = 0;
    let falhas = 0;
    for (const { l, empresaId } of prontas) {
      try {
        const descricao = [l.local, l.municipio].filter(Boolean).join(' — ');
        await addDoc(collection(db, 'agenda_eventos'), {
          titulo: `${l.atendimento || 'Atendimento'} - ${nomeEmpresa(empresaId) || l.cliente}`,
          data: l.data,
          horaInicio: l.horaInicio,
          horaFim: l.horaFim,
          empresaId,
          diagnosticoId: diagnosticoDaEmpresa(empresaId),
          tipo: tipoDoAtendimento(l.atendimento),
          descricao: descricao ? `${descricao}\nImportado da planilha ${nomeArquivo}` : `Importado da planilha ${nomeArquivo}`,
          status: l.data < hojeStr ? 'Realizado' : 'Agendado',
          ownerId: user.uid
        });
        ok++;
      } catch (e) {
        console.error('[Importar atendimentos] linha', l.linha, e);
        falhas++;
      }
    }
    setImportando(false);
    setResultado(
      `${ok} atendimento(s) importado(s) para a agenda.` + (falhas ? ` ${falhas} não puderam ser gravados; tente de novo.` : '')
    );
  };

  const corSituacao: Record<Situacao, string> = {
    ok: 'bg-emerald-50 text-emerald-700 border-emerald-200',
    ja_existe: 'bg-slate-50 text-slate-500 border-slate-200',
    sem_cliente: 'bg-amber-50 text-amber-700 border-amber-200',
    domingo: 'bg-rose-50 text-rose-700 border-rose-200',
    conflito: 'bg-rose-50 text-rose-700 border-rose-200',
    horario: 'bg-rose-50 text-rose-700 border-rose-200'
  };

  return (
    <div className="fixed inset-0 z-[120] bg-slate-900/50 backdrop-blur-sm flex items-center justify-center p-4" role="dialog" aria-modal="true" aria-labelledby="importar-atendimentos-titulo">
      <div className="bg-white rounded-2xl shadow-2xl w-full max-w-5xl max-h-[90vh] flex flex-col">
        <div className="flex items-center justify-between p-5 border-b border-slate-100">
          <div className="flex items-center gap-3">
            <div className="w-10 h-10 rounded-xl bg-emerald-50 text-emerald-600 flex items-center justify-center"><FileSpreadsheet size={20} /></div>
            <div>
              <h3 id="importar-atendimentos-titulo" className="font-bold text-slate-800">Importar planilha de atendimentos</h3>
              <p className="text-xs text-slate-500">Colunas esperadas: Data, Início, Fim, Atendimento, Cliente, CPF, Local, Município</p>
            </div>
          </div>
          <button type="button" onClick={onClose} className="p-2 rounded-lg text-slate-400 hover:bg-slate-100" aria-label="Fechar"><X size={18} /></button>
        </div>

        <div className="p-5 overflow-y-auto space-y-4">
          <label className="flex items-center justify-center gap-2 p-4 border-2 border-dashed border-slate-200 rounded-xl text-sm font-semibold text-slate-600 hover:border-emerald-300 hover:bg-emerald-50/40 cursor-pointer">
            <Upload size={16} />
            {nomeArquivo ? `Arquivo: ${nomeArquivo} (trocar)` : 'Escolher planilha (.xlsx ou .csv)'}
            <input
              type="file"
              accept=".xlsx,.xls,.csv"
              className="sr-only"
              onChange={(e) => {
                const f = e.target.files?.[0];
                if (f) lerArquivo(f);
                e.target.value = '';
              }}
            />
          </label>

          {erroLeitura && <p className="text-sm text-rose-600 font-medium">{erroLeitura}</p>}

          {linhas.length > 0 && (
            <>
              <div className="flex flex-wrap gap-2 text-xs font-bold">
                {(['ok', 'ja_existe', 'sem_cliente', 'domingo', 'conflito', 'horario'] as Situacao[]).map((s) =>
                  contagem(s) > 0 ? (
                    <span key={s} className={`px-2.5 py-1 rounded-full border ${corSituacao[s]}`}>{ROTULO[s]}: {contagem(s)}</span>
                  ) : null
                )}
              </div>

              {clientesPendentes.length > 0 && (
                <div className="p-4 rounded-xl border border-amber-200 bg-amber-50/60 space-y-2">
                  <p className="text-xs font-bold text-amber-800">Escolha o cadastro de cada cliente que não foi identificado automaticamente:</p>
                  {clientesPendentes.map((nome) => {
                    const c = casamentos.get(nome);
                    const candidatos = c && c.tipo === 'ambiguo' ? c.candidatos : [];
                    return (
                      <div key={nome} className="flex flex-col md:flex-row md:items-center gap-2">
                        <span className="text-xs font-semibold text-slate-700 md:w-1/3">{nome}{candidatos.length > 1 ? ' (cadastro repetido)' : ''}</span>
                        <select
                          className="flex-1 p-2 text-xs border border-slate-200 rounded-lg bg-white"
                          value={escolhas[nome] || ''}
                          onChange={(e) => setEscolhas((prev) => ({ ...prev, [nome]: e.target.value }))}
                          aria-label={`Cliente cadastrado para ${nome}`}
                        >
                          <option value="">Não importar este cliente</option>
                          {(candidatos.length ? empresas.filter((e) => candidatos.includes(e.id)) : [])
                            .concat(empresas.filter((e) => !candidatos.includes(e.id)).sort((a, b) => a.nome.localeCompare(b.nome)))
                            .map((e) => (
                              <option key={e.id} value={e.id}>{e.nome}</option>
                            ))}
                        </select>
                      </div>
                    );
                  })}
                </div>
              )}

              <div className="border border-slate-100 rounded-xl overflow-hidden">
                <table className="w-full text-xs">
                  <thead className="bg-slate-50 text-slate-500 uppercase text-[10px]">
                    <tr>
                      <th className="p-2 text-left">Data</th>
                      <th className="p-2 text-left">Horário</th>
                      <th className="p-2 text-left">Atendimento</th>
                      <th className="p-2 text-left">Cliente na planilha</th>
                      <th className="p-2 text-left">Cadastro</th>
                      <th className="p-2 text-left">Situação</th>
                    </tr>
                  </thead>
                  <tbody>
                    {analise.map(({ l, empresaId, situacao, mensagens }) => (
                      <tr key={l.linha} className="border-t border-slate-100 align-top">
                        <td className="p-2 whitespace-nowrap">{formatarDataBR(l.data)}</td>
                        <td className="p-2 whitespace-nowrap">{l.horaInicio}–{l.horaFim}</td>
                        <td className="p-2">{l.atendimento}</td>
                        <td className="p-2">{l.cliente}</td>
                        <td className="p-2">{nomeEmpresa(empresaId) || '—'}</td>
                        <td className="p-2">
                          <span className={`inline-block px-2 py-0.5 rounded-full border font-bold ${corSituacao[situacao]}`}>{ROTULO[situacao]}</span>
                          {mensagens.map((m, i) => <p key={i} className="mt-1 text-[11px] text-rose-600">{m}</p>)}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </>
          )}

          {resultado && (
            <p className="flex items-center gap-2 p-3 rounded-xl bg-emerald-50 text-emerald-700 text-sm font-semibold"><CheckCircle2 size={16} /> {resultado}</p>
          )}
        </div>

        <div className="p-5 border-t border-slate-100 flex items-center justify-between gap-3">
          <p className="text-[11px] text-slate-500 flex items-center gap-1.5">
            <AlertCircle size={13} /> Só as linhas "Pronto para importar" são gravadas. Domingos e choques de horário ficam de fora.
          </p>
          <div className="flex gap-2">
            <Button type="button" variant="outline" onClick={onClose}>{resultado ? 'Fechar' : 'Cancelar'}</Button>
            <Button type="button" onClick={importar} disabled={importando || prontas.length === 0 || !!resultado}>
              {importando ? 'Importando...' : `Importar ${prontas.length} atendimento(s)`}
            </Button>
          </div>
        </div>
      </div>
    </div>
  );
};
