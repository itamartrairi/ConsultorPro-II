import React, { useMemo } from 'react';
import { ListFilter, Search, X } from 'lucide-react';
import type { Empresa } from '../../types/domain';

export interface FiltroEmpresasValor {
  tipo: string;
  busca: string;
}

export const FILTRO_VAZIO: FiltroEmpresasValor = { tipo: '', busca: '' };

/** Mesma regra do filtro da tela de Clientes: tipo exato (sem caixa) e nome, razão social, fantasia ou CNPJ. */
export function empresaPassaFiltro(emp: Empresa | undefined, f: FiltroEmpresasValor, nomeAlternativo = ''): boolean {
  if (f.tipo) {
    const tipo = (emp?.tipoEmpresa || 'Geral').trim().toLowerCase();
    if (tipo !== f.tipo.trim().toLowerCase()) return false;
  }
  const termo = f.busca.trim().toLowerCase();
  if (termo) {
    const campos = [emp?.nome, emp?.razaoSocial, emp?.nomeFantasia, emp?.cnpj, nomeAlternativo];
    if (!campos.some(c => (c || '').toLowerCase().includes(termo))) return false;
  }
  return true;
}

interface Props {
  valor: FiltroEmpresasValor;
  onChange: (v: FiltroEmpresasValor) => void;
  empresas: Empresa[];
  /** Tipos já usados no app (segmentos). Os tipos dos clientes cadastrados entram sempre. */
  tipos?: string[];
  /** Texto curto à direita do título, ex.: "3 documentos". */
  resumo?: string;
}

/** Painel "Filtros de Pesquisa" igual ao da tela de Clientes: Tipo de Empresa + Nome da Empresa. */
export function FiltroEmpresas({ valor, onChange, empresas, tipos = [], resumo }: Props) {
  const opcoes = useMemo(() => {
    const todos = new Set<string>();
    [...tipos, ...empresas.map(e => e.tipoEmpresa || '')].forEach(t => { const s = (t || '').trim(); if (s && s !== 'Geral') todos.add(s); });
    return Array.from(todos).sort((a, b) => a.localeCompare(b));
  }, [tipos, empresas]);
  const ativo = !!(valor.tipo || valor.busca);
  const campoCls = 'w-full px-3.5 py-2 text-sm rounded-xl border border-slate-200 focus:outline-none focus:ring-2 focus:ring-emerald-500/20 focus:border-emerald-500 bg-white text-slate-800 transition-colors';

  return (
    <div className="bg-white p-4 rounded-2xl border border-slate-200/80 shadow-sm space-y-3">
      <div className="flex items-center justify-between gap-2 flex-wrap pb-2 border-b border-slate-100">
        <div className="flex items-center gap-2">
          <ListFilter size={16} className="text-emerald-600" />
          <span className="text-xs font-bold uppercase tracking-wider text-slate-700">Filtros de Pesquisa</span>
          {resumo && <span className="text-xs text-slate-400 font-semibold">· {resumo}</span>}
        </div>
        {ativo && (
          <button type="button" onClick={() => onChange(FILTRO_VAZIO)}
            className="text-xs text-rose-600 hover:text-rose-700 font-semibold cursor-pointer border-none bg-transparent hover:underline flex items-center gap-1">
            <X size={13} /> Limpar Filtros
          </button>
        )}
      </div>
      <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
        <div>
          <label className="block text-xs font-bold text-slate-500 uppercase mb-1.5">Filtrar por Tipo de Empresa</label>
          <select className={campoCls} value={valor.tipo} onChange={e => onChange({ ...valor, tipo: e.target.value })}>
            <option value="">Todos os Tipos de Empresa</option>
            <option value="Geral">Geral</option>
            {opcoes.map(t => <option key={t} value={t}>{t}</option>)}
          </select>
        </div>
        <div>
          <label className="block text-xs font-bold text-slate-500 uppercase mb-1.5">Filtrar por Nome da Empresa</label>
          <div className="relative">
            <Search size={16} className="absolute left-3.5 top-1/2 -translate-y-1/2 text-slate-400 pointer-events-none" />
            <input type="text" placeholder="Digite o nome, razão social ou fantasia..." value={valor.busca}
              onChange={e => onChange({ ...valor, busca: e.target.value })}
              className={campoCls.replace('px-3.5', 'pl-10 pr-9') + ' placeholder:text-slate-400'} />
            {valor.busca && (
              <button type="button" title="Limpar busca" onClick={() => onChange({ ...valor, busca: '' })}
                className="absolute right-3 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600 p-0.5 rounded cursor-pointer border-none bg-transparent">
                <X size={14} />
              </button>
            )}
          </div>
        </div>
      </div>
    </div>
  );
}
