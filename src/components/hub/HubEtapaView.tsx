import React from 'react';
import { ArrowLeft, ChevronRight, Sparkles } from 'lucide-react';
import type { LucideIcon } from 'lucide-react';
import { Ilustracao, type Cena, type Tema } from './Ilustracao';

export interface ItemHub {
  id: string;
  titulo: string;
  resumo: string;
  icone: LucideIcon;
  cena: Cena;
  tema: Tema;
  onClick: () => void;
  /** Marca as ferramentas do método (novas). */
  novo?: boolean;
  info?: string;
}

interface Props {
  numero?: string;
  titulo: string;
  descricao: string;
  icone: LucideIcon;
  cena: Cena;
  tema: Tema;
  itens: ItemHub[];
  /** Passos da etapa no método (mostrados como trilha no topo). */
  trilha?: string[];
  /** Volta para a tela anterior (Início). */
  onVoltar?: () => void;
}

/** Página de uma etapa do menu: cabeçalho ilustrado e um cartão com imagem para cada ferramenta. */
export function HubEtapaView({ numero, titulo, descricao, icone, cena, tema, itens, trilha, onVoltar }: Props) {
  return (
    <div className="space-y-6 pb-16">
      {onVoltar && (
        <button type="button" onClick={onVoltar} className="flex items-center gap-2 text-sm font-bold text-slate-500 hover:text-emerald-600"><ArrowLeft size={16} /> Voltar</button>
      )}
      <div className="rounded-3xl overflow-hidden bg-white border border-slate-100 shadow-sm">
        <div className="grid md:grid-cols-[1fr_380px]">
          <div className="p-7 flex flex-col justify-center">
            {numero && <span className="text-[11px] font-black uppercase tracking-widest text-emerald-600">Etapa {numero}</span>}
            <h1 className="text-3xl font-black text-slate-800 tracking-tight mt-1">{titulo}</h1>
            <p className="text-slate-500 mt-2 max-w-xl">{descricao}</p>
            {trilha && trilha.length > 0 && (
              <div className="flex flex-wrap items-center gap-1.5 mt-4">
                {trilha.map((t, i) => (
                  <React.Fragment key={t}>
                    <span className="text-[11px] font-bold px-2.5 py-1 rounded-full bg-slate-100 text-slate-600">{t}</span>
                    {i < trilha.length - 1 && <ChevronRight size={12} className="text-slate-300" />}
                  </React.Fragment>
                ))}
              </div>
            )}
          </div>
          <Ilustracao cena={cena} tema={tema} icone={icone} altura={200} className="hidden md:block" />
        </div>
      </div>

      <div className="grid sm:grid-cols-2 xl:grid-cols-3 gap-5">
        {itens.map(item => (
          <button
            key={item.id}
            type="button"
            onClick={item.onClick}
            className="group text-left bg-white rounded-3xl border border-slate-100 overflow-hidden shadow-sm hover:shadow-2xl hover:-translate-y-0.5 transition-all duration-300"
          >
            <div className="relative">
              <Ilustracao cena={item.cena} tema={item.tema} icone={item.icone} altura={130} />
              {item.novo && (
                <span className="absolute top-3 right-3 flex items-center gap-1 text-[10px] font-black uppercase tracking-wide bg-white/90 text-violet-600 px-2 py-1 rounded-full shadow-sm">
                  <Sparkles size={11} /> Método
                </span>
              )}
            </div>
            <div className="p-5">
              <div className="flex items-center justify-between gap-3">
                <h3 className="font-black text-slate-800 text-lg leading-tight">{item.titulo}</h3>
                <ChevronRight size={18} className="text-slate-300 group-hover:text-emerald-600 group-hover:translate-x-1 transition-all shrink-0" />
              </div>
              <p className="text-sm text-slate-500 mt-1.5 leading-snug">{item.resumo}</p>
              {item.info && <p className="text-[11px] font-bold text-emerald-600 mt-3">{item.info}</p>}
            </div>
          </button>
        ))}
      </div>
    </div>
  );
}
