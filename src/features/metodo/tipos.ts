import type { LucideIcon } from 'lucide-react';
import type { Cena, Tema } from '../../components/hub/Ilustracao';

/** Etapas (páginas do menu) onde cada ferramenta aparece. */
export type EtapaHub = 'clientes' | 'diagnostico' | 'planejamento' | 'resultados' | 'contas' | 'sistema';

export interface Coluna {
  id: string;
  label: string;
  tipo?: 'texto' | 'data' | 'select' | 'numero';
  opcoes?: string[];
  largura?: string;
}

export type TipoCampo = 'texto' | 'textarea' | 'data' | 'hora' | 'numero' | 'moeda' | 'select' | 'checks' | 'tabela';

export interface Campo {
  id: string;
  label: string;
  tipo: TipoCampo;
  ajuda?: string;
  placeholder?: string;
  opcoes?: string[];
  colunas?: Coluna[];
  linhasPadrao?: Record<string, string>[];
  /**
   * De onde o valor vem automaticamente (dados já cadastrados no app ou em outra ferramenta).
   * Ex.: 'empresa.nome', 'diag.resumo', 'tarefas.tabela', 'doc.proposta.investimento'.
   */
  fonte?: string;
  /** Ocupa a linha inteira no formulário. */
  largo?: boolean;
}

export interface Secao {
  id: string;
  titulo: string;
  ajuda?: string;
  campos: Campo[];
}

export type AcaoConectada = 'enviarPlano' | 'agendarReuniao';

export interface Ferramenta {
  id: string;
  titulo: string;
  resumo: string;
  etapa: EtapaHub;
  icone: LucideIcon;
  cena: Cena;
  tema: Tema;
  secoes: Secao[];
  /** Tabela cujas linhas podem virar tarefas do Plano de Ação. */
  tabelaParaPlano?: { campoId: string; colunaAcao: string; colunaResponsavel?: string; colunaPrazo?: string; colunaArea?: string; colunaPrioridade?: string; origem: string };
  /** Campos (data/hora) usados para agendar a próxima reunião na Agenda. */
  agendamento?: { data: string; horaInicio: string; horaFim: string; titulo: string; tipo: string };
  /** Formato de impressão. */
  impressao?: 'documento' | 'slides' | 'contrato';
}

export type ValorCampo = string | string[] | Record<string, string>[];

export interface DocumentoMetodo {
  id: string;
  ownerId?: string;
  ferramenta: string;
  empresaId: string;
  empresaNome: string;
  titulo: string;
  dados: Record<string, ValorCampo>;
  status?: 'Rascunho' | 'Concluído';
  criadoEm: string;
  atualizadoEm: string;
  /** Registro do que já foi enviado para outras tabelas (evita duplicar). */
  sincronizacoes?: { tarefasCriadas?: number; tarefasEm?: string; agendaEventoId?: string; agendaEm?: string };
}
