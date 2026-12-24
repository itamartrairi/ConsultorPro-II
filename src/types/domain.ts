/**
 * Tipos de domínio do Consultor Pro.
 * Extraídos do App.tsx (Fase 1 da refatoração).
 */

/** Consultor que atende pela credenciada. Pode entrar no app com o e-mail Google informado. */
export interface ConsultorCredenciada {
  id: string;
  nome: string;
  /** E-mail Google usado no login (opcional: sem e-mail o consultor só aparece na seleção). */
  email?: string;
  cpf?: string;
  ativo: boolean;
}

export interface EmpresaCredenciada {
  id: string;
  razaoSocial: string;
  cnpj?: string;
  telefoneFixo?: string;
  celular?: string;
  email?: string;
  consultor?: string;
  cpfConsultor?: string;
  ownerId: string;
  dataCadastro: any;
  ultimoLogin?: any;
  providerId?: string;
  photoURL?: string;
  status: 'Ativa' | 'Bloqueada';
  validadeLicenca?: any;
  tipoPlano?: 'Teste' | 'Mensal' | 'Anual' | 'Definitiva';
  diasTeste?: number;
  /** E-mail usado na compra da Kiwify, quando é diferente do e-mail do login. */
  emailCompra?: string;
  role?: 'admin' | 'cliente';
  /** Consultores adicionais da credenciada (o consultor principal continua em `consultor`). */
  consultores?: ConsultorCredenciada[];
}

export interface Empresa {
  id: string;
  nome: string;
  razaoSocial?: string;
  nomeFantasia?: string;
  cnpj?: string;
  mesAnoAbertura?: string;
  enderecoComercial?: string;
  telefoneFixo?: string;
  celular?: string;
  email?: string;
  representante?: string;
  cpfRepresentante?: string;
  dataNascimentoRepresentante?: string;
  grauInstrucaoRepresentante?: string;
  dataCadastro: any;
  ownerId: string;
  anexoUrl?: string;
  fotoDataUrl?: string | null;
  updatedAt?: string;
  tipoEmpresa?: string;
  ramoAtividade?: string;
  cafNumero?: string;
  situacaoCadastral?: string;
  dataSituacaoCadastral?: string;
  naturezaJuridica?: string;
  porteEmpresa?: string;
  capitalSocial?: string;
  cnaePrincipalCodigo?: string;
  cnaePrincipalDescricao?: string;
  dataAberturaReceita?: string;
  logradouro?: string;
  numeroEndereco?: string;
  complementoEndereco?: string;
  bairro?: string;
  municipio?: string;
  uf?: string;
  cep?: string;
  mdaNumeroCadastro?: string;
  mdaDataValidade?: string;
}

export interface Premissa {
  id: string;
  idProblema: string;
  problema: string;
  peso: number;
  pergunta: string;
  tipoEmpresa?: string;
  ownerId?: string;
}

export interface Problema {
  id: string;
  descricao_problemas: string;
  area: string;
  impacto: string;
  NivelMaturidade?: string;
  tipoEmpresa?: string;
  tags?: string[];
  ownerId?: string;
}

export interface AtividadeCronograma {
  nome: string;
  descricao: string;
  cargaHoraria: string;
  solucaoProposta: string;
  resultadoEsperado?: string;
  responsavel?: string;
  idProblema?: string;
  premissa?: string;
  status: 'Pendente' | 'Em Andamento' | 'Concluído' | 'Atrasado';
  prioridade: 'Baixa' | 'Média' | 'Alta';
  dataInicio?: string;
  dataFim?: string;
  /** Hora inicial do atendimento (HH:MM). */
  horaInicio?: string;
  /** Hora final do atendimento (HH:MM). */
  horaFim?: string;
  progressoKPI?: number;
  metaKPI?: number;
  evidencias?: string[];
  ordem?: number;
  incluirNoRelatorio?: boolean;
  /** Área do problema tratado (preenchida pelo gerador do plano). */
  area?: string;
  /** Criticidade do problema tratado: Crítico, Alto ou Moderado. */
  criticidade?: string;
  /** Problemas do diagnóstico tratados nesta atividade (plano por área). Cada um vira uma tarefa. */
  problemasTratados?: ProblemaTratado[];
}

/** Um problema do diagnóstico tratado dentro de uma atividade do plano. */
export interface ProblemaTratado {
  idProblema: string;
  problema: string;
  area: string;
  nivel: 'Crítico' | 'Alto' | 'Moderado';
  /** Título da ação (ex.: "Implantar fluxo de caixa diário"). */
  acao: string;
  solucao: string;
  passos: string;
  resultadoEsperado: string;
  responsavel: string;
}

export interface DadosConsultoria {
  razaoSocial?: string;
  cnpj?: string;
  consultor?: string;
  /** Credenciada e consultor escolhidos no atendimento. */
  credenciadaId?: string;
  consultorId?: string;
  consultorEmail?: string;
  cpfConsultor?: string;
  telefoneFixo?: string;
  celular?: string;
  email?: string;
  areaConsultoria?: string;
  codigoSgf?: string;
  periodoConsultoria?: string;
  tecnicoSebrae?: string;
  objetivo?: string;
  resultadosEsperados?: string;
  solucoesIndicadas?: string;
  evidencias?: string[];
  cargaHoraria?: string;
  tipoRelatorio?: 'Parcial' | 'Final';
  /** Como as atividades se dividem entre os relatórios: 1ª metade no Parcial e 2ª no Final, ou todas no Final. */
  divisaoRelatorio?: 'metade' | 'tudoFinal';
  tipoProdutoServico?: string;
}

export interface Diagnostico {
  id: string;
  empresaId: string;
  dataDiagnostico: any;
  ownerId: string;
  cronograma?: AtividadeCronograma[];
  areasDiagnostico?: string[];
  dadosConsultoria?: DadosConsultoria;
  consultorId?: string;
  empresaCredenciadaId?: string;
  status?: 'Rascunho' | 'Finalizado' | 'Planejamento';
  tipoEmpresa?: string;
  tipoProdutoServico?: string;
  nomeEmpresa?: string;
  nomeProjeto?: string;
  nome?: string;
  cargaHoraria?: string;
  nivelMaturidadeAI?: string;
  justificativaMaturidadeAI?: string;
  resumoExecutivoAI?: string;
  /** IDs de premissas/perguntas desmarcadas pelo consultor neste diagnóstico */
  excludedPremissaIds?: string[];
  /** Preenchido quando o diagnóstico foi copiado ("Replicar Diagnóstico") de outro cliente */
  replicadoDe?: { diagnosticoId: string; empresaNome?: string; em?: string; revisado?: boolean };
}

export interface Solucao {
  id: string;
  idProblema: string;
  problema: string;
  area: string;
  solucao_recomendada: string;
  acoes_sugeridas: string;
  prazo_sugerido: string;
  responsavel_sugerido: string;
  kpis_sugeridos: string;
  comentario_sucesso: string;
  resultado_esperado: string;
  tipoEmpresa?: string;
  tags?: string[];
  ownerId?: string;
}

export interface TarefaPlanoAcao {
  id: string;
  diagnosticoId: string;
  empresaId: string;
  idProblema: string;
  solucaoId?: string;
  problema: string;
  area: string;
  solucaoSugerida: string;
  acoes: string;
  status: 'Pendente' | 'Em Andamento' | 'Concluído';
  prioridade: 'Baixa' | 'Média' | 'Alta';
  dataInicio?: any;
  dataFim?: any;
  dataVencimento?: any;
  horaInicio?: string;
  horaFim?: string;
  responsavel: string;
  ownerId: string;
  ordem?: number;
  cargaHoraria?: string;
  resultadoEsperado?: string;
  comentarios?: string;
  lembreteEmail?: boolean;
  lembreteWhatsapp?: boolean;
  lembretePush?: boolean;
  lembreteDiasAntes?: number;
  lembreteContato?: string;
  evidencias?: string[];
  evidenciaUrl?: string;
  evidenciaNome?: string;
  anexoUrl?: string;
  /** Atividade do cronograma a que a tarefa pertence (plano por área: várias tarefas por atividade). */
  atividade?: string;
  atividadeOrdem?: number;
  /** Criticidade do problema: Crítico, Alto ou Moderado. */
  criticidade?: string;
}

export interface Resposta {
  id: string;
  diagnosticoId: string;
  premissaId: string;
  idProblema: string;
  problema: string;
  pergunta: string;
  peso: number;
  area: string;
  resposta?: 'Sim' | 'Não' | 'Parcial' | '';
  observacao: string;
  score: number;
  evidenciaUrl?: string;
  evidenciaNome?: string;
  ownerId?: string;
  updatedAt?: number; // epoch ms da última alteração (resolve conflito local x nuvem)
}
