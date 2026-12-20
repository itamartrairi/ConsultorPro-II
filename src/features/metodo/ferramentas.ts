/**
 * Ferramentas do método de consultoria (Diagnóstico → Planejamento → Implementação →
 * Acompanhamento), com a parte comercial antes e o encerramento no fim.
 *
 * Cada ferramenta é descrita aqui como um formulário (seções e campos). Os campos com
 * `fonte` são preenchidos com dados já existentes no app (cadastro do cliente,
 * diagnósticos, Plano de Ação, Agenda) ou com o que foi registrado em outra ferramenta
 * do mesmo cliente (ex.: o Contrato puxa valor e prazo da Proposta).
 */
import {
  MessageSquareText, Presentation, FileSignature, ScrollText, ClipboardList, SearchCheck,
  Map as MapIcon, CalendarRange, NotebookPen, Target, ListChecks,
} from 'lucide-react';
import type { Ferramenta } from './tipos';

const RESPONSAVEIS = ['Consultor', 'Cliente', 'Consultor / Cliente', 'Equipe do cliente'];
const STATUS = ['Pendente', 'Em Andamento', 'Concluído'];
const NIVEL = ['Alto', 'Médio', 'Baixo'];
const PRIORIDADE = ['Alta', 'Média', 'Baixa'];

const identificacao = (extra: any[] = []) => ({
  id: 'identificacao',
  titulo: 'Identificação',
  campos: [
    { id: 'empresa', label: 'Cliente / empresa', tipo: 'texto', fonte: 'empresa.nome' },
    { id: 'responsavel', label: 'Responsável no cliente', tipo: 'texto', fonte: 'empresa.representante' },
    { id: 'consultor', label: 'Consultor(a)', tipo: 'texto', fonte: 'consultor.nome' },
    { id: 'data', label: 'Data', tipo: 'data', fonte: 'hoje' },
    ...extra,
  ],
});

export const FERRAMENTAS: Ferramenta[] = [
  // ───────────────────────── 1 · CLIENTES & COMERCIAL ─────────────────────────
  {
    id: 'script',
    titulo: 'Roteiro de Conversa Comercial',
    resumo: 'Guia da reunião de venda: descoberta, dor, caminho, objeções e fechamento.',
    etapa: 'clientes', icone: MessageSquareText, cena: 'conversa', tema: 'sky',
    agendamento: { data: 'retornoData', horaInicio: 'retornoHoraInicio', horaFim: 'retornoHoraFim', titulo: 'Retorno comercial', tipo: 'Reunião' },
    secoes: [
      identificacao([{ id: 'origem', label: 'Como o cliente chegou', tipo: 'select', opcoes: ['Indicação', 'Sebrae / programa', 'Redes sociais', 'Prospecção ativa', 'Cliente antigo', 'Outro'] }]),
      {
        id: 'descoberta', titulo: 'Descoberta', ajuda: 'Pergunte e escute. Anote com as palavras do cliente.',
        campos: [
          {
            id: 'perguntas', label: 'Perguntas de descoberta', tipo: 'tabela', largo: true,
            colunas: [{ id: 'pergunta', label: 'Pergunta', largura: '45%' }, { id: 'resposta', label: 'O que o cliente respondeu' }],
            linhasPadrao: [
              { pergunta: 'Como está o negócio hoje, em poucas palavras?', resposta: '' },
              { pergunta: 'O que fez você procurar ajuda agora?', resposta: '' },
              { pergunta: 'O que já tentou para resolver? O que deu certo e o que não deu?', resposta: '' },
              { pergunta: 'Quanto isso custa hoje (dinheiro, tempo, oportunidades)?', resposta: '' },
              { pergunta: 'Se der certo, o que muda no seu dia a dia e nos números?', resposta: '' },
              { pergunta: 'Quem mais participa da decisão?', resposta: '' },
            ],
          },
          { id: 'dorPrincipal', label: 'Dor principal (como o cliente falou)', tipo: 'textarea', largo: true },
          { id: 'urgencia', label: 'Urgência percebida', tipo: 'select', opcoes: NIVEL },
        ],
      },
      {
        id: 'caminho', titulo: 'Apresentação do caminho',
        campos: [
          { id: 'caminhoProposto', label: 'Caminho proposto em uma frase', tipo: 'textarea', largo: true, placeholder: 'Ex.: primeiro organizamos o caixa, depois a precificação e por fim as vendas.' },
          { id: 'investimentoFalado', label: 'Investimento apresentado', tipo: 'moeda', fonte: 'doc.proposta.investimento' },
        ],
      },
      {
        id: 'objecoes', titulo: 'Objeções',
        campos: [
          {
            id: 'listaObjecoes', label: 'Objeções e respostas', tipo: 'tabela', largo: true,
            colunas: [{ id: 'objecao', label: 'Objeção', largura: '35%' }, { id: 'resposta', label: 'Resposta dada' }],
            linhasPadrao: [
              { objecao: 'Está caro', resposta: 'Comparar com o custo de continuar como está e mostrar o retorno esperado.' },
              { objecao: 'Preciso pensar', resposta: 'Perguntar o que falta para decidir e combinar data de retorno.' },
              { objecao: 'Não tenho tempo agora', resposta: 'Mostrar o cronograma e quanto tempo o cliente precisa dedicar por semana.' },
            ],
          },
        ],
      },
      {
        id: 'fechamento', titulo: 'Fechamento e próximo passo',
        campos: [
          { id: 'resultado', label: 'Resultado da conversa', tipo: 'select', opcoes: ['Fechou', 'Enviar proposta', 'Agendar retorno', 'Não avançou'] },
          { id: 'proximoPasso', label: 'Próximo passo combinado', tipo: 'textarea', largo: true },
          { id: 'retornoData', label: 'Data do retorno (vai para a Agenda)', tipo: 'data' },
          { id: 'retornoHoraInicio', label: 'Hora início', tipo: 'hora' },
          { id: 'retornoHoraFim', label: 'Hora fim', tipo: 'hora' },
        ],
      },
    ],
  },
  {
    id: 'onboarding',
    titulo: 'Formulário de Onboarding',
    resumo: 'Entrada do cliente: contexto, objetivo, gargalos, público e oferta.',
    etapa: 'clientes', icone: ClipboardList, cena: 'formulario', tema: 'teal',
    secoes: [
      {
        id: 'empresa', titulo: 'Dados da empresa',
        campos: [
          { id: 'empresa', label: 'Empresa', tipo: 'texto', fonte: 'empresa.nome' },
          { id: 'cnpj', label: 'CNPJ / CPF', tipo: 'texto', fonte: 'empresa.cnpj' },
          { id: 'segmento', label: 'Segmento', tipo: 'texto', fonte: 'empresa.segmento' },
          { id: 'tempoMercado', label: 'Tempo de mercado', tipo: 'texto', fonte: 'empresa.tempoMercado' },
          { id: 'colaboradores', label: 'Nº de pessoas no negócio', tipo: 'numero' },
          { id: 'produtoPrincipal', label: 'Principal produto ou serviço', tipo: 'texto' },
          { id: 'ticketMedio', label: 'Ticket médio', tipo: 'moeda' },
          { id: 'faturamento', label: 'Faturamento médio mensal', tipo: 'moeda' },
        ],
      },
      {
        id: 'responsavel', titulo: 'Responsável pelo projeto',
        campos: [
          { id: 'responsavel', label: 'Nome', tipo: 'texto', fonte: 'empresa.representante' },
          { id: 'email', label: 'E-mail', tipo: 'texto', fonte: 'empresa.email' },
          { id: 'telefone', label: 'WhatsApp / telefone', tipo: 'texto', fonte: 'empresa.telefone' },
          { id: 'decisores', label: 'Quem mais decide?', tipo: 'texto' },
        ],
      },
      {
        id: 'contexto', titulo: 'Contexto atual',
        campos: [
          { id: 'contexto', label: 'Momento atual do negócio', tipo: 'textarea', largo: true },
          { id: 'problema', label: 'Principal problema que motivou a consultoria', tipo: 'textarea', largo: true },
          { id: 'tentativas', label: 'O que já foi tentado (o que funcionou e o que não)', tipo: 'textarea', largo: true },
        ],
      },
      {
        id: 'objetivo', titulo: 'Objetivo da consultoria',
        campos: [
          { id: 'resultado', label: 'Resultado esperado', tipo: 'textarea', largo: true },
          { id: 'prazoIdeal', label: 'Prazo ideal', tipo: 'texto' },
          { id: 'sucesso', label: 'Como saberemos que deu certo?', tipo: 'textarea', largo: true },
          {
            id: 'indicadores', label: 'Indicadores que devem melhorar', tipo: 'checks', largo: true,
            opcoes: ['Faturamento', 'Margem de lucro', 'Vendas / conversão', 'Novos clientes', 'Ticket médio', 'Controle financeiro', 'Organização interna', 'Produtividade', 'Satisfação do cliente', 'Formalização'],
          },
        ],
      },
      {
        id: 'gargalos', titulo: 'Diagnóstico inicial',
        campos: [
          { id: 'gargalo', label: 'Maior gargalo hoje', tipo: 'textarea', largo: true },
          {
            id: 'areas', label: 'Áreas que precisam de mais clareza', tipo: 'checks', largo: true,
            opcoes: ['Finanças', 'Precificação', 'Vendas', 'Marketing', 'Atendimento', 'Produção / entrega', 'Estoque', 'Pessoas', 'Legalização', 'Planejamento'],
          },
        ],
      },
      {
        id: 'mercado', titulo: 'Público e oferta',
        campos: [
          { id: 'clienteIdeal', label: 'Cliente ideal', tipo: 'textarea', largo: true },
          { id: 'diferencial', label: 'Diferencial frente aos concorrentes', tipo: 'textarea', largo: true },
        ],
      },
    ],
  },
  {
    id: 'apresentacao',
    titulo: 'Apresentação da Consultoria',
    resumo: 'Slides com contexto, diagnóstico, objetivos, caminho e investimento.',
    etapa: 'clientes', icone: Presentation, cena: 'apresentacao', tema: 'violet', impressao: 'slides',
    secoes: [
      identificacao(),
      {
        id: 'contexto', titulo: '1. Contexto do cliente',
        campos: [
          { id: 'situacao', label: 'Situação atual', tipo: 'textarea', largo: true, fonte: 'doc.onboarding.contexto' },
          { id: 'objetivo', label: 'Objetivo desejado', tipo: 'textarea', largo: true, fonte: 'doc.onboarding.resultado' },
        ],
      },
      {
        id: 'diagnostico', titulo: '2. Diagnóstico',
        campos: [
          { id: 'problemaVisivel', label: 'O que o cliente vê', tipo: 'textarea', fonte: 'doc.diagnostico.problemaVisivel' },
          { id: 'problemaReal', label: 'O que o diagnóstico mostrou', tipo: 'textarea', fonte: 'doc.diagnostico.causa' },
          { id: 'consequencia', label: 'Custo de não agir', tipo: 'textarea', largo: true, fonte: 'doc.diagnostico.custo' },
        ],
      },
      {
        id: 'caminho', titulo: '3. Caminho proposto',
        campos: [
          {
            id: 'etapas', label: 'Etapas', tipo: 'tabela', largo: true, fonte: 'doc.proposta.etapas',
            colunas: [{ id: 'etapa', label: 'Etapa', largura: '30%' }, { id: 'descricao', label: 'O que acontece' }, { id: 'duracao', label: 'Duração', largura: '15%' }],
          },
        ],
      },
      {
        id: 'investimento', titulo: '4. Investimento e próximo passo',
        campos: [
          { id: 'investimento', label: 'Investimento', tipo: 'moeda', fonte: 'doc.proposta.investimento' },
          { id: 'pagamento', label: 'Forma de pagamento', tipo: 'texto', fonte: 'doc.proposta.formasPagamento' },
          { id: 'proximoPasso', label: 'Próximo passo', tipo: 'textarea', largo: true },
        ],
      },
    ],
  },
  {
    id: 'proposta',
    titulo: 'Proposta de Consultoria',
    resumo: 'Desafio, objetivos, etapas, entregáveis, prazos e investimento.',
    etapa: 'clientes', icone: ScrollText, cena: 'documento', tema: 'indigo',
    secoes: [
      identificacao([{ id: 'validade', label: 'Proposta válida até', tipo: 'data' }]),
      {
        id: 'desafio', titulo: 'O desafio',
        campos: [
          { id: 'desafio', label: 'Situação e principal problema', tipo: 'textarea', largo: true, fonte: 'doc.onboarding.problema' },
          { id: 'custo', label: 'O que custa continuar assim', tipo: 'textarea', largo: true, fonte: 'doc.diagnostico.custo' },
        ],
      },
      {
        id: 'objetivos', titulo: 'Onde queremos chegar',
        campos: [
          {
            id: 'objetivos', label: 'Objetivos', tipo: 'tabela', largo: true,
            colunas: [{ id: 'objetivo', label: 'Objetivo' }, { id: 'indicador', label: 'Como medir', largura: '30%' }, { id: 'prazo', label: 'Prazo', largura: '15%' }],
            linhasPadrao: [{ objetivo: '', indicador: '', prazo: '' }],
          },
        ],
      },
      {
        id: 'metodo', titulo: 'Como o projeto será conduzido',
        campos: [
          {
            id: 'etapas', label: 'Etapas', tipo: 'tabela', largo: true,
            colunas: [{ id: 'etapa', label: 'Etapa', largura: '25%' }, { id: 'descricao', label: 'O que acontece' }, { id: 'duracao', label: 'Duração', largura: '15%' }],
            linhasPadrao: [
              { etapa: '1. Diagnóstico', descricao: 'Levantamento da situação atual e do que trava o resultado.', duracao: '' },
              { etapa: '2. Planejamento', descricao: 'Metas, prioridades e plano de ação para o caso do cliente.', duracao: '' },
              { etapa: '3. Implementação', descricao: 'Apoio na execução das ações combinadas.', duracao: '' },
              { etapa: '4. Acompanhamento', descricao: 'Indicadores, ajustes e relatório final.', duracao: '' },
            ],
          },
          { id: 'duracaoTotal', label: 'Duração total do projeto', tipo: 'texto' },
          { id: 'modalidade', label: 'Modalidade', tipo: 'select', opcoes: ['Presencial', 'On-line', 'Híbrida'] },
        ],
      },
      {
        id: 'entregaveis', titulo: 'O que o cliente recebe',
        campos: [
          {
            id: 'entregaveis', label: 'Entregáveis', tipo: 'tabela', largo: true,
            colunas: [{ id: 'entregavel', label: 'Entregável' }, { id: 'quando', label: 'Quando', largura: '25%' }],
            linhasPadrao: [
              { entregavel: 'Diagnóstico resumido', quando: 'Início' },
              { entregavel: 'Plano de ação com prazos e responsáveis', quando: 'Planejamento' },
              { entregavel: 'Atas das reuniões', quando: 'Durante o projeto' },
              { entregavel: 'Relatório final com resultados e próximos passos', quando: 'Encerramento' },
            ],
          },
        ],
      },
      {
        id: 'investimento', titulo: 'Investimento e condições',
        campos: [
          { id: 'investimento', label: 'Investimento total', tipo: 'moeda' },
          { id: 'formasPagamento', label: 'Formas de pagamento', tipo: 'texto', placeholder: 'Ex.: à vista no Pix ou 3x no boleto' },
          { id: 'incluido', label: 'Está incluído', tipo: 'textarea' },
          { id: 'naoIncluido', label: 'Não está incluído', tipo: 'textarea' },
          { id: 'inicio', label: 'Início previsto', tipo: 'texto', placeholder: 'Ex.: após o primeiro pagamento' },
        ],
      },
      {
        id: 'sobre', titulo: 'Sobre o consultor',
        campos: [{ id: 'sobre', label: 'Apresentação curta', tipo: 'textarea', largo: true }],
      },
    ],
  },
  {
    id: 'contrato',
    titulo: 'Contrato de Prestação de Serviços',
    resumo: 'Contrato gerado com os dados do cliente e da proposta aprovada.',
    etapa: 'clientes', icone: FileSignature, cena: 'contrato', tema: 'amber', impressao: 'contrato',
    secoes: [
      {
        id: 'contratante', titulo: 'Contratante (cliente)',
        campos: [
          { id: 'contratanteNome', label: 'Nome / razão social', tipo: 'texto', fonte: 'empresa.razaoSocial' },
          { id: 'contratanteDoc', label: 'CPF / CNPJ', tipo: 'texto', fonte: 'empresa.cnpj' },
          { id: 'contratanteEndereco', label: 'Endereço', tipo: 'texto', largo: true, fonte: 'empresa.endereco' },
          { id: 'contratanteRepresentante', label: 'Representante legal', tipo: 'texto', fonte: 'empresa.representante' },
          { id: 'contratanteEmail', label: 'E-mail', tipo: 'texto', fonte: 'empresa.email' },
        ],
      },
      {
        id: 'contratada', titulo: 'Contratada (consultoria)',
        campos: [
          { id: 'contratadaNome', label: 'Nome / razão social', tipo: 'texto', fonte: 'consultor.nome' },
          { id: 'contratadaDoc', label: 'CPF / CNPJ', tipo: 'texto' },
          { id: 'contratadaEndereco', label: 'Endereço', tipo: 'texto', largo: true },
          { id: 'contratadaEmail', label: 'E-mail', tipo: 'texto', fonte: 'consultor.email' },
        ],
      },
      {
        id: 'objeto', titulo: 'Objeto, prazo e forma',
        campos: [
          { id: 'objeto', label: 'Tema da consultoria', tipo: 'textarea', largo: true, fonte: 'doc.proposta.desafio' },
          { id: 'prazo', label: 'Prazo estimado', tipo: 'texto', fonte: 'doc.proposta.duracaoTotal' },
          { id: 'inicio', label: 'Início', tipo: 'texto', fonte: 'doc.proposta.inicio' },
          { id: 'modalidade', label: 'Forma de execução', tipo: 'select', opcoes: ['Presencial', 'On-line', 'Híbrida'], fonte: 'doc.proposta.modalidade' },
        ],
      },
      {
        id: 'valor', titulo: 'Valor e pagamento',
        campos: [
          { id: 'valor', label: 'Valor total', tipo: 'moeda', fonte: 'doc.proposta.investimento' },
          { id: 'pagamento', label: 'Forma de pagamento', tipo: 'texto', fonte: 'doc.proposta.formasPagamento' },
          { id: 'multa', label: 'Multa por atraso (%)', tipo: 'numero', placeholder: '2' },
          { id: 'juros', label: 'Juros ao mês (%)', tipo: 'numero', placeholder: '1' },
        ],
      },
      {
        id: 'clausulas', titulo: 'Cláusulas opcionais',
        campos: [
          {
            id: 'opcionais', label: 'Incluir no contrato', tipo: 'checks', largo: true,
            opcoes: ['Confidencialidade', 'Proteção de dados (LGPD)', 'Propriedade dos materiais', 'Rescisão com aviso prévio', 'Sem garantia de resultado financeiro'],
          },
          { id: 'avisoPrevio', label: 'Aviso prévio para rescisão (dias)', tipo: 'numero', placeholder: '15' },
          { id: 'foro', label: 'Foro (cidade/UF)', tipo: 'texto' },
          { id: 'local', label: 'Local da assinatura', tipo: 'texto' },
          { id: 'data', label: 'Data da assinatura', tipo: 'data', fonte: 'hoje' },
        ],
      },
    ],
  },

  // ───────────────────────── 2 · DIAGNÓSTICO ─────────────────────────
  {
    id: 'diagnostico',
    titulo: 'Diagnóstico Estratégico',
    resumo: 'Separa sintoma de causa e monta a matriz de prioridades que vira Plano de Ação.',
    etapa: 'diagnostico', icone: SearchCheck, cena: 'lupa', tema: 'emerald',
    tabelaParaPlano: { campoId: 'matriz', colunaAcao: 'prioridade', colunaArea: 'area', colunaPrioridade: 'urgencia', colunaResponsavel: 'responsavel', colunaPrazo: 'prazo', origem: 'Diagnóstico Estratégico' },
    secoes: [
      identificacao(),
      {
        id: 'dados', titulo: 'O que os dados já mostram',
        ajuda: 'Preenchido com o último diagnóstico e o Plano de Ação deste cliente.',
        campos: [
          { id: 'resumoDiagnostico', label: 'Resumo do último diagnóstico', tipo: 'textarea', largo: true, fonte: 'diag.resumo' },
          { id: 'maturidade', label: 'Nível de maturidade', tipo: 'texto', fonte: 'diag.maturidade' },
          { id: 'areasAvaliadas', label: 'Áreas avaliadas', tipo: 'texto', fonte: 'diag.areas' },
          { id: 'problemasPlano', label: 'Problemas já registrados no Plano', tipo: 'textarea', largo: true, fonte: 'tarefas.problemas' },
        ],
      },
      {
        id: 'problema', titulo: 'Mapa do problema central',
        campos: [
          { id: 'problemaVisivel', label: 'Problema que o cliente enxerga', tipo: 'textarea', fonte: 'doc.onboarding.problema' },
          { id: 'causa', label: 'Causa real (o que o diagnóstico revelou)', tipo: 'textarea' },
          { id: 'sintomas', label: 'Sintomas que comprovam', tipo: 'textarea', largo: true },
          { id: 'custo', label: 'Impacto / custo de não agir', tipo: 'textarea', largo: true },
        ],
      },
      {
        id: 'prioridades', titulo: 'Matriz de prioridades',
        ajuda: 'Cada linha pode ser enviada como tarefa ao Plano de Ação.',
        campos: [
          {
            id: 'matriz', label: 'Prioridades', tipo: 'tabela', largo: true,
            colunas: [
              { id: 'prioridade', label: 'Prioridade / ação', largura: '30%' },
              { id: 'area', label: 'Área', largura: '14%' },
              { id: 'porque', label: 'Por que importa' },
              { id: 'impacto', label: 'Impacto', tipo: 'select', opcoes: NIVEL, largura: '10%' },
              { id: 'urgencia', label: 'Urgência', tipo: 'select', opcoes: PRIORIDADE, largura: '10%' },
              { id: 'responsavel', label: 'Responsável', tipo: 'select', opcoes: RESPONSAVEIS, largura: '13%' },
              { id: 'prazo', label: 'Prazo', tipo: 'data', largura: '12%' },
            ],
            linhasPadrao: [{ prioridade: '', area: '', porque: '', impacto: 'Alto', urgencia: 'Alta', responsavel: 'Consultor / Cliente', prazo: '' }],
          },
        ],
      },
    ],
  },

  // ───────────────────────── 3 · PLANEJAMENTO & EXECUÇÃO ─────────────────────────
  {
    id: 'plano',
    titulo: 'Plano de Ação Personalizado',
    resumo: 'O mapa do projeto: resumo, etapas com prazos, entregáveis e responsabilidades.',
    etapa: 'planejamento', icone: MapIcon, cena: 'documento', tema: 'emerald',
    tabelaParaPlano: { campoId: 'etapas', colunaAcao: 'acao', colunaResponsavel: 'responsavel', colunaPrazo: 'prazo', colunaArea: 'etapa', origem: 'Plano de Ação Personalizado' },
    secoes: [
      identificacao([{ id: 'periodo', label: 'Período do projeto', tipo: 'texto', fonte: 'doc.proposta.duracaoTotal' }]),
      {
        id: 'resumo', titulo: 'Resumo executivo',
        campos: [
          { id: 'situacao', label: 'Situação atual', tipo: 'textarea', fonte: 'doc.diagnostico.causa' },
          { id: 'objetivo', label: 'Objetivo principal', tipo: 'textarea', fonte: 'doc.onboarding.resultado' },
          { id: 'caminho', label: 'Caminho em uma frase', tipo: 'textarea', largo: true },
        ],
      },
      {
        id: 'etapas', titulo: 'Plano por etapa',
        ajuda: 'Use "Enviar ao Plano de Ação" para transformar as linhas em tarefas do quadro Kanban.',
        campos: [
          {
            id: 'etapas', label: 'Ações', tipo: 'tabela', largo: true,
            colunas: [
              { id: 'etapa', label: 'Etapa', tipo: 'select', opcoes: ['Diagnóstico', 'Planejamento', 'Implementação', 'Acompanhamento'], largura: '14%' },
              { id: 'acao', label: 'Ação', largura: '28%' },
              { id: 'objetivo', label: 'Objetivo' },
              { id: 'responsavel', label: 'Responsável', tipo: 'select', opcoes: RESPONSAVEIS, largura: '14%' },
              { id: 'prazo', label: 'Prazo', tipo: 'data', largura: '12%' },
              { id: 'status', label: 'Status', tipo: 'select', opcoes: STATUS, largura: '11%' },
            ],
            linhasPadrao: [
              { etapa: 'Diagnóstico', acao: 'Levantar dados e materiais do negócio', objetivo: 'Conhecer cenário, gargalos e oportunidades', responsavel: 'Consultor / Cliente', prazo: '', status: 'Pendente' },
              { etapa: 'Planejamento', acao: 'Definir prioridades e metas', objetivo: 'Focar nas ações de maior impacto', responsavel: 'Consultor / Cliente', prazo: '', status: 'Pendente' },
              { etapa: 'Implementação', acao: 'Executar as ações aprovadas', objetivo: 'Tirar o plano do papel', responsavel: 'Cliente', prazo: '', status: 'Pendente' },
              { etapa: 'Acompanhamento', acao: 'Medir indicadores e ajustar a rota', objetivo: 'Garantir e registrar o resultado', responsavel: 'Consultor', prazo: '', status: 'Pendente' },
            ],
          },
          {
            id: 'tarefasExistentes', label: 'Tarefas já existentes no Plano de Ação deste cliente', tipo: 'tabela', largo: true, fonte: 'tarefas.tabela',
            colunas: [{ id: 'acao', label: 'Tarefa' }, { id: 'responsavel', label: 'Responsável', largura: '16%' }, { id: 'prazo', label: 'Prazo', largura: '14%' }, { id: 'status', label: 'Status', largura: '14%' }],
          },
        ],
      },
      {
        id: 'responsabilidades', titulo: 'Responsabilidades',
        campos: [
          { id: 'doConsultor', label: 'Cabe à consultoria', tipo: 'textarea' },
          { id: 'doCliente', label: 'Cabe ao cliente', tipo: 'textarea' },
        ],
      },
    ],
  },
  {
    id: 'cronograma',
    titulo: 'Cronograma da Consultoria',
    resumo: 'Fases por semana, tarefas do Plano e encontros da Agenda num só lugar.',
    etapa: 'planejamento', icone: CalendarRange, cena: 'linhaTempo', tema: 'sky',
    secoes: [
      identificacao([{ id: 'inicio', label: 'Início do projeto', tipo: 'data' }]),
      {
        id: 'fases', titulo: 'Fases por semana',
        campos: [
          {
            id: 'fases', label: 'Fases', tipo: 'tabela', largo: true,
            colunas: [
              { id: 'fase', label: 'Fase', largura: '22%' },
              { id: 'semanaInicio', label: 'Semana início', tipo: 'numero', largura: '13%' },
              { id: 'semanaFim', label: 'Semana fim', tipo: 'numero', largura: '13%' },
              { id: 'marco', label: 'Marco / entrega' },
            ],
            linhasPadrao: [
              { fase: 'Diagnóstico', semanaInicio: '1', semanaFim: '1', marco: 'Diagnóstico validado' },
              { fase: 'Planejamento', semanaInicio: '2', semanaFim: '2', marco: 'Plano de ação aprovado' },
              { fase: 'Implementação', semanaInicio: '3', semanaFim: '4', marco: 'Ações em execução' },
              { fase: 'Acompanhamento', semanaInicio: '5', semanaFim: '6', marco: 'Relatório final' },
            ],
          },
        ],
      },
      {
        id: 'conectado', titulo: 'Plano de Ação e Agenda',
        ajuda: 'Atualizado com o Plano de Ação e a Agenda deste cliente.',
        campos: [
          {
            id: 'tarefas', label: 'Tarefas do Plano de Ação', tipo: 'tabela', largo: true, fonte: 'tarefas.tabela',
            colunas: [{ id: 'acao', label: 'Tarefa' }, { id: 'inicio', label: 'Início', largura: '14%' }, { id: 'prazo', label: 'Prazo', largura: '14%' }, { id: 'status', label: 'Status', largura: '14%' }],
          },
          {
            id: 'encontros', label: 'Encontros na Agenda', tipo: 'tabela', largo: true, fonte: 'agenda.tabela',
            colunas: [{ id: 'data', label: 'Data', largura: '14%' }, { id: 'horario', label: 'Horário', largura: '16%' }, { id: 'titulo', label: 'Encontro' }, { id: 'status', label: 'Status', largura: '14%' }],
          },
        ],
      },
    ],
  },
  {
    id: 'ata',
    titulo: 'Ata & Briefing de Reunião',
    resumo: 'Prepare, conduza e registre cada encontro; gera tarefas e agenda o próximo.',
    etapa: 'planejamento', icone: NotebookPen, cena: 'conversa', tema: 'orange',
    tabelaParaPlano: { campoId: 'proximosPassos', colunaAcao: 'acao', colunaResponsavel: 'responsavel', colunaPrazo: 'prazo', origem: 'Ata de Reunião' },
    agendamento: { data: 'proximaData', horaInicio: 'proximaHoraInicio', horaFim: 'proximaHoraFim', titulo: 'Reunião de consultoria', tipo: 'Acompanhamento' },
    secoes: [
      identificacao([
        { id: 'tipoReuniao', label: 'Tipo de reunião', tipo: 'select', opcoes: ['Diagnóstico', 'Alinhamento', 'Execução', 'Acompanhamento', 'Encerramento'] },
        { id: 'participantes', label: 'Participantes', tipo: 'texto', largo: true },
      ]),
      {
        id: 'briefing', titulo: 'Briefing (antes da reunião)',
        campos: [
          { id: 'objetivo', label: 'Objetivo da reunião', tipo: 'textarea' },
          { id: 'decisaoEsperada', label: 'Decisão que precisa sair', tipo: 'textarea' },
          { id: 'pendencias', label: 'Pendências do Plano de Ação', tipo: 'textarea', largo: true, fonte: 'tarefas.pendentes' },
        ],
      },
      {
        id: 'pauta', titulo: 'Pauta',
        campos: [
          {
            id: 'pauta', label: 'Pauta', tipo: 'tabela', largo: true,
            colunas: [{ id: 'topico', label: 'Tópico', largura: '35%' }, { id: 'objetivo', label: 'Objetivo' }, { id: 'tempo', label: 'Tempo', largura: '12%' }],
            linhasPadrao: [
              { topico: 'Abertura e alinhamento', objetivo: 'Relembrar o objetivo do encontro', tempo: '5 min' },
              { topico: 'Andamento das ações', objetivo: 'Ver o que avançou e o que travou', tempo: '15 min' },
              { topico: 'Decisões', objetivo: 'Transformar conversa em definição', tempo: '15 min' },
              { topico: 'Próximos passos', objetivo: 'Ações, responsáveis e prazos', tempo: '10 min' },
            ],
          },
        ],
      },
      {
        id: 'registro', titulo: 'Ata (depois da reunião)',
        campos: [
          { id: 'resumo', label: 'Resumo do que foi discutido', tipo: 'textarea', largo: true },
          {
            id: 'decisoes', label: 'Decisões', tipo: 'tabela', largo: true,
            colunas: [{ id: 'decisao', label: 'Decisão' }, { id: 'responsavel', label: 'Responsável', largura: '20%' }],
            linhasPadrao: [{ decisao: '', responsavel: '' }],
          },
          {
            id: 'proximosPassos', label: 'Próximos passos (podem virar tarefas do Plano)', tipo: 'tabela', largo: true,
            colunas: [{ id: 'acao', label: 'Ação' }, { id: 'responsavel', label: 'Responsável', tipo: 'select', opcoes: RESPONSAVEIS, largura: '20%' }, { id: 'prazo', label: 'Prazo', tipo: 'data', largura: '16%' }],
            linhasPadrao: [{ acao: '', responsavel: 'Cliente', prazo: '' }],
          },
        ],
      },
      {
        id: 'proxima', titulo: 'Próxima reunião (vai para a Agenda)',
        campos: [
          { id: 'proximaData', label: 'Data', tipo: 'data' },
          { id: 'proximaHoraInicio', label: 'Hora início', tipo: 'hora' },
          { id: 'proximaHoraFim', label: 'Hora fim', tipo: 'hora' },
        ],
      },
    ],
  },

  // ───────────────────────── 4 · ACOMPANHAMENTO & RESULTADOS ─────────────────────────
  {
    id: 'indicadores',
    titulo: 'Indicadores de Sucesso',
    resumo: 'Linha de base, metas e evolução, com o progresso real do Plano de Ação.',
    etapa: 'resultados', icone: Target, cena: 'alvo', tema: 'rose',
    secoes: [
      identificacao(),
      {
        id: 'progresso', titulo: 'Progresso registrado no app',
        campos: [
          { id: 'progressoPlano', label: 'Plano de Ação', tipo: 'texto', largo: true, fonte: 'tarefas.progresso' },
          { id: 'maturidade', label: 'Maturidade (último diagnóstico)', tipo: 'texto', fonte: 'diag.maturidade' },
        ],
      },
      {
        id: 'metas', titulo: 'Indicadores acompanhados',
        campos: [
          { id: 'principal', label: 'Indicador principal de sucesso', tipo: 'texto', largo: true },
          {
            id: 'indicadores', label: 'Indicadores', tipo: 'tabela', largo: true, fonte: 'doc.onboarding.indicadores',
            colunas: [
              { id: 'indicador', label: 'Indicador', largura: '24%' },
              { id: 'base', label: 'Antes (linha de base)' },
              { id: 'metaMinima', label: 'Meta mínima' },
              { id: 'metaIdeal', label: 'Meta ideal' },
              { id: 'atual', label: 'Atual' },
              { id: 'situacao', label: 'Situação', tipo: 'select', opcoes: ['Abaixo', 'No caminho', 'Atingida'], largura: '12%' },
            ],
          },
          { id: 'analise', label: 'Leitura do consultor', tipo: 'textarea', largo: true },
        ],
      },
    ],
  },
  {
    id: 'checklist',
    titulo: 'Checklist de Entrega',
    resumo: 'Confere se tudo foi entregue antes de encerrar, lançar no FOCO e emitir a nota.',
    etapa: 'resultados', icone: ListChecks, cena: 'checklist', tema: 'teal',
    secoes: [
      identificacao(),
      {
        id: 'automatico', titulo: 'Conferência automática',
        ajuda: 'Calculado a partir dos diagnósticos, do Plano de Ação, da Agenda e das outras ferramentas.',
        campos: [{ id: 'conferencia', label: 'Situação do projeto', tipo: 'textarea', largo: true, fonte: 'checklist.auto' }],
      },
      {
        id: 'entregas', titulo: 'Entregas ao cliente',
        campos: [
          {
            id: 'entregues', label: 'Itens entregues', tipo: 'checks', largo: true,
            opcoes: ['Diagnóstico apresentado', 'Plano de ação entregue', 'Ferramentas de gestão implantadas', 'Treinamento realizado', 'Atas enviadas', 'Relatório final entregue', 'Indicadores medidos', 'Próximos passos combinados'],
          },
          {
            id: 'encerramento', label: 'Encerramento', tipo: 'checks', largo: true,
            opcoes: ['Aceite do cliente', 'Pesquisa de satisfação', 'Depoimento / indicação', 'Lançado no FOCO', 'Nota fiscal emitida'],
          },
          { id: 'dataEncerramento', label: 'Data de encerramento', tipo: 'data' },
          { id: 'observacoes', label: 'Observações', tipo: 'textarea', largo: true },
        ],
      },
    ],
  },
];

export const ferramentaPorId = (id: string) => FERRAMENTAS.find(f => f.id === id);
export const ferramentasDaEtapa = (etapa: string) => FERRAMENTAS.filter(f => f.etapa === etapa);
