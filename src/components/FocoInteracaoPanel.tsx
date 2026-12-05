import { useEffect, useId, useRef, useState } from 'react';
import { doc, getDoc, setDoc } from 'firebase/firestore';
import { auth, db } from '../firebase';
import { isAtividadeNoRelatorio } from '../lib/domain/planoAcao';
import type { Diagnostico, Empresa } from '../types/domain';

interface FocoInteracaoPanelProps {
  usuarioId: string;
  tipoNegocio: string;
  empresas: Empresa[];
  atendimentos: Diagnostico[];
  atendimentoInicial?: string;
  descreverAtendimento: (atendimento: Diagnostico) => string;
}

const pedidoLeitura = 'Leia o Lote preparado para o FOCO na aba aberta do Consultor Pro, na aba FOCO do menu lateral. Mostre os clientes, as consultorias e as atividades com suas respectivas durações. Aguarde minha confirmação antes de iniciar qualquer lançamento no FOCO.';

const formulariosFoco = [
  {
    titulo: 'Interação (Padrão)',
    campos: [
      ['sebrae', 'Sebrae'],
      ['unidadeOrganizacional', 'Unidade Organizacional'],
      ['canalAtendimento', 'Canal de Atendimento'],
      ['projeto', 'Projeto'],
      ['acao', 'Ação'],
    ],
  },
  {
    titulo: 'Protocolo e classificação',
    campos: [
      ['sebraeProtocolo', 'Sebrae (Protocolo)'],
      ['microtema', 'Microtema'],
      ['instrumento', 'Instrumento'],
      ['tema', 'Tema'],
      ['subtema', 'Subtema'],
    ],
  },
] as const;

const camposFoco = [...formulariosFoco[0].campos, ...formulariosFoco[1].campos];
type CampoFoco = typeof camposFoco[number][0];

const opcoesFoco: Partial<Record<CampoFoco, readonly string[]>> = {
  sebrae: ['SEBRAE - CEARÁ'],
  unidadeOrganizacional: ['Atendimento Itapipoca (Regional Oeste)'],
  canalAtendimento: [
    'Agência Fixa', 'Agência itinerante/temporária', 'Aplicativos', 'Chat', 'Email',
    'Espaço Sebrae', 'Mensagem Instantânea', 'Ponto de Parceiro', 'Porta a Porta',
    'Portal', 'Redes sociais', 'Sala do Empreendedor', 'Telefone', 'Totens', 'Vídeochamada',
  ],
  projeto: ['A.N - Qualificação e Renda', 'R.A - Regional Oeste'],
  acao: ['Consultorias Gerenciais', 'Intervenção'],
  sebraeProtocolo: ['SEBRAE - CEARÁ'],
  instrumento: ['Consultoria Presencial'],
  tema: ['Finanças'],
  subtema: ['Gestão Financeira'],
};

const cnpjCredenciadaIg = '17586301000141';
const nomeCredenciadaIg = /IG\s+Consultoria\s+Empresarial\s+e\s+Associados\s+Ltda\.?/gi;

function removerDadosCredenciada(valor: string) {
  return valor.replace(nomeCredenciadaIg, '').replace(/17[.\s]*586[.\s]*301[/\s]*0001[-\s]*41/g, '').trim();
}

function prepararAtendimento(atendimento: Diagnostico, empresa: Empresa | undefined, incluirDocumentos: boolean) {
  const dados = atendimento.dadosConsultoria;
  const nomes = [...new Set(
    [empresa?.razaoSocial, empresa?.nomeFantasia, empresa?.nome, dados?.razaoSocial, atendimento.nomeEmpresa]
      .map((nome) => nome && removerDadosCredenciada(nome))
      .filter((nome): nome is string => Boolean(nome)),
  )];
  const cpf = empresa?.cpfRepresentante?.trim();
  const cnpj = [empresa?.cnpj, dados?.cnpj]
    .map((valor) => valor?.trim())
    .find((valor) => valor && valor.replace(/\D/g, '') !== cnpjCredenciadaIg);
  const cronograma = (atendimento.cronograma ?? []).filter((atividade) => atividade?.nome?.trim() || atividade?.descricao?.trim());
  const atividades = cronograma.filter(isAtividadeNoRelatorio);
  return {
    cliente: { nomes, ...(incluirDocumentos ? { cpfRepresentante: cpf, cnpj } : {}) },
    consultoria: {
      periodo: dados?.periodoConsultoria,
      area: dados?.areaConsultoria,
    },
    todasAtividadesNoLote: atividades.length === cronograma.length,
    atividades: atividades.map((atividade) => ({
      assunto: atividade.nome,
      descricao: atividade.descricao,
      duracao: atividade.cargaHoraria,
      inicio: atividade.dataInicio,
      fim: atividade.dataFim,
      horaInicio: atividade.horaInicio,
      horaFim: atividade.horaFim,
    })),
  };
}

export function FocoInteracaoPanel({ usuarioId, tipoNegocio, empresas, atendimentos, atendimentoInicial, descreverAtendimento }: FocoInteracaoPanelProps) {
  const idOpcoes = useId();
  const [selecionados, setSelecionados] = useState<string[] | null>(null);
  const [busca, setBusca] = useState('');
  const [incluirDocumentos, setIncluirDocumentos] = useState(false);
  const chaveFormulario = `consultor-pro:foco:formulario:${JSON.stringify([usuarioId, tipoNegocio])}`;
  const [camposInteracao, setCamposInteracao] = useState<Partial<Record<CampoFoco, string>>>(() => {
    const campos: Partial<Record<CampoFoco, string>> = {
      sebrae: 'SEBRAE - CEARÁ',
      sebraeProtocolo: 'SEBRAE - CEARÁ',
      canalAtendimento: 'Ponto de Parceiro',
      projeto: 'A.N - Qualificação e Renda',
      acao: 'Consultorias Gerenciais',
    };
    try {
      const salvos = JSON.parse(localStorage.getItem(chaveFormulario) ?? 'null');
      for (const [chave] of camposFoco) {
        if (typeof salvos?.[chave] === 'string') campos[chave] = salvos[chave];
      }
    } catch {
      // Os valores padrão continuam disponíveis se o armazenamento estiver indisponível.
    }
    return campos;
  });
  const [statusFormulario, setStatusFormulario] = useState('');
  const [statusCopia, setStatusCopia] = useState('');
  const [salvandoFormulario, setSalvandoFormulario] = useState(false);
  const editado = useRef(false);
  const uid = auth.currentUser?.uid;
  const chaveTipo = tipoNegocio.trim().toLocaleLowerCase('pt-BR');
  const chaveNuvem = chaveTipo ? `tipo:${chaveTipo}` : 'geral';

  useEffect(() => {
    if (!uid) return;
    let ativo = true;
    void getDoc(doc(db, 'users', uid)).then((snapshot) => {
      const salvo = snapshot.data()?.formulariosFoco?.[chaveNuvem];
      if (!ativo || editado.current || !salvo) return;

      const campos: Partial<Record<CampoFoco, string>> = {};
      for (const [chave] of camposFoco) {
        if (typeof salvo[chave] === 'string') campos[chave] = salvo[chave];
      }
      setCamposInteracao(campos);
      try {
        localStorage.setItem(chaveFormulario, JSON.stringify(campos));
      } catch {
        // A cópia da conta já está disponível no formulário.
      }
      setStatusFormulario('Dados carregados da sua conta.');
    }).catch(() => {
      if (ativo && !editado.current) setStatusFormulario('Não foi possível carregar da conta. Confira a cópia deste navegador.');
    });
    return () => { ativo = false; };
  }, [uid, chaveNuvem, chaveFormulario]);

  async function salvarFormulario() {
    editado.current = true;
    let salvouLocalmente = false;
    try {
      localStorage.setItem(chaveFormulario, JSON.stringify(camposInteracao));
      salvouLocalmente = true;
    } catch {
      // O salvamento na conta pode funcionar mesmo sem armazenamento local.
    }
    if (!uid) {
      setStatusFormulario(salvouLocalmente ? 'Dados salvos neste navegador.' : 'Não foi possível salvar os dados.');
      return;
    }
    setSalvandoFormulario(true);
    setStatusFormulario('Salvando na sua conta…');
    try {
      await setDoc(doc(db, 'users', uid), { formulariosFoco: { [chaveNuvem]: camposInteracao } }, { merge: true });
      setStatusFormulario('Dados salvos na sua conta para este tipo de negócio.');
    } catch {
      setStatusFormulario(salvouLocalmente
        ? 'Dados salvos neste navegador. Não foi possível sincronizar com a sua conta.'
        : 'Não foi possível salvar os dados.');
    } finally {
      setSalvandoFormulario(false);
    }
  }


  const ids = selecionados ?? (atendimentoInicial ? [atendimentoInicial] : []);
  const empresasPorId = new Map(empresas.map((empresa) => [empresa.id, empresa]));
  const normalizar = (texto: string) => texto.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().trim();
  const termo = normalizar(busca);
  const documento = /^[\d.\s/-]+$/.test(termo) ? termo.replace(/\D/g, '') : '';
  const registros = atendimentos.map((atendimento) => {
    const empresa = empresasPorId.get(atendimento.empresaId);
    const dados = prepararAtendimento(atendimento, empresa, incluirDocumentos);
    const rotulo = descreverAtendimento(atendimento);
    const corresponde = !termo || [rotulo, ...dados.cliente.nomes].some((nome) => normalizar(nome).includes(termo)) ||
      Boolean(documento && [empresa?.cpfRepresentante, empresa?.cnpj, atendimento.dadosConsultoria?.cnpj]
        .some((valor) => valor?.replace(/\D/g, '').includes(documento)));
    return { atendimento, dados, rotulo, corresponde };
  });
  const visiveis = registros.filter((registro) => registro.corresponde);
  const marcados = registros.filter(({ atendimento }) => ids.includes(atendimento.id));
  const semDados = marcados.filter(({ dados }) => !dados.atividades.length ||
    (!dados.cliente.nomes.length && !dados.cliente.cpfRepresentante && !dados.cliente.cnpj));
  const totalClientes = new Set(marcados.map(({ atendimento }) => atendimento.empresaId || atendimento.id)).size;
  const totalAtividades = marcados.reduce((total, { dados }) => total + dados.atividades.length, 0);
  const foco = Object.fromEntries(
    camposFoco.map(([chave]) => [chave, camposInteracao[chave]?.trim() ?? '']),
  );
  const jsonLote = JSON.stringify(
    marcados.map(({ dados }) => ({ ...dados, foco })),
    (_chave, valor) => typeof valor === 'string' ? removerDadosCredenciada(valor) : valor,
    2,
  );

  const tarefa = [
    'Acesse a página do FOCO (https://sebraecrm.my.salesforce.com/) no Chrome. Use a sessão autorizada. Se o FOCO pedir login, aguarde que eu entre.',
    'Processe cada consultoria separadamente. Localize o cliente pelo CPF ou CNPJ dele no lote e confirme a consultoria correspondente. Se faltar o documento ou houver ambiguidade, peça confirmação.',
    'Após minha confirmação, inclua no FOCO as interações relacionadas no texto deste lote para o cliente e a consultoria identificados.',
    'Use uma Nova interação por atividade e respeite a duração indicada. Confirme os horários ou campos obrigatórios ausentes antes de salvar. Confira registros existentes para evitar duplicidade.',
    'Após salvar, verifique o número de cada interação e confirme que o status foi alterado para Concluído.',
    'Para cada consultoria, altere o status para Em aprovação somente após confirmar todas as interações da consultoria salvas e Concluídas. Havendo atividade omitida ou falha, mantenha o status até verificar todos os registros.',
    'Ao final, informe o número e o status de cada interação e o status de cada consultoria.',
    'Use os campos do objeto foco nas telas de interação e protocolo. Mantenha Projeto da interação e consultoria do relatório como campos distintos. Confirme qualquer valor obrigatório que estiver em branco.',
    jsonLote,
  ].join('\n\n');

  async function copiarInstrucao(destino: 'ChatGPT Work' | 'Claude') {
    try {
      await navigator.clipboard.writeText(pedidoLeitura);
      setStatusCopia(`Instrução copiada. Abra o painel do ${destino} pelo ícone da extensão no Chrome e cole a instrução.`);
    } catch {
      setStatusCopia('Abra Instrução para copiar manualmente e selecione o texto.');
    }
  }

  async function copiarLote(formato: 'completo' | 'json') {
    const completo = formato === 'completo';
    try {
      await navigator.clipboard.writeText(completo ? tarefa : jsonLote);
      setStatusCopia(completo ? 'Lote completo copiado.' : 'JSON do lote copiado.');
    } catch {
      setStatusCopia(completo
        ? 'Selecione o texto em Lote preparado para o FOCO e copie manualmente.'
        : 'Abra o JSON para a extensão e copie o texto manualmente.');
    }
  }

  return (
    <details open className="rounded-xl border border-slate-300 bg-white p-4 text-sm text-slate-800 print:hidden">
      <summary className="cursor-pointer font-semibold text-blue-800">FOCO · Interações com IA</summary>
      <div className="mt-3 space-y-3">
        <label className="block">Buscar cliente por nome, CPF ou CNPJ
          <input type="search" value={busca} onChange={(event) => setBusca(event.target.value)}
            className="mt-1 block w-full rounded-lg border border-slate-300 p-2" />
        </label>
        <div className="flex flex-wrap gap-3">
          <button type="button" className="text-blue-800 underline" disabled={!visiveis.length}
            onClick={() => setSelecionados([...new Set([...ids, ...visiveis.map(({ atendimento }) => atendimento.id)])])}>
            Selecionar resultados
          </button>
          <button type="button" className="text-blue-800 underline" disabled={!marcados.length}
            onClick={() => setSelecionados([])}>Limpar seleção</button>
        </div>
        <fieldset className="max-h-60 space-y-2 overflow-y-auto rounded-lg border border-slate-300 p-3">
          <legend className="px-1 font-semibold">Atendimentos para lançar</legend>
          {!visiveis.length && <p>Nenhum atendimento encontrado.</p>}
          {visiveis.map(({ atendimento, dados, rotulo }) => (
            <label key={atendimento.id} className="flex items-start gap-2">
              <input type="checkbox" checked={ids.includes(atendimento.id)}
                onChange={(event) => setSelecionados(event.target.checked
                  ? [...ids, atendimento.id] : ids.filter((id) => id !== atendimento.id))} />
              <span>{rotulo} · {dados.atividades.length} atividade(s)</span>
            </label>
          ))}
        </fieldset>
        <section aria-label="Dados da interação no FOCO" className="space-y-2">
          <h3 className="font-semibold">Dados da interação no FOCO</h3>
          <p className="text-slate-600">Os valores preenchidos serão incluídos em todos os atendimentos selecionados.</p>
          <p className="text-slate-600">
            {tipoNegocio ? `Dados de ${tipoNegocio}` : 'Dados gerais · Selecione um tipo no cabeçalho para salvar separadamente.'}
          </p>
          {statusFormulario && <p role="status">{statusFormulario}</p>}
          <div className="grid gap-4 md:grid-cols-2">
            {formulariosFoco.map(({ titulo, campos }) => (
              <fieldset key={titulo} className="min-w-0 space-y-3 rounded-lg border border-slate-300 p-4">
                <legend className="px-1 font-semibold">{titulo}</legend>
                {campos.map(([chave, rotulo]) => (
                  <label key={chave} className="block">
                    {rotulo}
                    <input
                      type="text"
                      disabled={salvandoFormulario}
                      list={opcoesFoco[chave] ? `${idOpcoes}-${chave}` : undefined}
                      value={camposInteracao[chave] ?? ''}
                      placeholder={chave === 'unidadeOrganizacional' ? 'Unidade de Articulação Institucional e de Polít…' : undefined}
                      onChange={(event) => {
                        editado.current = true;
                        const valor = event.target.value;
                        const atualizados = { ...camposInteracao, [chave]: valor };
                        setCamposInteracao(atualizados);
                        try {
                          localStorage.setItem(chaveFormulario, JSON.stringify(atualizados));
                          setStatusFormulario('Dados salvos neste navegador.');
                        } catch {
                          setStatusFormulario('O navegador não conseguiu salvar os dados.');
                        }
                        setStatusCopia('');
                      }}
                      className="mt-1 block w-full rounded-lg border border-slate-300 p-2"
                    />
                    {chave === 'unidadeOrganizacional' && (
                      <span className="mt-1 block text-xs text-slate-600">Informe o nome completo conforme aparece no FOCO.</span>
                    )}
                    {opcoesFoco[chave] && (
                      <datalist id={`${idOpcoes}-${chave}`}>
                        {opcoesFoco[chave].map((opcao) => <option key={opcao} value={opcao} />)}
                      </datalist>
                    )}
                  </label>
                ))}
              </fieldset>
            ))}
          </div>
          <button type="button" onClick={() => void salvarFormulario()} disabled={salvandoFormulario}
            className="rounded-lg bg-blue-700 px-4 py-2 font-semibold text-white disabled:opacity-50">
            Salvar por tipo de negócio
          </button>
        </section>
        <p role="status">{totalClientes} cliente(s), {marcados.length} atendimento(s), {totalAtividades} atividade(s) no lote.</p>
        <label className="flex items-center gap-2">
          <input type="checkbox" checked={incluirDocumentos}
            onChange={(event) => setIncluirDocumentos(event.target.checked)} />
          Incluir CPF e CNPJ no lote compartilhado com a IA
        </label>
        {semDados.length > 0 && (
          <p>Revise a seleção. Há atendimentos sem identificação do cliente ou sem atividades concluídas no relatório: {semDados.map(({ rotulo }) => rotulo).join('; ')}.</p>
        )}
        {marcados.length > 0 && !semDados.length && (
          <>
            <h3 className="font-semibold">Lote preparado para o FOCO</h3>
            <pre tabIndex={0} className="max-h-80 overflow-auto whitespace-pre-wrap break-words rounded-lg border border-slate-300 p-3">{tarefa}</pre>
            <div className="flex flex-wrap gap-2">
              <button type="button" onClick={() => void copiarLote('completo')}
                className="rounded-lg border border-blue-700 px-4 py-2 font-semibold text-blue-800">
                Copiar lote para a extensão
              </button>
              <button type="button" onClick={() => void copiarInstrucao('ChatGPT Work')}
                className="rounded-lg bg-blue-700 px-4 py-2 font-semibold text-white">
                Copiar instrução para o ChatGPT Work
              </button>
              <button type="button" onClick={() => void copiarInstrucao('Claude')}
                className="rounded-lg border border-blue-700 px-4 py-2 font-semibold text-blue-800">
                Copiar instrução para o Claude
              </button>
              <a className="rounded-lg border border-blue-700 px-4 py-2 font-semibold text-blue-800"
                href="https://sebraecrm.my.salesforce.com/" target="_blank" rel="noopener noreferrer">Abrir FOCO</a>
            </div>
            {statusCopia && <p role="status">{statusCopia}</p>}
            <details>
              <summary className="cursor-pointer font-medium">JSON para a extensão</summary>
              <button type="button" onClick={() => void copiarLote('json')}
                className="mt-2 rounded-lg border border-slate-300 px-3 py-2 font-semibold text-slate-800">
                Copiar somente JSON
              </button>
              <textarea readOnly value={jsonLote} rows={8} aria-label="Lote JSON para a extensão"
                onFocus={(event) => event.currentTarget.select()}
                className="mt-2 w-full rounded-lg border border-slate-300 p-2 font-mono text-xs" />
            </details>
            <p>Mantenha esta aba aberta. Abra a extensão pela barra do Chrome, cole a instrução e autorize a leitura desta aba quando solicitado.</p>
            <details>
              <summary className="cursor-pointer font-medium">Instrução para copiar manualmente</summary>
              <p className="mt-2 select-all">{pedidoLeitura}</p>
            </details>
          </>
        )}
      </div>
    </details>
  );
}
