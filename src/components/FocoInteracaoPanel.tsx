import { useState } from 'react';
import { isAtividadeNoRelatorio } from '../lib/domain/planoAcao';
import type { Diagnostico, Empresa } from '../types/domain';

interface FocoInteracaoPanelProps {
  empresas: Empresa[];
  atendimentos: Diagnostico[];
  atendimentoInicial?: string;
  descreverAtendimento: (atendimento: Diagnostico) => string;
}

const pedidoLeitura = 'Leia o Lote preparado para o FOCO na aba aberta do Consultor Pro, em Relatórios → FOCO · Interações com IA. Mostre os clientes, as consultorias e as atividades com suas respectivas durações. Aguarde minha confirmação antes de iniciar qualquer lançamento no FOCO.';
const linkChatGPT = `https://chatgpt.com/?q=${encodeURIComponent(pedidoLeitura)}`;

function prepararAtendimento(atendimento: Diagnostico, empresa: Empresa | undefined, incluirDocumentos: boolean) {
  const dados = atendimento.dadosConsultoria;
  const nomes = [...new Set(
    [empresa?.razaoSocial, empresa?.nomeFantasia, empresa?.nome, dados?.razaoSocial, atendimento.nomeEmpresa]
      .map((nome) => nome?.trim())
      .filter((nome): nome is string => Boolean(nome)),
  )];
  const cpf = empresa?.cpfRepresentante?.trim();
  const cnpj = empresa?.cnpj?.trim() || dados?.cnpj?.trim();
  const cronograma = (atendimento.cronograma ?? []).filter((atividade) => atividade?.nome?.trim() || atividade?.descricao?.trim());
  const atividades = cronograma.filter(isAtividadeNoRelatorio);
  return {
    cliente: { nomes, ...(incluirDocumentos ? { cpfRepresentante: cpf, cnpj } : {}) },
    consultoria: {
      projeto: atendimento.nomeProjeto || atendimento.nome,
      codigoSgf: dados?.codigoSgf,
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

export function FocoInteracaoPanel({ empresas, atendimentos, atendimentoInicial, descreverAtendimento }: FocoInteracaoPanelProps) {
  const [selecionados, setSelecionados] = useState<string[] | null>(null);
  const [busca, setBusca] = useState('');
  const [incluirDocumentos, setIncluirDocumentos] = useState(false);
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
  const tarefa = [
    'Processe cada consultoria separadamente após minha confirmação. Use a sessão autorizada do FOCO no Chrome. Se for necessário login, aguarde que eu entre.',
    'Localize o cliente por CPF, CNPJ ou nome e confirme a consultoria pelos dados do relatório. Peça confirmação se houver ambiguidade.',
    'Use uma Nova interação por atividade e respeite a duração indicada. Confirme os horários ou campos obrigatórios ausentes antes de salvar. Confira registros existentes para evitar duplicidade.',
    'Após salvar, verifique o número de cada interação e confirme que o status foi alterado para Concluído.',
    'Para cada consultoria, altere o status para Em aprovação somente após confirmar todas as interações da consultoria salvas e Concluídas. Havendo atividade omitida ou falha, mantenha o status até verificar todos os registros.',
    'Ao final, informe o número e o status de cada interação e o status de cada consultoria.',
    JSON.stringify(marcados.map(({ dados }) => dados), null, 2),
  ].join('\n\n');

  return (
    <details className="rounded-xl border border-slate-300 bg-white p-4 text-sm text-slate-800 print:hidden">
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
              <a className="rounded-lg bg-blue-700 px-4 py-2 font-semibold text-white"
                href={linkChatGPT} target="_blank" rel="noopener noreferrer">Abrir ChatGPT para ler o lote</a>
              <a className="rounded-lg border border-blue-700 px-4 py-2 font-semibold text-blue-800"
                href="https://claude.ai/new" target="_blank" rel="noopener noreferrer">Abrir Claude para ler o lote</a>
              <a className="rounded-lg border border-blue-700 px-4 py-2 font-semibold text-blue-800"
                href="https://sebraecrm.my.salesforce.com/" target="_blank" rel="noopener noreferrer">Abrir FOCO</a>
            </div>
            <p>Mantenha esta aba aberta. Na IA escolhida, autorize o acesso à aba do Consultor Pro para ler o lote.</p>
            <details>
              <summary className="cursor-pointer font-medium">Pedido de leitura para o Claude</summary>
              <p className="mt-2 select-all">{pedidoLeitura}</p>
            </details>
          </>
        )}
      </div>
    </details>
  );
}
