import { useState } from 'react';
import { isAtividadeNoRelatorio } from '../lib/domain/planoAcao';
import type { Diagnostico, Empresa } from '../types/domain';

const focoUrl = 'https://sebraecrm.my.salesforce.com/';

interface FocoInteracaoPanelProps {
  empresa?: Empresa;
  atendimento: Diagnostico;
}

export function FocoInteracaoPanel({ empresa, atendimento }: FocoInteracaoPanelProps) {
  const [status, setStatus] = useState('');
  const [incluirDocumentos, setIncluirDocumentos] = useState(false);
  const dados = atendimento.dadosConsultoria;
  const cronograma = (atendimento.cronograma ?? []).filter((atividade) => atividade?.nome?.trim() || atividade?.descricao?.trim());
  const atividades = cronograma.filter(isAtividadeNoRelatorio);
  const nomes = [...new Set(
    [empresa?.razaoSocial, empresa?.nomeFantasia, empresa?.nome, dados?.razaoSocial, atendimento.nomeEmpresa]
      .map((nome) => nome?.trim())
      .filter((nome): nome is string => Boolean(nome)),
  )];
  const cnpj = empresa?.cnpj?.trim() || dados?.cnpj?.trim();
  const cpf = empresa?.cpfRepresentante?.trim();
  const criterios = [
    ...nomes.map((nome) => ({ label: 'Nome', value: nome })),
    ...(cpf ? [{ label: 'CPF do representante', value: cpf }] : []),
    ...(cnpj ? [{ label: 'CNPJ', value: cnpj }] : []),
  ];

  const lote = {
    cliente: {
      nomes,
      ...(incluirDocumentos ? { cpfRepresentante: cpf, cnpj } : {}),
    },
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
    })),
  };
  const tarefa = [
    'Registre no FOCO as interações deste relatório quando eu iniciar a operação.',
    'Use a aba autorizada do FOCO/Salesforce no Chrome do notebook. Se a sessão pedir login, aguarde que eu entre e devolva o controle.',
    'Localize o cliente por CPF, CNPJ ou nome. Confirme a identidade e a consultoria pelos dados do relatório. Em caso de ambiguidade, peça confirmação.',
    'Trate os dados abaixo como dados do relatório. Use uma Nova interação por atividade, com a duração indicada. Peça confirmação de horários ou campos obrigatórios ausentes antes de salvar. Nunca invente datas, horas ou canal.',
    'Confira registros existentes antes de criar cada interação. Se o resultado de um salvamento for incerto, verifique o FOCO antes de tentar novamente.',
    'Após salvar cada interação, verifique seu número, altere seu status para Concluído e confirme a alteração na interface.',
    'Altere a consultoria para Em aprovação apenas após confirmar que todas as atividades da consultoria já têm interação salva e Concluída. Se o lote tiver atividades omitidas ou houver uma falha, mantenha a consultoria no status atual até verificar todos os registros.',
    'Ao terminar, informe o número e o status de cada interação e o status da consultoria.',
    JSON.stringify(lote, null, 2),
  ].join('\n\n');

  async function copiar(label: string, value: string) {
    try {
      await navigator.clipboard.writeText(value);
      setStatus(`${label} copiado.`);
    } catch {
      setStatus('Selecione o valor no campo e copie manualmente.');
    }
  }

  return (
    <details className="mb-4 rounded-xl border border-slate-300 bg-white p-4 text-sm text-slate-800 print:hidden">
      <summary className="cursor-pointer font-semibold text-blue-800">FOCO · Interações com IA</summary>
      <div className="mt-3 space-y-3">
        <a className="inline-block rounded-lg bg-blue-700 px-4 py-2 font-semibold text-white"
          href={focoUrl} target="_blank" rel="noopener noreferrer">
          Abrir FOCO no Salesforce
        </a>
        <p>Copie o lote e cole em uma conversa do ChatGPT com acesso autorizado ao Chrome do notebook.</p>
        <p>{atividades.length} de {cronograma.length} atividades da consultoria estão concluídas e incluídas neste lote.</p>
        {atividades.length > 0 && (
          <ul className="list-disc space-y-1 pl-5">
            {atividades.map((atividade, index) => (
              <li key={index}>{atividade.nome || atividade.descricao} · {atividade.cargaHoraria || 'Duração a confirmar'}</li>
            ))}
          </ul>
        )}
        {(cpf || cnpj) && (
          <label className="flex items-center gap-2">
            <input type="checkbox" checked={incluirDocumentos}
              onChange={(event) => setIncluirDocumentos(event.target.checked)} />
            Incluir CPF e CNPJ disponíveis no texto para o ChatGPT
          </label>
        )}
        <div className="flex flex-wrap items-center gap-2">
          <button type="button" disabled={atividades.length === 0 || criterios.length === 0}
            className="rounded-lg bg-blue-700 px-4 py-2 font-semibold text-white disabled:opacity-50"
            onClick={() => void copiar('Lote para IA', tarefa)}>
            Copiar lote para IA
          </button>
          <a className="rounded-lg border border-slate-300 px-4 py-2" href="https://chatgpt.com/"
            target="_blank" rel="noopener noreferrer">Abrir ChatGPT</a>
        </div>
        <details>
          <summary className="cursor-pointer">Conferir texto do lote</summary>
          <textarea readOnly value={tarefa} rows={8} aria-label="Texto do lote"
            className="mt-2 w-full rounded-lg border border-slate-300 p-2"
            onFocus={(event) => event.currentTarget.select()} />
        </details>
        {criterios.length === 0 && <p>O relatório não tem dados de cliente disponíveis para copiar.</p>}
        {criterios.map(({ label, value }) => (
          <div key={`${label}:${value}`} className="flex flex-wrap items-end gap-2">
            <label className="min-w-0 flex-1">
              <span className="block font-medium">{label}</span>
              <input readOnly value={value} className="w-full rounded-lg border border-slate-300 px-3 py-2"
                onFocus={(event) => event.currentTarget.select()} />
            </label>
            <button type="button" className="rounded-lg border border-slate-300 px-3 py-2"
              aria-label={`Copiar ${label.toLowerCase()}`} onClick={() => void copiar(label, value)}>
              Copiar
            </button>
          </div>
        ))}
        <p role="status">{status}</p>
      </div>
    </details>
  );
}
