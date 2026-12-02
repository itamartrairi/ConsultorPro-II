/**
 * Regras de agenda dos atendimentos:
 *  - nenhum atendimento pode cair num domingo;
 *  - o consultor não pode ter dois atendimentos no mesmo dia com horários que se cruzam
 *    (vale para clientes diferentes e para o mesmo cliente).
 *
 * Funções puras (sem React, sem Firestore) para serem usadas na Agenda, no Relatório de
 * Consultoria, na aplicação de modelos e na importação da planilha de atendimentos.
 */

export interface Agendamento {
  id?: string;
  /** Data no formato YYYY-MM-DD */
  data: string;
  /** Hora no formato HH:MM */
  horaInicio: string;
  /** Hora no formato HH:MM */
  horaFim: string;
  status?: string;
  titulo?: string;
  empresaId?: string | null;
  /** Nome do cliente, usado só nas mensagens */
  cliente?: string;
}

const DIAS = ['domingo', 'segunda-feira', 'terça-feira', 'quarta-feira', 'quinta-feira', 'sexta-feira', 'sábado'];

/** Converte YYYY-MM-DD (ou ISO com hora) numa data local ao meio-dia, sem efeito de fuso. */
export function parseDataLocal(data: string): Date | null {
  const m = String(data || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!m) return null;
  const d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), 12, 0, 0);
  return isNaN(d.getTime()) ? null : d;
}

export function formatarDataISO(d: Date): string {
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, '0');
  const dia = String(d.getDate()).padStart(2, '0');
  return `${y}-${m}-${dia}`;
}

export function formatarDataBR(data: string): string {
  const d = parseDataLocal(data);
  if (!d) return data;
  return `${String(d.getDate()).padStart(2, '0')}/${String(d.getMonth() + 1).padStart(2, '0')}/${d.getFullYear()}`;
}

export function nomeDoDia(data: string): string {
  const d = parseDataLocal(data);
  return d ? DIAS[d.getDay()] : '';
}

export function ehDomingo(data: string): boolean {
  const d = parseDataLocal(data);
  return !!d && d.getDay() === 0;
}

/** Se a data cair num domingo, devolve a segunda-feira seguinte; senão, a própria data. */
export function ajustarParaDiaDeAtendimento(data: string): string {
  const d = parseDataLocal(data);
  if (!d) return data;
  if (d.getDay() === 0) d.setDate(d.getDate() + 1);
  return formatarDataISO(d);
}

/** Converte HH:MM em minutos desde 00:00. Devolve NaN se o formato for inválido. */
export function horaParaMinutos(hora: string): number {
  const m = String(hora || '').trim().match(/^(\d{1,2}):(\d{2})/);
  if (!m) return NaN;
  const h = Number(m[1]);
  const min = Number(m[2]);
  if (h > 23 || min > 59) return NaN;
  return h * 60 + min;
}

/** Dois intervalos se cruzam quando um começa antes do outro terminar (encostar não conta). */
export function horariosSeCruzam(a: Agendamento, b: Agendamento): boolean {
  if (a.data !== b.data) return false;
  const aIni = horaParaMinutos(a.horaInicio);
  const aFim = horaParaMinutos(a.horaFim);
  const bIni = horaParaMinutos(b.horaInicio);
  const bFim = horaParaMinutos(b.horaFim);
  if ([aIni, aFim, bIni, bFim].some(Number.isNaN)) return false;
  return aIni < bFim && bIni < aFim;
}

const cancelado = (s?: string) => String(s || '').toLowerCase().startsWith('cancel');

/** Agendamentos existentes que se cruzam com o novo (ignora o próprio e os cancelados). */
export function encontrarConflitos(novo: Agendamento, existentes: Agendamento[]): Agendamento[] {
  if (cancelado(novo.status)) return [];
  return (existentes || []).filter(
    (e) => e && (!novo.id || e.id !== novo.id) && !cancelado(e.status) && horariosSeCruzam(novo, e)
  );
}

const descrever = (a: Agendamento) => {
  const quem = a.cliente || a.titulo || 'outro atendimento';
  return `${quem} (${a.horaInicio}–${a.horaFim})`;
};

/**
 * Valida um agendamento. Devolve a lista de problemas encontrados (vazia = pode salvar).
 */
export function validarAgendamento(novo: Agendamento, existentes: Agendamento[] = []): string[] {
  const erros: string[] = [];
  if (!parseDataLocal(novo.data)) {
    erros.push('Informe uma data válida.');
    return erros;
  }
  if (ehDomingo(novo.data)) {
    erros.push(`${formatarDataBR(novo.data)} é domingo. Não são feitos atendimentos aos domingos.`);
  }
  const ini = horaParaMinutos(novo.horaInicio);
  const fim = horaParaMinutos(novo.horaFim);
  if (Number.isNaN(ini) || Number.isNaN(fim)) {
    erros.push('Informe a hora de início e a hora de fim.');
  } else if (fim <= ini) {
    erros.push('A hora de fim precisa ser depois da hora de início.');
  }
  const conflitos = encontrarConflitos(novo, existentes);
  if (conflitos.length > 0) {
    erros.push(
      `Horário ocupado em ${formatarDataBR(novo.data)}: já existe ${conflitos.map(descrever).join(', ')}.`
    );
  }
  return erros;
}

export interface ProblemaAgenda {
  indice: number;
  tipo: 'domingo' | 'conflito' | 'horario';
  mensagem: string;
}

/**
 * Valida uma lista inteira (ex.: planilha de atendimentos): domingos, horários inválidos e
 * atendimentos que se cruzam entre si ou com os já existentes na agenda.
 */
export function validarListaDeAtendimentos(lista: Agendamento[], existentes: Agendamento[] = []): ProblemaAgenda[] {
  const problemas: ProblemaAgenda[] = [];
  lista.forEach((a, i) => {
    if (ehDomingo(a.data)) {
      problemas.push({ indice: i, tipo: 'domingo', mensagem: `${formatarDataBR(a.data)} é domingo (${a.cliente || a.titulo || 'atendimento'}).` });
    }
    const ini = horaParaMinutos(a.horaInicio);
    const fim = horaParaMinutos(a.horaFim);
    if (Number.isNaN(ini) || Number.isNaN(fim) || fim <= ini) {
      problemas.push({ indice: i, tipo: 'horario', mensagem: `Horário inválido em ${formatarDataBR(a.data)} (${a.cliente || 'atendimento'}): ${a.horaInicio}–${a.horaFim}.` });
    }
    for (let j = 0; j < i; j++) {
      if (horariosSeCruzam(a, lista[j])) {
        problemas.push({
          indice: i,
          tipo: 'conflito',
          mensagem: `${formatarDataBR(a.data)}: ${descrever(a)} cruza com ${descrever(lista[j])}.`
        });
      }
    }
    encontrarConflitos(a, existentes).forEach((c) => {
      problemas.push({
        indice: i,
        tipo: 'conflito',
        mensagem: `${formatarDataBR(a.data)}: ${descrever(a)} cruza com ${descrever(c)}, que já está na agenda.`
      });
    });
  });
  return problemas;
}
