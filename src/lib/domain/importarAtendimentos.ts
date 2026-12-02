/**
 * Leitura da planilha de atendimentos (Data, Início, Fim, Instrutor, Área, Atendimento,
 * Cliente, CPF, Telefone, Local, Município) e associação de cada linha a um cliente cadastrado.
 *
 * Funções puras: recebem as linhas já lidas (array de arrays) para poderem ser testadas sem
 * arquivo. A leitura do .xlsx fica no componente, com a biblioteca xlsx.
 */
import { formatarDataISO } from './agendaRegras';

export interface LinhaAtendimento {
  linha: number; // número da linha na planilha (1 = cabeçalho)
  data: string; // YYYY-MM-DD
  horaInicio: string; // HH:MM
  horaFim: string; // HH:MM
  cliente: string;
  cpf: string; // só dígitos
  atendimento: string;
  local: string;
  municipio: string;
  area: string;
  instrutor: string;
}

export interface EmpresaParaCasar {
  id: string;
  nome: string;
  razaoSocial?: string;
  nomeFantasia?: string;
  representante?: string;
  cpfRepresentante?: string;
  cnpj?: string;
}

export const normalizarNome = (s: unknown) =>
  String(s ?? '')
    .toLowerCase()
    .normalize('NFD')
    .replace(/[̀-ͯ]/g, '')
    .replace(/[^a-z0-9 ]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();

/** Nome sem o complemento depois de " - " (ex.: "Regina Feijo Pinto - Viver e Brilhar"). */
export const nomeBase = (s: unknown) => normalizarNome(String(s ?? '').split(' - ')[0]);

const digitos = (s: unknown) => String(s ?? '').replace(/\D+/g, '');

const CABECALHOS: Record<keyof Omit<LinhaAtendimento, 'linha'>, string[]> = {
  data: ['data', 'dia'],
  horaInicio: ['inicio', 'hora inicio', 'hora de inicio', 'entrada'],
  horaFim: ['fim', 'hora fim', 'hora final', 'termino', 'saida'],
  cliente: ['cliente', 'nome', 'empresa', 'beneficiario'],
  cpf: ['cpf', 'cpf cnpj', 'documento'],
  atendimento: ['atendimento', 'sessao', 'encontro'],
  local: ['local', 'local cozinha', 'endereco'],
  municipio: ['municipio', 'cidade'],
  area: ['area'],
  instrutor: ['instrutor', 'consultor']
};

/** Converte data de célula (Date, número serial do Excel ou texto dd/mm/aaaa) em YYYY-MM-DD. */
export function dataDaCelula(v: unknown): string {
  if (v instanceof Date && !isNaN(v.getTime())) {
    // Datas vindas do xlsx com cellDates chegam em UTC à meia-noite
    return formatarDataISO(new Date(v.getUTCFullYear(), v.getUTCMonth(), v.getUTCDate(), 12));
  }
  if (typeof v === 'number' && isFinite(v) && v > 1000) {
    const ms = Math.round((v - 25569) * 86400 * 1000); // serial do Excel → epoch
    const d = new Date(ms);
    return formatarDataISO(new Date(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate(), 12));
  }
  const s = String(v ?? '').trim();
  let m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})/);
  if (m) {
    const ano = m[3].length === 2 ? 2000 + Number(m[3]) : Number(m[3]);
    return formatarDataISO(new Date(ano, Number(m[2]) - 1, Number(m[1]), 12));
  }
  m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return `${m[1]}-${m[2]}-${m[3]}`;
  return '';
}

/** Converte hora de célula (Date, fração do dia ou texto "7:00"/"07h00") em HH:MM. */
export function horaDaCelula(v: unknown): string {
  const pad = (n: number) => String(n).padStart(2, '0');
  if (v instanceof Date && !isNaN(v.getTime())) {
    return `${pad(v.getUTCHours())}:${pad(v.getUTCMinutes())}`;
  }
  if (typeof v === 'number' && isFinite(v)) {
    const frac = v % 1 === 0 && v <= 24 ? v / 24 : v % 1;
    const total = Math.round(frac * 24 * 60);
    return `${pad(Math.floor(total / 60) % 24)}:${pad(total % 60)}`;
  }
  const m = String(v ?? '').trim().match(/^(\d{1,2})\s*[:hH]\s*(\d{2})?/);
  if (m) return `${pad(Number(m[1]))}:${m[2] ?? '00'}`;
  return '';
}

/** Localiza a linha de cabeçalho e o índice de cada coluna conhecida. */
export function mapearColunas(linhas: unknown[][]): { linhaCabecalho: number; colunas: Partial<Record<keyof typeof CABECALHOS, number>> } | null {
  for (let i = 0; i < Math.min(linhas.length, 15); i++) {
    const row = (linhas[i] || []).map(normalizarNome);
    const colunas: Partial<Record<keyof typeof CABECALHOS, number>> = {};
    (Object.keys(CABECALHOS) as (keyof typeof CABECALHOS)[]).forEach((campo) => {
      const idx = row.findIndex((c) => CABECALHOS[campo].includes(c));
      if (idx >= 0) colunas[campo] = idx;
    });
    if (colunas.data !== undefined && colunas.cliente !== undefined && colunas.horaInicio !== undefined) {
      return { linhaCabecalho: i, colunas };
    }
  }
  return null;
}

/** Lê as linhas da planilha. Linhas sem data ou sem cliente são ignoradas. */
export function lerLinhasDeAtendimento(linhas: unknown[][]): LinhaAtendimento[] {
  const mapa = mapearColunas(linhas);
  if (!mapa) return [];
  const { linhaCabecalho, colunas } = mapa;
  const pega = (row: unknown[], campo: keyof typeof CABECALHOS) =>
    colunas[campo] !== undefined ? row[colunas[campo] as number] : undefined;
  const out: LinhaAtendimento[] = [];
  for (let i = linhaCabecalho + 1; i < linhas.length; i++) {
    const row = linhas[i] || [];
    const data = dataDaCelula(pega(row, 'data'));
    const cliente = String(pega(row, 'cliente') ?? '').trim();
    if (!data || !cliente) continue;
    out.push({
      linha: i + 1,
      data,
      horaInicio: horaDaCelula(pega(row, 'horaInicio')),
      horaFim: horaDaCelula(pega(row, 'horaFim')),
      cliente,
      cpf: digitos(pega(row, 'cpf')),
      atendimento: String(pega(row, 'atendimento') ?? '').trim(),
      local: String(pega(row, 'local') ?? '').trim(),
      municipio: String(pega(row, 'municipio') ?? '').trim(),
      area: String(pega(row, 'area') ?? '').trim(),
      instrutor: String(pega(row, 'instrutor') ?? '').trim()
    });
  }
  return out;
}

export type ResultadoCasamento =
  | { tipo: 'encontrado'; empresaId: string; criterio: 'cpf' | 'nome' | 'aproximado' }
  | { tipo: 'ambiguo'; candidatos: string[] }
  | { tipo: 'nao_encontrado' };

const tokens = (s: string) => s.split(' ').filter((t) => t.length > 2 && !['das', 'dos', 'de', 'da', 'do'].includes(t));

/**
 * Associa o nome/CPF da planilha a um cliente cadastrado:
 * 1) CPF igual ao CPF do representante; 2) nome igual (sem acento e sem o complemento após " - ");
 * 3) mesmo primeiro e último nome (ex.: "Adriana M. de Souza da Silva" ↔ "Adriana Maria de Sousa da Silva").
 * Se o passo 3 achar mais de um cliente, devolve "ambiguo" para o usuário escolher.
 */
export function casarCliente(cliente: string, cpf: string, empresas: EmpresaParaCasar[]): ResultadoCasamento {
  const cpfDig = digitos(cpf);
  if (cpfDig.length === 11) {
    const porCpf = empresas.filter((e) => digitos(e.cpfRepresentante) === cpfDig);
    if (porCpf.length === 1) return { tipo: 'encontrado', empresaId: porCpf[0].id, criterio: 'cpf' };
    if (porCpf.length > 1) return { tipo: 'ambiguo', candidatos: porCpf.map((e) => e.id) };
  }
  const alvo = nomeBase(cliente);
  if (!alvo) return { tipo: 'nao_encontrado' };
  const nomesDe = (e: EmpresaParaCasar) => [e.nome, e.razaoSocial, e.nomeFantasia, e.representante].filter(Boolean).map(nomeBase);
  const exatos = empresas.filter((e) => nomesDe(e).includes(alvo));
  if (exatos.length === 1) return { tipo: 'encontrado', empresaId: exatos[0].id, criterio: 'nome' };
  if (exatos.length > 1) return { tipo: 'ambiguo', candidatos: exatos.map((e) => e.id) };
  const tAlvo = tokens(alvo);
  if (tAlvo.length < 2) return { tipo: 'nao_encontrado' };
  const primeiro = tAlvo[0];
  const ultimo = tAlvo[tAlvo.length - 1];
  const aprox = empresas.filter((e) =>
    nomesDe(e).some((n) => {
      const t = tokens(n);
      return t.length >= 2 && t[0] === primeiro && t[t.length - 1] === ultimo;
    })
  );
  if (aprox.length === 1) return { tipo: 'encontrado', empresaId: aprox[0].id, criterio: 'aproximado' };
  if (aprox.length > 1) return { tipo: 'ambiguo', candidatos: aprox.map((e) => e.id) };
  return { tipo: 'nao_encontrado' };
}

/** Tipo de compromisso sugerido para a agenda a partir do texto "Atendimento N". */
export function tipoDoAtendimento(atendimento: string): 'Sessão de Diagnóstico' | 'Acompanhamento' | 'Feedback' {
  const n = Number((atendimento.match(/\d+/) || [])[0]);
  if (n === 1) return 'Sessão de Diagnóstico';
  if (n === 2) return 'Feedback';
  return 'Acompanhamento';
}

/**
 * Cadastros que parecem ser o mesmo cliente: mesmo CPF do representante, mesmo CNPJ ou
 * mesmo nome (sem acentos, maiúsculas e o complemento após " - ").
 * Usado para avisar antes de cadastrar um cliente repetido.
 */
export function empresasParecidas(
  nova: { id?: string; nome?: string; razaoSocial?: string; nomeFantasia?: string; cpfRepresentante?: string; cnpj?: string },
  empresas: EmpresaParaCasar[]
): EmpresaParaCasar[] {
  const cpf = digitos(nova.cpfRepresentante);
  const cnpj = digitos(nova.cnpj);
  const nomes = [nova.nome, nova.razaoSocial, nova.nomeFantasia].filter(Boolean).map(nomeBase).filter(Boolean);
  return empresas.filter((e) => {
    if (nova.id && e.id === nova.id) return false;
    if (cpf.length === 11 && digitos(e.cpfRepresentante) === cpf) return true;
    if (cnpj.length === 14 && digitos(e.cnpj) === cnpj) return true;
    const nomesE = [e.nome, e.razaoSocial, e.nomeFantasia].filter(Boolean).map(nomeBase);
    return nomes.some((n) => nomesE.includes(n));
  });
}
