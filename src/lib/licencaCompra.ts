import { computeLicenseDaysLeft } from './licenseDays';

/**
 * Liberação automática da compra feita na Kiwify.
 *
 * A Kiwify avisa cada venda ao servidor central de licenças (ig-consultoria-apps), que
 * responde aqui pelo e-mail da compra. Uma compra vale para uma conta. O registro do
 * Firestore (liberação manual do administrador) continua valendo; fica a data mais longa.
 */
const SERVIDOR = 'https://ig-consultoria-apps.netlify.app/api/licenca';
const ALFABETO = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
const EPOCA = Date.UTC(2025, 0, 1);
const DIA = 86400000;

export type SituacaoCompra = 'ativa' | 'vencida' | 'cancelada' | 'sem_compra' | 'limite' | 'offline';
export interface Compra { status: SituacaoCompra; plano?: 'Mensal' | 'Anual' | 'Definitiva'; validade?: string }

/** Identificação da conta (8 caracteres), sempre a mesma para o mesmo dono. */
export async function idDaConta(ownerUid: string): Promise<string> {
  const h = new Uint8Array(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(`CPR|${ownerUid}`)));
  return Array.from(h.slice(0, 8), b => ALFABETO[b & 31]).join('');
}

export function lerResposta(d: any): Compra {
  const status = d?.status as SituacaoCompra;
  if (!['ativa', 'vencida', 'cancelada', 'sem_compra', 'limite'].includes(status)) return { status: 'offline' };
  if (status !== 'ativa') return { status };
  if (d.plano === 'vitalicio') return { status, plano: 'Definitiva' };
  // `dias` = último dia de uso (com a folga), contado a partir de 01/01/2025.
  if (!Number.isFinite(d.dias)) return { status: 'offline' };
  return { status, plano: d.anual ? 'Anual' : 'Mensal', validade: new Date(EPOCA + (d.dias + 1) * DIA).toISOString().slice(0, 10) };
}

export async function consultarCompra(email: string, ownerUid: string, timeoutMs = 8000): Promise<Compra> {
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email.trim())) return { status: 'sem_compra' };
  const ctrl = new AbortController();
  const timer = setTimeout(() => ctrl.abort(), timeoutMs);
  try {
    const res = await fetch(SERVIDOR, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ app: 'CPR', email: email.trim(), instalacao: await idDaConta(ownerUid) }),
      signal: ctrl.signal,
    });
    if (!res.ok) return { status: 'offline' };
    return lerResposta(await res.json());
  } catch {
    return { status: 'offline' };
  } finally {
    clearTimeout(timer);
  }
}

/** Junta a compra ao cadastro de licença, sem nunca encurtar o que o administrador liberou. */
export function aplicarCompra<T extends { tipoPlano?: any; validadeLicenca?: any }>(rec: T, compra: Compra | null): T {
  if (compra?.status !== 'ativa' || !compra.plano || rec.tipoPlano === 'Definitiva') return rec;
  if (compra.plano === 'Definitiva') return { ...rec, tipoPlano: 'Definitiva' };
  const comprado = { ...rec, tipoPlano: compra.plano, validadeLicenca: compra.validade };
  return computeLicenseDaysLeft(comprado) >= computeLicenseDaysLeft(rec) || (rec.tipoPlano || 'Teste') === 'Teste' ? comprado : rec;
}

const guardado = (uid: string) => `cp_compra_${uid}`;

/**
 * Consulta os e-mails possíveis (o informado pelo cliente e o do login) e devolve a melhor
 * resposta. Sem conexão com o servidor, usa a última liberação confirmada.
 */
export async function buscarCompra(emails: (string | undefined | null)[], ownerUid: string): Promise<Compra> {
  const lista = [...new Set(emails.map(e => (e || '').trim().toLowerCase()).filter(Boolean))];
  const ordem: SituacaoCompra[] = ['ativa', 'offline', 'limite', 'vencida', 'cancelada', 'sem_compra'];
  let melhor: Compra = { status: 'sem_compra' };
  for (const e of lista) {
    const c = await consultarCompra(e, ownerUid);
    if (ordem.indexOf(c.status) < ordem.indexOf(melhor.status)) melhor = c;
    if (c.status === 'ativa') break;
  }
  try {
    if (melhor.status === 'ativa') localStorage.setItem(guardado(ownerUid), JSON.stringify(melhor));
    else if (melhor.status === 'offline') {
      const g = JSON.parse(localStorage.getItem(guardado(ownerUid)) || 'null');
      if (g?.status === 'ativa') return g;
    } else localStorage.removeItem(guardado(ownerUid));
  } catch { /* sem armazenamento local */ }
  return melhor;
}

export function mensagemDaCompra(s: SituacaoCompra): string {
  switch (s) {
    case 'ativa': return 'Pagamento confirmado. Seu acesso está liberado!';
    case 'vencida': return 'Encontramos sua assinatura, mas o período pago terminou. Renove para continuar.';
    case 'cancelada': return 'Essa compra foi cancelada ou reembolsada.';
    case 'limite': return 'Essa compra já está em uso em outra conta. Entre em contato com o suporte.';
    case 'offline': return 'Não conseguimos consultar a compra agora. Confira sua internet e tente de novo.';
    default: return 'Ainda não encontramos um pagamento com esse e-mail. Pix e cartão costumam levar alguns minutos; o boleto, até 3 dias úteis.';
  }
}
