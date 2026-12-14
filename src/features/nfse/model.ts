import { cleanDigits, isValidCNPJ, isValidCPF } from "../../lib/formatters/br";
export const initial = {
  empresa: "",
  cnpj: "",
  municipio: "",
  serie: "",
  aliquota: "",
  hora: "",
  codigo: "",
  nbs: "",
  municipal: "",
  tomador: "",
  documento: "",
  local: "",
  cidade: "",
  os: "",
  contrato: "",
  data: "",
  vencimento: "",
  servico: "",
  ajuda: "",
  descricao: "",
  cliente: "",
  atendimento: "",
};
export type Form = typeof initial;
export function cents(value: string) {
  const number = value.trim().replace(",", ".");
  if (!/^\d{1,10}(\.\d{1,2})?$/.test(number))
    throw Error(
      "Informe valores sem separador de milhar, com até duas casas decimais.",
    );
  return Math.round(Number(number) * 100);
}
export function totals(f: Form) {
  const servico = cents(f.servico),
    ajuda = cents(f.ajuda || "0");
  return { servico, ajuda, total: servico + ajuda };
}
export const brl = (v: number) =>
  (v / 100)
    .toLocaleString("pt-BR", { style: "currency", currency: "BRL" })
    .replace(/\u00a0/g, " ");
export function detail(f: Form) {
  const { servico, ajuda, total } = totals(f);
  return [
    f.descricao,
    "Cliente atendido: " + f.cliente,
    f.contrato && "Contrato/SGF: " + f.contrato,
    f.os && "OS: " + f.os,
    "Consultoria: " + brl(servico),
    "Ajuda de custo: " + brl(ajuda),
    "Total: " + brl(total),
  ]
    .filter(Boolean)
    .join(" | ")
    .replace(/\s+/g, " ")
    .trim();
}
export function validate(raw: Form) {
  const f = { ...initial };
  for (const k of Object.keys(initial) as (keyof Form)[]) {
    if (
      typeof raw[k] !== "string" ||
      raw[k].length > 2000 ||
      /[\x00-\x08\x0b-\x1f]/.test(raw[k])
    )
      throw Error("Campo inválido: " + k);
    f[k] = raw[k].trim();
  }
  f.documento = cleanDigits(f.documento);
  f.cnpj = cleanDigits(f.cnpj);
  if (
    !f.cliente ||
    !f.descricao ||
    !f.tomador ||
    !f.empresa ||
    !f.cidade ||
    f.tomador.length > 150 ||
    detail(f).length > 2000
  )
    throw Error(
      "Confira os nomes, o município e a descrição (até 2.000 caracteres).",
    );
  if (
    !isValidCNPJ(f.cnpj) ||
    !(isValidCNPJ(f.documento) || isValidCPF(f.documento)) ||
    f.documento === f.cnpj
  )
    throw Error("Confira o CNPJ do prestador e o CPF/CNPJ do tomador.");
  if (
    ![f.local, f.municipio].every((c) => /^\d{7}$/.test(c)) ||
    !/^\d{6}$/.test(f.codigo) ||
    !/^\d{9}$/.test(f.nbs) ||
    !/^([0-9]{3})?$/.test(f.municipal)
  )
    throw Error("Confira os códigos IBGE, de serviço e NBS.");
  if (!/^\d{1,5}$/.test(f.serie) || +f.serie < 1 || +f.serie > 49999)
    throw Error("Use uma série própria da integração entre 1 e 49999.");
  f.serie = f.serie.padStart(5, "0");
  if (
    !/^[\w-]{1,150}$/.test(f.atendimento) ||
    !totals(f).servico ||
    cents(f.aliquota) > 10000
  )
    throw Error("Confira atendimento, valor e alíquota.");
  for (const data of [f.data, f.vencimento])
    if (
      !/^\d{4}-\d\d-\d\d$/.test(data) ||
      !Number.isFinite(Date.parse(data)) ||
      new Date(data).toISOString().slice(0, 10) !== data
    )
      throw Error("Informe a competência e o vencimento.");
  if (
    f.data > new Date(Date.now() - 10800000).toISOString().slice(0, 10) ||
    f.data >= "2027-01-01"
  )
    throw Error("Competência futura ou fora do leiaute de 2026.");
  return f;
}
