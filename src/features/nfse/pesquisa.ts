import type { Diagnostico, Empresa } from "../../types/domain";
import { formatFirestoreDate } from "../../lib/formatters/dates";

function normalizar(texto: string) {
  return texto.normalize("NFD").replace(/[\u0300-\u036f]/g, "")
    .toLowerCase().replace(/[^a-z0-9]+/g, " ").trim();
}

export function indexarAtendimentos(diagnosticos: Diagnostico[], empresas: Empresa[]) {
  const cadastro = new Map(empresas.map(e => [e.id, e]));
  return diagnosticos.map(d => {
    const e = cadastro.get(d.empresaId);
    const info = d.dadosConsultoria;
    const nome = e?.nome || d.nomeEmpresa || info?.razaoSocial || d.nome || d.id;
    const data = formatFirestoreDate(d.dataDiagnostico);
    const projeto = d.nomeProjeto || d.nome || info?.areaConsultoria;
    const sgf = info?.codigoSgf;
    const titulo = [nome, projeto, sgf && "SGF " + sgf, data, d.id.slice(-6)]
      .filter(Boolean).join(" · ");
    const campos = [titulo, e?.razaoSocial, e?.nomeFantasia, e?.representante,
      e?.cnpj, e?.cpfRepresentante, d.nomeEmpresa, d.nome, d.id,
      info?.razaoSocial, info?.cnpj, info?.areaConsultoria, sgf, d.tipoProdutoServico]
      .filter(Boolean).map(v => normalizar(String(v)));
    return { id: d.id, titulo, palavras: campos.join(" "),
      compactos: campos.map(v => v.replace(/ /g, "")).join(" ") };
  });
}

export function pesquisarAtendimentos(
  indice: ReturnType<typeof indexarAtendimentos>, consulta: string,
) {
  const texto = normalizar(consulta);
  if (!texto) return consulta.trim() ? [] : indice;
  const termos = texto.split(" ");
  const compacto = termos.join("");
  return indice.filter(item => item.compactos.includes(compacto) ||
    termos.every(t => item.palavras.includes(t) || item.compactos.includes(t)));
}
