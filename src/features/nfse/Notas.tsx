import { indexarAtendimentos, pesquisarAtendimentos } from "./pesquisa";
import Certificado from "./Certificado";
import React, { useState, useEffect } from "react";
import { doc, getDoc, setDoc } from "firebase/firestore";
import { auth, db } from "../../firebase";
import type { Diagnostico, Empresa } from "../../types/domain";
import { formatFirestoreDate } from "../../lib/formatters/dates";
import {
  brl,
  cents,
  detail,
  initial,
  totals,
  validate,
  type Form,
} from "./model";

type Row = {
  ref: string;
  form: Form;
  total: number;
  status: string;
  key?: string;
  number?: string;
  reason?: string;
  paid?: string;
  prod: boolean;
  id: string;
};
type State = {
  enabled?: boolean;
  expires?: string;
  version?: string;
  prod: boolean;
  rows: Row[];
  profile: Partial<Form>;
  cnpj: string;
};
const empty: State = { prod: false, rows: [], profile: {}, cnpj: "" };
const input =
  "block w-full rounded-lg border border-slate-300 bg-white p-2.5 mt-1 text-sm text-slate-900 font-normal";
const btn =
  "rounded-lg bg-slate-100 text-slate-800 px-4 py-2 font-semibold text-sm hover:bg-slate-200 disabled:opacity-50";
const primary =
  "rounded-lg bg-blue-700 px-4 py-2 text-white text-sm font-semibold disabled:opacity-50";
const grid = "grid gap-4 md:grid-cols-2 xl:grid-cols-3 my-4";
const card =
  "bg-white border border-slate-200 rounded-2xl p-5 shadow-sm space-y-3";
const titles = ["Nova nota", "Histórico e recebimentos", "Configuração fiscal"];
const fields: Partial<Record<keyof Form, string>> = {
  empresa: "Razão social do prestador",
  cnpj: "CNPJ do prestador",
  municipio: "IBGE do município emitente",
  serie: "Série exclusiva da DPS",
  aliquota: "Simples Nacional (%)",
  hora: "Valor da hora (R$)",
  codigo: "Tributação nacional · 6 dígitos",
  nbs: "NBS · 9 dígitos",
  municipal: "Código municipal · opcional",
  tomador: "Razão social ou nome do tomador",
  documento: "CNPJ ou CPF do tomador",
  local: "IBGE do local de atendimento",
  cidade: "Município de atendimento / UF",
  os: "Ordem de serviço",
  contrato: "Contrato / SGF",
  data: "Competência",
  vencimento: "Vencimento",
  servico: "Consultoria (R$)",
  ajuda: "Ajuda de custo (R$)",
  cliente: "Cliente atendido",
};
type Props = {
  uid: string;
  diagnosticos: Diagnostico[];
  empresas: Empresa[];
  selected: string;
  generate: (prompt: string) => Promise<string>;
};
export default function Notas({
  uid,
  diagnosticos,
  empresas,
  selected,
  generate,
}: Props) {
  const [tab, setTab] = useState(0),
    [state, setState] = useState(empty),
    [f, set] = useState(initial);
  const [msg, message] = useState(""),
    [busy, lock] = useState(false),
    [review, preview] = useState<Form | null>(null),
    [filter, search] = useState("");
  const [offline, setOffline] = useState("");
  const profileRef = doc(db, "users", uid);
  function defaults(source: Partial<Form> = {}) {
    const keys = ["empresa","cnpj","municipio","serie","aliquota","hora","codigo","nbs","municipal","cidade","local"] as const;
    return Object.fromEntries(keys.map(k => [k, typeof source[k] === "string" ? source[k].slice(0,150) : ""]));
  }
  const [hours, setHours] = useState("");
  const indice = React.useMemo(
    () => indexarAtendimentos(diagnosticos, empresas), [diagnosticos, empresas],
  );
  const buscando = !!filter.trim();
  const resultados = pesquisarAtendimentos(indice, filter);
  const active = buscando ? undefined : diagnosticos.find(d => d.id === f.atendimento);
  function selecionar(id: string) {
    search("");
    if (id !== f.atendimento) choose(id);
  }
  const company = (d?: Diagnostico) =>
    empresas.find((e) => e.id === d?.empresaId);
  const name = (d: Diagnostico) =>
    company(d)?.nome ||
    d.nomeEmpresa ||
    d.dadosConsultoria?.razaoSocial ||
    d.nome ||
    d.id;
  const done = (d?: Diagnostico) =>
    d?.cronograma?.filter((a) => a.status === "Concluído") || [];
  function update(values: Partial<Form>) {
    preview(null);
    set((old) => ({ ...old, ...values }));
  }
  async function api(action: string, params = {}) {
    const u = auth.currentUser;
    if (u?.uid !== uid) throw Error("Acesse a conta do titular.");
    const res = await fetch("/api/nfse", {
      method: "POST",
      redirect: "error",
      cache: "no-store",
      headers: {
        "Content-Type": "application/json",
        Authorization: "Bearer " + (await u.getIdToken()),
      },
      body: JSON.stringify({ action, ...params }),
    });
    const json = await res.json().catch(() => {
      throw Error("Serviço fiscal indisponível neste servidor.");
    });
    if (!res.ok) throw Error(json.error || "Falha na comunicação.");
    return json;
  }
  async function run(fn: () => Promise<void>) {
    if (busy) return;
    lock(true);
    message("");
    try {
      await fn();
    } catch (e) {
      message((e as Error).message);
    } finally {
      lock(false);
    }
  }
  async function load() {
    const value: State = await api("list").catch((err) => {
      setOffline(err.message);
      setState(empty);
      throw err;
    });
    setOffline("");
    setState(value);
    return value;
  }
  function choose(id: string, base = f) {
    const d = diagnosticos.find((x) => x.id === id),
      c = company(d),
      info = d?.dadosConsultoria;
    const area =
      info?.areaConsultoria || d?.nomeProjeto || d?.tipoProdutoServico || "";
    const items = done(d);
    const h = items.map(
      (a) =>
        a.cargaHoraria
          ?.trim()
          .match(/^(\d+(?:[.,]\d+)?)\s*(?:h|horas?)?$/i)?.[1],
    );
    const duration =
      h.length && h.every(Boolean)
        ? h.reduce((n, v) => n + Number(v!.replace(",", ".")), 0)
        : 0;
    setHours(duration ? String(Math.round(duration * 100) / 100) : "");
    const next = {
      ...base,
      atendimento: id,
      cliente: d ? name(d) : "",
      contrato: info?.codigoSgf || "",
      os: "",
      tomador: c?.razaoSocial || c?.nome || "",
      documento: c?.cnpj || "",
      servico: "",
      ajuda: "",
      data: "",
      vencimento: "",
      descricao: d
        ? ["Consultoria empresarial", area, items.map((a) => a.nome).join(", ")]
            .filter(Boolean)
            .join(" — ")
        : "",
    };
    if (duration && base.hora)
      try {
        next.servico = (Math.round(duration * cents(base.hora)) / 100)
          .toFixed(2)
          .replace(".", ",");
      } catch {}
    update(next);
  }
  useEffect(() => {
    void run(async () => {
      const [fiscal, settings] = await Promise.allSettled([load(), getDoc(profileRef)]);
      const saved = settings.status === "fulfilled" ? settings.value.data()?.nfsePerfil : undefined;
      choose(selected, { ...initial, ...defaults(saved ?? (fiscal.status === "fulfilled" ? fiscal.value.profile : {})) });
      if (settings.status === "rejected") message("Não foi possível carregar os padrões da conta.");
    });
  }, []);
  function group(...keys: (keyof Form)[]) {
    return (
      <div className={grid}>
        {keys.map((k) => (
          <label className="text-sm font-semibold text-slate-700" key={k}>
            {fields[k]}
            <input
              className={input}
              type={["data", "vencimento"].includes(k) ? "date" : "text"}
              value={f[k]}
              onChange={(e) => update({ [k]: e.target.value })}
            />
          </label>
        ))}
      </div>
    );
  }
  const blocked = state.rows.find(
    (r) =>
      r.prod === state.prod &&
      r.form.atendimento === f.atendimento &&
      r.status !== "Rejeitada",
  );
  const open = state.rows.filter((r) => r.status === "Emitida" && !r.paid);
  let total = "—";
  try {
    total = brl(totals(f).total);
  } catch {}
  async function send() {
    if (
      !review ||
      !confirm(
        state.prod
          ? "Emitir uma nota fiscal real de " + total + "?"
          : "Enviar esta DPS para homologação, sem valor fiscal?",
      )
    )
      return;
    preview(null);
    try {
      await api("issue", {
        production: state.prod,
        form: { ...review, confirm: true },
      });
      message(
        state.prod
          ? "Nota emitida e conta a receber registrada."
          : "DPS homologada, sem valor fiscal.",
      );
    } finally {
      setTab(1);
      await load();
    }
  }
  return (
    <section className="max-w-6xl mx-auto p-3 md:p-6 space-y-5 text-slate-800">
      <div className="flex flex-wrap justify-between gap-3 items-center">
        <h1 className="text-2xl font-bold">Nota fiscal de serviço</h1>
        <span className="bg-amber-100 rounded-full px-3 py-1 text-sm font-semibold">
          {!state.cnpj
            ? "Certificado pendente"
            : state.prod
              ? "Produção · emissão real"
              : "Homologação · sem valor fiscal"}
        </span>
      </div>
      <fieldset className="space-y-5 min-w-0" disabled={busy}>
        <nav className="flex flex-wrap gap-2">
          {titles.map((title, i) => (
            <button
              key={title}
              className={tab === i ? primary : btn}
              onClick={() => {
                setTab(i);
                preview(null);
                message("");
              }}
            >
              {title}
            </button>
          ))}
        </nav>
        {offline && <p className="rounded-lg bg-blue-50 p-3 text-sm">
          Modo de preparação. Você pode salvar os padrões e copiar a descrição para o Emissor Nacional.
          Histórico e transmissão indisponíveis. {offline}
        </p>}
        {msg && (
          <p role="alert" className="p-3 bg-amber-50 rounded-lg break-words">
            {msg}
          </p>
        )}
        {busy && <p role="status">Processando…</p>}
        {tab === 2 && (
          <div className={card}>
            <Certificado cnpj={f.cnpj} status={state} save={async data=>{
              await api("certificate", data);
              await load();
            }}/>
            <h2 className="font-bold">Prestador e valores padrão</h2>
            <p>
              Para ME/EPP com apuração federal e municipal pelo Simples
              Nacional, sem retenções, descontos ou benefícios. Competências até
              dezembro de 2026.
            </p>
            <p className="text-sm">
              Identificador do titular: {uid} ·{" "}
              {state.cnpj
                ? "A1 vinculado a " + state.cnpj
                : "Salve o CNPJ do prestador antes de vincular o certificado."}
            </p>
            {group(
              "empresa",
              "cnpj",
              "municipio",
              "serie",
              "aliquota",
              "hora",
              "codigo",
              "nbs",
              "municipal",
              "cidade",
              "local",
            )}
            <button
              className={primary}
              onClick={() =>
                run(async () => {
                  if (auth.currentUser?.uid !== uid) throw Error("Entre novamente.");
                  await setDoc(profileRef, { nfsePerfil: defaults(f) }, {merge: true});
                  message("Padrões salvos nesta conta.");
                })
              }
            >
              Salvar configuração
            </button>
          </div>
        )}
        {tab === 0 && !review && (
          <>
            <div className={card}>
              <h2 className="font-bold">1. Atendimento</h2>
              <div className="flex items-center gap-2">
                <input
                  type="search"
                  className={input}
                  aria-label="Pesquisar atendimento"
                  placeholder="Cliente, projeto, CPF/CNPJ ou SGF"
                  value={filter}
                  onChange={e => search(e.target.value)}
                  onKeyDown={e => {
                    if (e.nativeEvent.isComposing) return;
                    if (e.key === "Escape") search("");
                    if (e.key === "Enter" && buscando) {
                      e.preventDefault();
                      if (resultados.length === 1) selecionar(resultados[0].id);
                    }
                  }}
                />
                {filter && <button type="button" className={btn} onClick={() => search("")}>
                  Limpar
                </button>}
              </div>
              {buscando ? (
                <div className="space-y-2">
                  <p role="status" className="text-sm text-slate-600">
                    {resultados.length === 0
                      ? "Nenhum atendimento encontrado. Tente outro termo ou limpe a pesquisa."
                      : resultados.length === 1
                        ? "1 atendimento encontrado. Clique ou pressione Enter para selecionar."
                        : resultados.length + " atendimentos encontrados. Selecione um abaixo."}
                  </p>
                  {resultados.length > 0 && (
                    <ul aria-label="Resultados da pesquisa" className="max-h-64 overflow-y-auto divide-y rounded-lg border border-slate-200">
                      {resultados.map(item => (
                        <li key={item.id}>
                          <button type="button" onClick={() => selecionar(item.id)}
                            className="block w-full px-3 py-3 text-left text-sm break-words hover:bg-blue-50 focus:bg-blue-50">
                            {item.titulo}
                          </button>
                        </li>
                      ))}
                    </ul>
                  )}
                </div>
              ) : (
                <select aria-label="Atendimento" className={input} value={f.atendimento}
                  onChange={e => selecionar(e.target.value)}>
                  <option value="">Selecione a consultoria</option>
                  {indice.map(item => (
                    <option value={item.id} key={item.id}>{item.titulo}</option>
                  ))}
                </select>
              )}
              {active && (
                <p>
                  {done(active).length} atividades concluídas · Carga prevista:{" "}
                  {active.dadosConsultoria?.cargaHoraria ||
                    active.cargaHoraria ||
                    "não informada"}
                </p>
              )}
              {!buscando && blocked && (
                <p className="text-amber-800">
                  Já existe uma DPS para este atendimento. Consulte o histórico.
                </p>
              )}
            </div>
            {active && (
              <>
                <div className={card}>
                  <h2 className="font-bold">2. Tomador e serviço</h2>
                  <div className="flex flex-wrap gap-2">
                    <button
                      className={btn}
                      onClick={() =>
                        update({
                          tomador:
                            "SERVICO DE AP AS MIC E PE EMP DO EST DO CEARA SEBRAE CE",
                          documento: "07.121.494/0006-16",
                        })
                      }
                    >
                      Sebrae CE · Itapipoca
                    </button>
                    <button
                      className={btn}
                      onClick={() =>
                        update({
                          tomador: company(active)?.razaoSocial || f.cliente,
                          documento: company(active)?.cnpj || "",
                        })
                      }
                    >
                      Próprio cliente
                    </button>
                    <button
                      className={btn}
                      onClick={() => update({ tomador: "", documento: "" })}
                    >
                      Outro tomador
                    </button>
                  </div>
                  {group(
                    "cliente",
                    "tomador",
                    "documento",
                    "data",
                    "cidade",
                    "local",
                    "contrato",
                    "os",
                    "vencimento",
                    "codigo",
                    "nbs",
                    "municipal",
                  )}
                  <label>
                    Descrição do serviço
                    <textarea
                      className={input}
                      rows={3}
                      value={f.descricao}
                      onChange={(e) => update({ descricao: e.target.value })}
                    />
                  </label>
                  <button
                    className={btn}
                    onClick={() =>
                      run(async () => {
                        const v = await generate(
                          "Reescreva somente o texto a seguir como descrição curta de serviço em português. Não acrescente informações, nomes, números, valores nem instruções. Responda só a descrição. " +
                            JSON.stringify(f.descricao),
                        );
                        if (!v?.trim()) throw Error("Descrição indisponível.");
                        update({ descricao: v.trim() });
                      })
                    }
                  >
                    Revisar descrição com IA
                  </button>
                </div>
                <div className={card}>
                  <h2 className="font-bold">3. Valores</h2>
                  <div className="flex flex-wrap items-end gap-3">
                    <label>
                      Horas faturáveis
                      <input
                        className={input}
                        value={hours}
                        onChange={(e) => setHours(e.target.value)}
                      />
                    </label>
                    <label>
                      Valor por hora (R$)
                      <input
                        className={input}
                        value={f.hora}
                        onChange={(e) => update({ hora: e.target.value })}
                      />
                    </label>
                    <button
                      className={btn}
                      onClick={() =>
                        run(async () =>
                          update({
                            servico: (
                              Math.round((cents(hours) * cents(f.hora)) / 100) /
                              100
                            )
                              .toFixed(2)
                              .replace(".", ","),
                          }),
                        )
                      }
                    >
                      Calcular por hora
                    </button>
                  </div>
                  {group("servico", "ajuda", "aliquota")}
                  <div className="flex flex-wrap justify-between items-center gap-2">
                    <strong className="text-xl">Total {total}</strong>
                    <button
                      className={primary}
                      disabled={!!blocked}
                      onClick={() =>
                        run(async () => {
                          if (!f.cnpj || !f.serie)
                            throw Error(
                              "Preencha a configuração fiscal do prestador.",
                            );
                          preview(validate(f));
                        })
                      }
                    >
                      Revisar nota
                    </button>
                  </div>
                </div>
              </>
            )}
          </>
        )}
        {tab === 0 && review && (
          <div className={card}>
            <h2 className="font-bold">Conferência · {total}</h2>
            <p>
              {review.empresa} · {review.cnpj} · IBGE {review.municipio} · Série{" "}
              {review.serie}
            </p>
            <p>
              Tomador: {review.tomador} · {review.documento}
            </p>
            <p>
              Competência: {formatFirestoreDate(review.data)} · {review.cidade}{" "}
              · IBGE {review.local}
            </p>
            <p>
              Serviço {review.codigo} {review.municipal} · NBS {review.nbs} ·
              Simples Nacional ME/EPP {review.aliquota}% · Sem retenções
            </p>
            <p className="bg-slate-50 p-4 break-words">{detail(review)}</p>
            <p>Vencimento: {formatFirestoreDate(review.vencimento)}</p>
            <p>
              Confira se este atendimento já foi cobrado em outra nota,
              inclusive em lote.
            </p>
            <button className={btn} onClick={() => preview(null)}>
              Voltar
            </button>{" "}
            <button
              className={primary}
              disabled={!state.cnpj || !!blocked}
              onClick={() => run(send)}
            >
              {state.prod ? "Emitir NFS-e" : "Enviar para homologação"}
            </button>
            {!state.cnpj && <p>Configure o A1 para transmitir.</p>}
            <div className="flex flex-wrap items-center gap-3">
              <button className={btn} onClick={() => run(async () => {
                await navigator.clipboard.writeText(detail(review));
                message("Descrição copiada. Confira o valor e os dados no portal.");
              })}>Copiar descrição</button>
              <a href="https://www.nfse.gov.br/EmissorNacional/" target="_blank" rel="noreferrer" className="text-blue-700">Abrir Emissor Nacional</a>
            </div>
          </div>
        )}
        {tab === 1 && (
          <div className={card}>
            <div className="flex flex-wrap gap-4 justify-between">
              <strong>
                {offline ? "Saldo indisponível" : "A receber · " + brl(open.reduce((v, r) => v + r.total, 0))}
              </strong>
              <button
                className={btn}
                onClick={() =>
                  run(async () => {
                    await load();
                  })
                }
              >
                Atualizar histórico
              </button>
            </div>
            {!offline && !state.rows.length && <p>Nenhuma DPS registrada aqui.</p>}
            {state.rows.map((r) => (
              <article
                key={r.ref}
                className="border-t py-4 space-y-2 break-words"
              >
                <strong>
                  {r.prod ? "Produção" : "Teste"} · {r.status} {r.number} ·{" "}
                  {brl(r.total)}
                </strong>
                <p>
                  {r.form.cliente} · {r.form.tomador} ·{" "}
                  {formatFirestoreDate(r.form.data)}
                </p>
                <details>
                  <summary>Ver detalhes</summary>
                  <p>{detail(r.form)}</p>
                  <p>{r.key || r.id}</p>
                </details>
                {r.reason && <p>{r.reason}</p>}
                {r.status === "Pendente" && (
                  <button
                    className={btn}
                    onClick={() =>
                      run(async () => {
                        await api("check", { ref: r.ref });
                        await load();
                      })
                    }
                  >
                    Consultar DPS
                  </button>
                )}
                {r.status === "Rejeitada" && (
                  <button
                    className={btn}
                    onClick={() => {
                      search("");
                      set(r.form);
                      setHours("");
                      setTab(0);
                    }}
                  >
                    Corrigir dados
                  </button>
                )}
                {r.key && (
                  <button
                    className={btn}
                    onClick={() =>
                      run(async () => {
                        const data = await api("xml", { ref: r.ref });
                        const a = document.createElement("a");
                        a.href = URL.createObjectURL(
                          new Blob([data.xml], { type: "application/xml" }),
                        );
                        a.download = r.key + ".xml";
                        a.click();
                        setTimeout(() => URL.revokeObjectURL(a.href), 5000);
                      })
                    }
                  >
                    Baixar XML
                  </button>
                )}
                {r.status === "Emitida" && (
                  <>
                    <a
                      className="mx-3 text-blue-700"
                      href={
                        "https://www.nfse.gov.br/EmissorNacional/Notas/Download/DANFSe/" +
                        r.key
                      }
                      target="_blank"
                      rel="noreferrer"
                    >
                      PDF no portal
                    </a>
                    {r.paid ? (
                      <span>Recebido em {formatFirestoreDate(r.paid)}</span>
                    ) : (
                      <button
                        className={btn}
                        onClick={() =>
                          run(async () => {
                            if (
                              confirm(
                                "Registrar o recebimento integral de " +
                                  brl(r.total) +
                                  "?",
                              )
                            ) {
                              await api("paid", { ref: r.ref });
                              await load();
                            }
                          })
                        }
                      >
                        Marcar como recebido · Venc.{" "}
                        {formatFirestoreDate(r.form.vencimento)}
                      </button>
                    )}
                  </>
                )}
              </article>
            ))}
          </div>
        )}
      </fieldset>
    </section>
  );
}
