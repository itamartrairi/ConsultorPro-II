import { getAdminDb, verifyFirebaseUser } from "../../src/server/firebaseAdmin";
import { dps, sefin, unpack, validKey } from "../../src/server/dps";
import { open } from "../../src/server/nfseVault";
import { validate, totals } from "../../src/features/nfse/model";
import { X509Certificate } from "node:crypto";
export const config = { path: "/api/nfse" };
const reply = (data: unknown, status = 200) =>
  Response.json(data, { status, headers: { "Cache-Control": "no-store" } });
const fail = (error: string, status = 400) => reply({ error }, status);
export default async function handler(req: Request) {
  if (req.method !== "POST") return fail("Use POST.", 405);
  const user = await verifyFirebaseUser(req.headers.get("authorization"));
  if (!user) return fail("Entre novamente no Consultor Pro.", 401);
  const db = getAdminDb();
  if (!db) return fail("Configure o Firebase Admin no servidor.", 503);
  try {
    const body = await req.text();
    if (body.length > 30000) return fail("Requisição muito extensa.");
    const { action, form, ref, production } = JSON.parse(body);
    const uid = user.uid;
    const account = db.collection("nfseContas").doc(uid);
    const notes = account.collection("notas");
    const vault = (await db.collection("nfseVault").doc(uid).get()).data();
    const prod =
      vault?.production === true &&
      vault?.tested === true &&
      process.env.CONTEXT === "production" &&
      process.env.NFSE_PRODUCTION === "1";
    if (action === "list") {
      const rows = await notes.orderBy("created", "desc").get();
      return reply({
        prod,
        cnpj: vault?.cnpj || "",
        profile: (await account.get()).data()?.profile || {},
        rows: rows.docs.map((d) => ({ ...d.data(), ref: d.id })),
      });
    }
    if (action === "profile") {
      const profile = Object.fromEntries(
        [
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
        ].map((k) => [k, String(form[k] || "").slice(0, 150)]),
      );
      await account.set({ profile }, { merge: true });
      return reply({ ok: true });
    }
    if (action === "paid" || action === "xml" || action === "check") {
      if (!/^[\w-]{1,170}$/.test(ref)) return fail("Referência inválida.");
      const row = notes.doc(ref),
        note = (await row.get()).data();
      if (!note) return fail("Registro não encontrado.");
      if (action === "paid") {
        if (!note.prod || note.status !== "Emitida")
          return fail("Sem título a receber.");
        await row.update({ paid: new Date().toISOString() });
        return reply({ ok: true });
      }
      if (action === "xml") {
        const data = (await row.collection("arquivos").doc("xml").get()).data();
        return data
          ? reply({ xml: unpack(data.zip, note.id, note.key) })
          : fail("XML ainda indisponível.");
      }
    }
    if (!vault) return fail("O titular ainda não configurou o certificado A1.");
    const cred = open(uid, vault.cnpj, vault.encrypted);
    if (prod && vault.testedFingerprint !== new X509Certificate(cred.cert).fingerprint256)
      return fail("Homologue o certificado atual antes de emitir.");
    if (Date.parse(new X509Certificate(cred.cert).validTo) <= Date.now())
      return fail("Certificado vencido.");
    async function finish(
      row: FirebaseFirestore.DocumentReference,
      result: any,
      id: string,
      real: boolean,
    ) {
      const key = result.chaveAcesso;
      if (!validKey(key) || key.slice(9, 23) !== vault!.cnpj) throw Error();
      const zip =
        result.nfseXmlGZipB64 ||
        (await sefin(real, cred, "/nfse/" + key)).nfseXmlGZipB64;
      const xml = unpack(zip, id, key);
      const number = xml.match(/<nNFSe>(\d+)<\/nNFSe>/)?.[1] || "";
      const batch = db!.batch();
      batch.set(row.collection("arquivos").doc("xml"), { zip });
      batch.update(row, {
        key,
        number,
        status: real ? "Emitida" : "Homologada",
      });
      if (!real) {
        const cert = new X509Certificate(cred.cert);
        batch.update(db!.collection("nfseVault").doc(uid), {
          tested: true, testedFingerprint: cert.fingerprint256
        });
      }
      await batch.commit();
      return reply({ ok: true });
    }
    if (action === "check") {
      const row = notes.doc(ref),
        note = (await row.get()).data()!;
      if (note.status !== "Pendente" || note.cnpj !== vault.cnpj)
        return fail("Confira a conta e o estado da DPS.");
      const result = await sefin(note.prod, cred, "/dps/" + note.id);
      return await finish(row, result, note.id, note.prod);
    }
    if (action !== "issue" || production !== prod || form?.confirm !== true)
      return fail("Revise novamente o ambiente e os dados.");
    let f;
    try {
      f = validate(form);
    } catch (e) {
      return fail((e as Error).message);
    }
    if (vault.cnpj !== f.cnpj) return fail("O CNPJ difere do A1.");
    const diagnosis = db.collection("diagnosticos").doc(f.atendimento);
    const row = notes.doc((prod ? "real-" : "teste-") + f.atendimento);
    const seq = db
      .collection("nfseSeries")
      .doc([prod ? 1 : 2, f.cnpj, f.serie].join("-"));
    const signed = await db.runTransaction(async (tx) => {
      const [existing, counter, diag] = await tx.getAll(row, seq, diagnosis);
      if (
        diag.data()?.ownerId !== uid ||
        (existing.exists && existing.data()?.status !== "Rejeitada")
      )
        return null;
      const n = Number(counter.data()?.number || 0) + 1;
      const signed = dps(f, n, prod, cred);
      tx.set(seq, { number: n });
      tx.set(row, {
        id: signed.id,
        created: new Date().toISOString(),
        prod,
        cnpj: f.cnpj,
        form: f,
        total: totals(f).total,
        status: "Pendente",
      });
      return signed;
    });
    if (!signed)
      return fail(
        "Atendimento sem sincronização, já faturado ou aguardando consulta.",
        409,
      );
    const result = await sefin(prod, cred, "/nfse", signed.xml);
    if (result.erros) {
      const reason = result.erros
        .map((e) => [e.Codigo, e.Descricao, e.Complemento].join(" "))
        .join(" ")
        .slice(0, 600);
      if (
        !/duplic|já (foi )?(informad|emitid|processad|utilizad|exist)|E0014/i.test(
          reason,
        )
      ) {
        await row.update({ status: "Rejeitada", reason });
      }
      return fail(reason);
    }
    return await finish(row, result, signed.id, prod);
  } catch {
    return fail(
      "Não foi possível confirmar a operação. Atualize o histórico e consulte a DPS pendente antes de qualquer reenvio.",
      503,
    );
  }
}
