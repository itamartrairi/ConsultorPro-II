import type { Context } from "@netlify/functions";
import { getAdminDb, verifyFirebaseUser } from "../../src/server/firebaseAdmin";
import { dps, sefin, unpack, validKey } from "../../src/server/dps";
import { inspectA1 } from "../../src/features/nfse/a1";
import { cleanDigits } from "../../src/lib/formatters/br";
import { getAdminApp } from "../../src/server/firebaseAdmin";
import { open, seal, vaultReady } from "../../src/server/nfseVault";
import { validate, totals } from "../../src/features/nfse/model";
import { X509Certificate, createPrivateKey } from "node:crypto";
export const config = { path: "/api/nfse" };
const reply = (data: unknown, status = 200) =>
  Response.json(data, { status, headers: { "Cache-Control": "no-store" } });
const fail = (error: string, status = 400) => reply({ error }, status);
export default async function handler(req: Request, context: Context) {
  if (req.method !== "POST") return fail("Use POST.", 405);
  const user = await verifyFirebaseUser(req.headers.get("authorization"));
  if (!user) return fail("Entre novamente no Consultor Pro.", 401);
  const db = getAdminDb();
  if (!db) return fail("Configure o Firebase Admin no servidor.", 503);
  try {
    const body = await req.text();
    if (body.length > 360000) return fail("Requisição muito extensa.");
    const { action, form, ref, production, file, password, previous } = JSON.parse(body);
    if (action !== "certificate" && body.length > 30000) return fail("Requisição muito extensa.");
    const uid = user.uid;
    const account = db.collection("nfseContas").doc(uid);
    const notes = account.collection("notas");
    const vaultRef = db.collection("nfseVault").doc(uid);
    const current = await vaultRef.get();
    const vault = current.data();
    const version = current.updateTime?.toDate().toISOString() || "";
    const enabled = context?.deploy?.context === "production" && vaultReady();
    if (action === "certificate") {
      if (!enabled) return fail("Configure a chave de proteção no ambiente de produção.", 503);
      if (typeof file !== "string" || typeof password !== "string" || previous !== version)
        return fail("Atualize a página e confira o certificado vinculado.", 409);
      const owner = await getAdminApp()!.auth().getUser(uid);
      if (!owner.emailVerified || owner.disabled) return fail("Use a conta verificada do titular.", 403);
      const profile = db.collection("users").doc(uid);
      const expected = cleanDigits((await profile.get()).data()?.nfsePerfil?.cnpj);
      if (!expected) return fail("Salve primeiro o CNPJ do prestador.");
      if (vault && vault.cnpj !== expected) return fail("Para mudar de empresa, contate o administrador.");
      let parsed;
      try { parsed = inspectA1(file, password, expected); }
      catch (e) { return fail((e as Error).message); }
      const {cnpj, credentials, expires} = parsed;
      const x509 = new X509Certificate(credentials.cert);
      if (!x509.checkPrivateKey(createPrivateKey(credentials.key))) return fail("Chave incompatível.");
      const encrypted = seal(uid, cnpj, credentials);
      const stored = await db.runTransaction(async tx => {
        const [latest, settings] = await tx.getAll(vaultRef, profile);
        if ((latest.updateTime?.toDate().toISOString() || "") !== previous ||
          cleanDigits(settings.data()?.nfsePerfil?.cnpj) !== cnpj) return false;
        tx.set(vaultRef, {cnpj, encrypted, expires, production: false, tested: false});
        return true;
      });
      return stored ? reply({ok:true}) : fail("Os dados mudaram. Atualize a página.",409);
    }
    const prod =
      vault?.production === true &&
      vault?.tested === true &&
      enabled &&
      process.env.NFSE_PRODUCTION === "1";
    if (action === "list") {
      const rows = await notes.orderBy("created", "desc").get();
      return reply({
        prod, enabled, version,
        expires: vault?.expires || "",
        cnpj: vault?.cnpj || "",
        profile: (await account.get()).data()?.profile || {},
        rows: rows.docs.map((d) => ({ ...d.data(), ref: d.id })),
      });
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
