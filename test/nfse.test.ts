import assert from "node:assert/strict";
import {
  initial,
  validate,
  detail,
  totals,
  cents,
} from "../src/features/nfse/model";
import { seal, open } from "../src/server/nfseVault";
import { dps, validKey } from "../src/server/dps";
import { generateKeyPairSync, randomBytes } from "node:crypto";
import { SignedXml } from "xml-crypto";
import { writeFileSync } from "node:fs";
const f = validate({
  ...initial,
  empresa: "Teste",
  cnpj: "11222333000181",
  municipio: "2313500",
  local: "2306405",
  cidade: "Itapipoca",
  serie: "42",
  aliquota: "6",
  tomador: "Exemplo & Cia",
  documento: "04252011000110",
  cliente: "Cliente <A>",
  descricao: "Consultoria",
  servico: "600",
  ajuda: "42,57",
  atendimento: "teste",
  data: "2026-01-01",
  vencimento: "2026-02-01",
  codigo: "170101",
  nbs: "114011200",
});
assert.equal(totals(f).total, 64257);
assert.match(detail(f), /642,57/);
assert.throws(() => cents("-1"));
assert.throws(() => validate({ ...f, documento: f.cnpj }));
assert.throws(() => validate({ ...f, codigo: "abc" }));
const { privateKey: key, publicKey: cert } = generateKeyPairSync("rsa", {
  modulusLength: 2048,
  privateKeyEncoding: { type: "pkcs8", format: "pem" },
  publicKeyEncoding: { type: "spki", format: "pem" },
});
process.env.NFSE_MASTER_KEY = randomBytes(32).toString("base64");
const cipher = seal("a", f.cnpj, { key, cert });
assert.throws(() => open("b", f.cnpj, cipher));
const signed = dps(f, 1, false, open("a", f.cnpj, cipher));
assert.equal(signed.id.length, 45);
assert.match(signed.xml, /&lt;A&gt;/);
assert.match(signed.xml, /<vServ>642.57</);
assert.match(signed.xml, /<tpAmb>2</);
const verify = new SignedXml({ publicCert: cert });
verify.loadSignature(signed.xml.match(/<Signature .*<\/Signature>/)![0]);
assert(verify.checkSignature(signed.xml));
assert(!verify.checkSignature(signed.xml.replace("642.57", "643.57")));
assert(validKey("1".repeat(50)));
if (process.env.TEST_DPS) writeFileSync(process.env.TEST_DPS, signed.xml);
console.log("NFS-e: valores, rejeições, isolamento e assinatura verificados");
