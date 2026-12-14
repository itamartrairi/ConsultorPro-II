import assert from "node:assert/strict";
import forge from "node-forge";
import { inspectA1 } from "../src/features/nfse/a1";
import { readA1 } from "../src/server/dps";
import { open, seal } from "../src/server/nfseVault";
import { randomBytes, X509Certificate, createPrivateKey } from "node:crypto";

const cnpj = "11222333000181";
const password = randomBytes(18).toString("hex");
const keys = forge.pki.rsa.generateKeyPair(2048);
function fixture(offset: number) {
  const cert = forge.pki.createCertificate();
  const name = [{name:"commonName",value:"TESTE:"+cnpj}];
  cert.setSubject(name);
  cert.setIssuer(name);
  cert.serialNumber = "01";
  cert.publicKey = keys.publicKey;
  cert.validity.notBefore = new Date(Date.now() + offset - 86400000);
  cert.validity.notAfter = new Date(Date.now() + offset);
  cert.sign(keys.privateKey, forge.md.sha256.create());
  const pfx = forge.pkcs12.toPkcs12Asn1(keys.privateKey, [cert], password, {algorithm:"3des"});
  return forge.util.encode64(forge.asn1.toDer(pfx).getBytes());
}
const valid = fixture(3600000);
assert.equal(inspectA1(valid,password).cnpj,cnpj);
assert.throws(()=>inspectA1(valid,"errada"),/senha/);
assert.throws(()=>inspectA1("123",password),/arquivo/);
assert.throws(()=>inspectA1(valid,password,"04252011000110"),/difere/);
assert.throws(()=>inspectA1(fixture(-3600000),password),/vencido/);
assert.throws(()=>inspectA1(fixture(172800000),password),/vigente/);
const pair = readA1(valid,password,cnpj);
assert(new X509Certificate(pair.cert).checkPrivateKey(createPrivateKey(pair.key)));
process.env.NFSE_MASTER_KEY = randomBytes(32).toString("base64");
const stored = seal("uid",cnpj,pair);
assert(!stored.includes(password));
assert.deepEqual(open("uid",cnpj,stored), pair);
assert.throws(()=>open("outro",cnpj,stored));
console.log("A1: senha, formato, CNPJ, vigência, par de chaves e isolamento verificados.");
