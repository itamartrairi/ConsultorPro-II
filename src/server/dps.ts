import { SignedXml } from "xml-crypto";
import forge from "node-forge";
import { request } from "node:https";
import { gzipSync, gunzipSync } from "node:zlib";
import { type Form, cents, totals, detail } from "../features/nfse/model";

export function readA1(file: string, password: string, cnpj: string) {
  const p12 = forge.pkcs12.pkcs12FromAsn1(
    forge.asn1.fromDer(forge.util.decode64(file)),
    false,
    password,
  );
  const bags = p12.safeContents.flatMap((c) => c.safeBags);
  const key = bags.find((b) => b.key)?.key;
  const cert = bags.find(
    (b) => b.cert && key && b.cert.publicKey.n.compareTo(key.n) === 0,
  )?.cert;
  if (
    !cert ||
    !cert.subject.getField("CN")?.value.endsWith(":" + cnpj) ||
    cert.validity.notAfter < new Date() ||
    cert.validity.notBefore > new Date()
  )
    throw Error("A1");
  return {
    key: forge.pki.privateKeyToPem(key),
    cert: forge.pki.certificateToPem(cert),
  };
}
type Credentials = ReturnType<typeof readA1>;
const esc = (v: string) =>
  v.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;");
export function dps(
  f: Form,
  n: number,
  prod: boolean,
  credentials: Credentials,
) {
  const id =
    "DPS" + f.municipio + "2" + f.cnpj + f.serie + String(n).padStart(15, "0");
  const time =
    new Date(Date.now() - 10800000).toISOString().slice(0, 19) + "-03:00";
  const doc = f.documento.length === 11 ? "CPF" : "CNPJ";
  const xml =
    `<DPS xmlns="http://www.sped.fazenda.gov.br/nfse" versao="1.01"><infDPS Id="${id}">
  <tpAmb>${prod ? 1 : 2}</tpAmb><dhEmi>${time}</dhEmi><verAplic>ConsultorPro_1</verAplic><serie>${f.serie}</serie><nDPS>${n}</nDPS><dCompet>${f.data}</dCompet><tpEmit>1</tpEmit><cLocEmi>${f.municipio}</cLocEmi>
  <prest><CNPJ>${f.cnpj}</CNPJ><regTrib><opSimpNac>3</opSimpNac><regApTribSN>1</regApTribSN><regEspTrib>0</regEspTrib></regTrib></prest>
  <toma><${doc}>${f.documento}</${doc}><xNome>${esc(f.tomador)}</xNome></toma>
  <serv><locPrest><cLocPrestacao>${f.local}</cLocPrestacao></locPrest><cServ><cTribNac>${f.codigo}</cTribNac>${f.municipal ? "<cTribMun>" + f.municipal + "</cTribMun>" : ""}<xDescServ>${esc(detail(f))}</xDescServ><cNBS>${f.nbs}</cNBS></cServ></serv>
  <valores><vServPrest><vServ>${(totals(f).total / 100).toFixed(2)}</vServ></vServPrest><trib><tribMun><tribISSQN>1</tribISSQN><tpRetISSQN>1</tpRetISSQN></tribMun><totTrib><pTotTribSN>${(cents(f.aliquota) / 100).toFixed(2)}</pTotTribSN></totTrib></trib></valores></infDPS></DPS>`.replace(
      />\s+</g,
      "><",
    );
  const canonicalizationAlgorithm =
    "http://www.w3.org/TR/2001/REC-xml-c14n-20010315";
  const signer = new SignedXml({
    privateKey: credentials.key,
    publicCert: credentials.cert,
    canonicalizationAlgorithm,
    signatureAlgorithm: "http://www.w3.org/2001/04/xmldsig-more#rsa-sha256",
  });
  signer.addReference({
    xpath: "//*[local-name()='infDPS']",
    transforms: [
      "http://www.w3.org/2000/09/xmldsig#enveloped-signature",
      canonicalizationAlgorithm,
    ],
    digestAlgorithm: "http://www.w3.org/2001/04/xmlenc#sha256",
  });
  signer.computeSignature(xml);
  return { id, xml: signer.getSignedXml() };
}
export function sefin(
  prod: boolean,
  cred: Credentials,
  path: string,
  xml?: string,
): Promise<any> {
  const url = prod
    ? "https://sefin.nfse.gov.br/SefinNacional"
    : "https://sefin.producaorestrita.nfse.gov.br/API/SefinNacional";
  return new Promise((resolve, reject) => {
    const req = request(
      url + path,
      {
        ...cred,
        signal: AbortSignal.timeout(12000),
        method: xml ? "POST" : "GET",
        headers: {
          "Content-Type": "application/json",
          Accept: "application/json",
        },
      },
      (res) => {
        let data = "";
        res.setEncoding("utf8");
        res.on("data", (c) => {
          data += c;
          if (data.length > 1200000) res.destroy(Error());
        });
        res.on("error", reject);
        res.on("end", () => {
          try {
            const result = JSON.parse(data);
            if (
              res.statusCode === 400 &&
              xml &&
              result.erros?.length &&
              !result.chaveAcesso
            )
              return resolve({ erros: result.erros });
            if (
              ![200, 201].includes(res.statusCode!) ||
              !validKey(result.chaveAcesso)
            )
              return reject(Error());
            resolve(result);
          } catch {
            reject(Error());
          }
        });
      },
    );
    req.on("error", reject);
    req.end(
      xml
        ? JSON.stringify({ dpsXmlGZipB64: gzipSync(xml).toString("base64") })
        : undefined,
    );
  });
}
export const validKey = (key: string) => /^[A-Z0-9]{50}$/.test(key);
export function unpack(data: string, id: string, key: string) {
  const xml = gunzipSync(Buffer.from(data, "base64"), {
    maxOutputLength: 2000000,
  }).toString();
  if (!xml.includes('Id="' + id + '"') || !xml.includes('Id="NFS' + key + '"'))
    throw Error();
  return xml;
}
