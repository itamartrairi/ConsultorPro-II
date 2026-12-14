import forge from "node-forge";
import { isValidCNPJ } from "../../lib/formatters/br";

export function inspectA1(file: string, password: string, expected?: string) {
  if (!file || file.length > 350000 || !password || password.length > 512)
    throw Error("Informe o arquivo A1 de até 256 KB e a senha.");
  let key, cert;
  try {
    const p12 = forge.pkcs12.pkcs12FromAsn1(
      forge.asn1.fromDer(forge.util.decode64(file)), false, password,
    );
    const bags = p12.safeContents.flatMap((c) => c.safeBags);
    key = bags.find((b) => b.key)?.key;
    cert = bags.find((b) => b.cert && key && b.cert.publicKey.n.compareTo(key.n) === 0)?.cert;
    if (!key || !cert || cert.getExtension("basicConstraints")?.cA) throw Error();
  } catch {
    throw Error("Confira a senha e o arquivo A1 com chave privada RSA.");
  }
  const cnpj = String(cert.subject.getField("CN")?.value || "").match(/:(\d{14})$/)?.[1];
  if (!cnpj || !isValidCNPJ(cnpj)) throw Error("O certificado não identifica um CNPJ válido.");
  if (expected && expected !== cnpj) throw Error("O CNPJ do certificado difere do prestador.");
  if (cert.validity.notAfter <= new Date()) throw Error("Certificado vencido.");
  if (cert.validity.notBefore > new Date()) throw Error("O certificado ainda não está vigente.");
  return {
    cnpj, expires: cert.validity.notAfter.toISOString(),
    credentials: {key: forge.pki.privateKeyToPem(key), cert: forge.pki.certificateToPem(cert)},
  };
}
