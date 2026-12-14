import { createCipheriv, createDecipheriv, randomBytes } from "node:crypto";
function master() {
  const key = Buffer.from(process.env.NFSE_MASTER_KEY || "", "base64");
  if (key.length !== 32) throw Error("Chave de proteção indisponível.");
  return key;
}
export function seal(
  uid: string,
  cnpj: string,
  credentials: { key: string; cert: string },
) {
  const iv = randomBytes(12),
    cipher = createCipheriv("aes-256-gcm", master(), iv);
  cipher.setAAD(Buffer.from(uid + ":" + cnpj));
  return Buffer.concat([
    iv,
    cipher.update(JSON.stringify(credentials)),
    cipher.final(),
    cipher.getAuthTag(),
  ]).toString("base64");
}
export function open(
  uid: string,
  cnpj: string,
  value: string,
): { cert: string; key: string } {
  const buf = Buffer.from(value, "base64"),
    cipher = createDecipheriv("aes-256-gcm", master(), buf.subarray(0, 12));
  cipher.setAAD(Buffer.from(uid + ":" + cnpj));
  cipher.setAuthTag(buf.subarray(-16));
  return JSON.parse(
    Buffer.concat([
      cipher.update(buf.subarray(12, -16)),
      cipher.final(),
    ]).toString(),
  );
}

export function vaultReady() {
  try {
    const probe = randomBytes(16).toString("hex");
    const value = seal("check", "check", { key: probe, cert: "" });
    return open("check", "check", value).key === probe;
  } catch {
    return false;
  }
}
