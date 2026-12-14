import { readFileSync } from "node:fs";
import { getAdminDb, getAdminApp } from "../src/server/firebaseAdmin";
import { readA1 } from "../src/server/dps";
import { seal } from "../src/server/nfseVault";
import { isValidCNPJ } from "../src/lib/formatters/br";
async function configure() {
  const [uid, cnpj, file] = process.argv.slice(2);
  if (
    !uid ||
    !isValidCNPJ(cnpj) ||
    cnpj.length !== 14 ||
    !file ||
    !process.env.NFSE_A1_PASSWORD
  )
    throw Error();
  const account = await getAdminApp()!.auth().getUser(uid);
  if (
    !account.emailVerified ||
    account.disabled ||
    account.email !== process.env.NFSE_OWNER_EMAIL
  )
    throw Error();
  const cred = readA1(
    readFileSync(file).toString("base64"),
    process.env.NFSE_A1_PASSWORD,
    cnpj,
  );
  await getAdminDb()!
    .collection("nfseVault")
    .doc(uid)
    .set({ cnpj, encrypted: seal(uid, cnpj, cred), production: false });
  console.log("A1 protegido. Apenas homologação liberada.");
}
configure().catch(() => {
  console.error(
    "Configuração recusada. Confira a conta, o A1, a validade, o CNPJ e as variáveis privadas.",
  );
  process.exitCode = 1;
});
