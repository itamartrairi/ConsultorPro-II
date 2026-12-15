import assert from "node:assert/strict";
import { indexarAtendimentos, pesquisarAtendimentos } from "../src/features/nfse/pesquisa";
const base = {ownerId:"u",empresaId:"e",dataDiagnostico:"2026-12-01"};
const indice = indexarAtendimentos([
  {...base,id:"d1",nomeProjeto:"Pós-crédito",dadosConsultoria:{codigoSgf:"CE-042"}},
  {...base,id:"d2",nomeProjeto:"Finanças"},
  {...base,id:"d3",empresaId:"outra",nomeEmpresa:"Ótica Central"},
], [{id:"e",ownerId:"u",dataCadastro:null,nome:"Padaria São José",
  cnpj:"12.345.678/0001-99",nomeFantasia:"Pão & Cia",representante:"Luís Silva",
  cpfRepresentante:"123.456.789-00",razaoSocial:"Alimentos LTDA"}]);
const ids = (q:string) => pesquisarAtendimentos(indice,q).map(x=>x.id);
for(const q of [" jose   SAO ","pao cia","12345678000199","12.345.678/0001-99","12345678900","silva luis","alimentos"])
  assert.deepEqual(ids(q), ["d1","d2"]);
assert.deepEqual(ids("ce042"),["d1"]);
assert.deepEqual(ids("pos credito"),["d1"]);
assert.deepEqual(ids("financas jose"),["d2"]);
assert.deepEqual(ids("otica"),["d3"]);
assert.deepEqual(ids("zzzxsemresultado927"),[]);
assert.deepEqual(ids("   "),["d1","d2","d3"]);
console.log("Pesquisa NFS-e OK");
