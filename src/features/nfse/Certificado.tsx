import React, {useRef, useState} from "react";
import {cleanDigits, formatCNPJ} from "../../lib/formatters/br";

type Info = {cnpj:string; expires:string};
type Props = {
  cnpj:string;
  status:{cnpj:string; enabled?:boolean; expires?:string; version?:string};
  save:(data:{file:string; password:string; previous:string})=>Promise<void>;
};

function encode(file:File):Promise<string> {
  if (!/\.(pfx|p12)$/i.test(file.name) || !file.size || file.size > 262144)
    throw Error("Use um arquivo .pfx ou .p12 de até 256 KB.");
  return new Promise((resolve,reject)=>{
    const reader=new FileReader();
    reader.onerror=()=>reject(Error("Não foi possível ler o arquivo."));
    reader.onload=()=>resolve(String(reader.result).split(",")[1]);
    reader.readAsDataURL(file);
  });
}

function inspect(file:string,password:string):Promise<Info>{
  const worker=new Worker(new URL("./a1.worker.ts",import.meta.url),{type:"module"});
  return new Promise<Info>((resolve,reject)=>{
    const timer=setTimeout(()=>reject(Error("Tempo de validação esgotado.")),15000);
    worker.onerror=()=>{clearTimeout(timer);reject(Error("Falha na validação local."));};
    worker.onmessage=({data})=>{
      clearTimeout(timer);
      if(data.error)reject(Error(data.error));
      else resolve(data);
    };
    worker.postMessage({file,password});
  }).finally(()=>worker.terminate());
}
const validity=(value:string)=>new Date(value).toLocaleDateString("pt-BR");
export default function Certificado({cnpj,status,save}:Props){
  const input=useRef<HTMLInputElement>(null), secret=useRef<HTMLInputElement>(null);
  const [info,show]=useState<Info|null>(null);
  const [busy,lock]=useState(false), [message,tell]=useState("");
  const same=!!info && info.cnpj===cleanDigits(cnpj) && (!status.cnpj || info.cnpj===status.cnpj);
  function reset(){show(null);tell("");}
  function clear(){
    if(input.current)input.current.value="";
    if(secret.current)secret.current.value="";
    reset();
  }
  async function perform(upload:boolean){
    if (busy) return;
    lock(true);tell("");
    try{
      const selected=input.current?.files?.[0], password=secret.current?.value;
      if(!selected||!password)throw Error("Selecione o certificado e informe a senha.");
      const file=await encode(selected);
      const result=await inspect(file,password);
      if(!input.current)return;
      show(result);
      if(upload){
        if(!same || !status.enabled || result.cnpj!==info?.cnpj || result.expires!==info.expires)
          throw Error("Valide novamente o certificado.");
        if(!confirm((status.cnpj?"Substituir o certificado":"Salvar o certificado")+" de "+formatCNPJ(result.cnpj)+" no servidor? Será necessário homologar antes de emitir."))return;
        await save({file,password,previous:status.version||""});
        clear();tell("Certificado salvo. Faça a homologação antes da emissão real.");
      }
    }catch(e){show(null);tell((e as Error).message);}
    finally{lock(false);}
  }
  return <fieldset className="space-y-3 rounded-xl border border-slate-200 bg-slate-50 p-4 min-w-0" disabled={busy}>
    <h2 className="font-bold">Certificado digital A1</h2>
    {status.cnpj && <p className="text-sm">Vinculado a {formatCNPJ(status.cnpj)}
      {status.expires && (Date.parse(status.expires)<=Date.now()?" · Vencido em ":" · Válido até ")+validity(status.expires)}</p>}
    <p className="text-sm">A validação ocorre neste navegador. Só ao salvar ou substituir, o arquivo e a senha são enviados por conexão segura. O servidor protege a chave privada com criptografia e descarta a senha.</p>
    <div className="grid gap-3 md:grid-cols-2">
      <label className="text-sm font-semibold">Anexar certificado (.pfx ou .p12)
        <input type="file" ref={input} accept=".pfx,.p12" onChange={()=>{reset();if(secret.current)secret.current.value="";}}
          className="mt-1 block w-full rounded-lg border bg-white p-2 text-sm file:mr-2 file:font-semibold file:text-blue-700"/>
      </label>
      <label className="text-sm font-semibold">Senha do certificado
        <input type="password" ref={secret} autoComplete="off" maxLength={512} onChange={reset}
          className="mt-1 block w-full rounded-lg border bg-white p-2.5 text-sm"/>
      </label>
    </div>
    {info&&<div role="status" className="rounded-lg bg-white p-3 text-sm">
      <strong>{formatCNPJ(info.cnpj)} · Válido até {validity(info.expires)}</strong>
      <p>Senha, chave e datas verificadas localmente. Certificado ainda não salvo.</p>
      {!same&&<p className="text-amber-800">Confira o CNPJ do prestador e salve a configuração antes de vincular o A1 da mesma empresa.</p>}
    </div>}
    {status.enabled && !status.cnpj && <p className="text-sm text-emerald-800">Servidor e criptografia verificados. Selecione e valide o A1 para poder salvá-lo.</p>}
    {!status.enabled&&<p className="text-sm text-amber-800">Validação local disponível. Para salvar, configure o Firebase Admin e a chave de proteção no servidor.</p>}
    {message&&<p role="status" className="text-sm font-medium">{message}</p>}
    <div className="flex flex-wrap gap-2">
      <button type="button" className="rounded-lg border bg-white px-3 py-2 text-sm font-semibold" onClick={()=>perform(false)}>{busy?"Processando…":"Validar certificado"}</button>
      <button type="button" disabled={!same||!status.enabled} className="rounded-lg bg-blue-700 px-3 py-2 text-sm font-semibold text-white disabled:opacity-50" onClick={()=>perform(true)}>{status.cnpj?"Substituir certificado":"Salvar certificado"}</button>
      <button type="button" className="px-3 py-2 text-sm" onClick={clear}>Limpar seleção</button>
    </div>
  </fieldset>
}
