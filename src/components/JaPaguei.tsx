import React, { useState } from 'react';
import { mensagemDaCompra, SituacaoCompra } from '../lib/licencaCompra';

/** "Já paguei": confere a compra pelo e-mail usado na Kiwify e libera o acesso na hora. */
export function JaPaguei({ emailInicial, onVerificar }: { emailInicial: string; onVerificar: (email: string) => Promise<SituacaoCompra> }) {
  const [email, setEmail] = useState(emailInicial);
  const [carregando, setCarregando] = useState(false);
  const [resultado, setResultado] = useState<SituacaoCompra | null>(null);

  const enviar = async (e: React.FormEvent) => {
    e.preventDefault();
    setCarregando(true);
    setResultado(null);
    try { setResultado(await onVerificar(email)); } catch { setResultado('offline'); }
    setCarregando(false);
  };

  return (
    <form onSubmit={enviar} className="text-left border border-slate-200 rounded-2xl p-4 space-y-3">
      <label htmlFor="ja-paguei-email" className="block text-sm font-bold text-slate-700">Já paguei. Liberar meu acesso</label>
      <p className="text-sm text-slate-500">Informe o e-mail que você usou na compra.</p>
      <input
        id="ja-paguei-email" type="email" required autoComplete="email" value={email}
        onChange={e => setEmail(e.target.value)}
        className="w-full h-11 px-3 rounded-xl border border-slate-300 text-base text-slate-800 focus:outline-none focus:ring-2 focus:ring-emerald-500"
      />
      <button type="submit" disabled={carregando} className="w-full h-11 rounded-xl bg-slate-800 hover:bg-slate-900 text-white font-bold disabled:opacity-60">
        {carregando ? 'Verificando...' : 'Verificar pagamento'}
      </button>
      {resultado && <p role="status" className={`text-sm font-medium ${resultado === 'ativa' ? 'text-emerald-700' : 'text-rose-700'}`}>{mensagemDaCompra(resultado)}</p>}
    </form>
  );
}
