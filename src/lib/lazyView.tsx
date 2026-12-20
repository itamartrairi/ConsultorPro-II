import React, { Suspense, lazy, type ComponentType } from 'react';

const RECARREGOU_KEY = 'lazyView:recarregou';

/**
 * Cria uma tela carregada sob demanda, já com o aviso de "carregando".
 * Se o arquivo da tela não existir mais (o site foi atualizado com a aba aberta),
 * recarrega a página uma vez para buscar a versão nova.
 */
export function lazyView<P extends object>(loader: () => Promise<{ default: ComponentType<P> }>) {
  const Tela = lazy(async () => {
    try {
      const mod = await loader();
      try { sessionStorage.removeItem(RECARREGOU_KEY); } catch {}
      return mod;
    } catch (erro) {
      let jaRecarregou = false;
      try { jaRecarregou = sessionStorage.getItem(RECARREGOU_KEY) === '1'; } catch {}
      if (!jaRecarregou) {
        try { sessionStorage.setItem(RECARREGOU_KEY, '1'); } catch {}
        window.location.reload();
        return new Promise<never>(() => {});
      }
      throw erro;
    }
  });

  const TelaComCarregamento = (props: P) => (
    <Suspense
      fallback={
        <div className="flex items-center justify-center gap-3 py-16 text-sm font-semibold text-slate-400">
          <span className="w-4 h-4 rounded-full border-2 border-emerald-500 border-t-transparent animate-spin" />
          Carregando…
        </div>
      }
    >
      <Tela {...props} />
    </Suspense>
  );
  return TelaComCarregamento;
}
