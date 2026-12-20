/**
 * Bibliotecas pesadas (Excel e PDF) carregadas sob demanda.
 *
 * Antes elas eram baixadas na abertura do app (~1,4 MB). Agora são buscadas em
 * segundo plano logo depois que o app abre (precarregarBibliotecasPesadas) e, se o
 * consultor clicar antes disso, a função espera o carregamento (garantirBibliotecasPesadas).
 *
 * As variáveis abaixo são "live bindings": quem importa vê o valor depois de carregado.
 */
import type * as XLSXTypes from 'xlsx';
import type { jsPDF as JsPDFClass } from 'jspdf';
import type autoTableFn from 'jspdf-autotable';

export let XLSX: typeof XLSXTypes = undefined as unknown as typeof XLSXTypes;
export let jsPDF: typeof JsPDFClass = undefined as unknown as typeof JsPDFClass;
export type jsPDF = JsPDFClass;
export let autoTable: typeof autoTableFn = undefined as unknown as typeof autoTableFn;

let carregando: Promise<void> | null = null;

export function bibliotecasPesadasProntas(): boolean {
  return !!(XLSX && jsPDF && autoTable);
}

export function garantirBibliotecasPesadas(): Promise<void> {
  if (bibliotecasPesadasProntas()) return Promise.resolve();
  if (!carregando) {
    carregando = Promise.all([import('xlsx'), import('jspdf'), import('jspdf-autotable')])
      .then(([xlsxMod, jspdfMod, autoTableMod]) => {
        XLSX = ((xlsxMod as any).utils ? xlsxMod : (xlsxMod as any).default) as typeof XLSXTypes;
        jsPDF = jspdfMod.jsPDF;
        autoTable = autoTableMod.default;
      })
      .catch((erro) => {
        carregando = null;
        throw erro;
      });
  }
  return carregando;
}

/** Começa a baixar as bibliotecas quando o navegador estiver ocioso. */
export function precarregarBibliotecasPesadas(): void {
  const iniciar = () => { garantirBibliotecasPesadas().catch(() => {}); };
  const w = window as any;
  if (typeof w.requestIdleCallback === 'function') w.requestIdleCallback(iniciar, { timeout: 4000 });
  else setTimeout(iniciar, 2000);
}
