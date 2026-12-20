/**
 * Gera a versão para imprimir / salvar em PDF de um documento do método.
 * Abre uma janela com o documento formatado e chama a impressão do navegador
 * (o consultor escolhe "Salvar como PDF").
 */
import type { DocumentoMetodo, Ferramenta, ValorCampo } from './tipos';
import { dataBR } from './dadosConectados';

const esc = (s: any) => String(s ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c] as string));
const multi = (s: any) => esc(s).replace(/\n/g, '<br>');

function moeda(v: any): string {
  const n = Number(String(v ?? '').replace(/[^\d,.-]/g, '').replace(/\.(?=\d{3}(\D|$))/g, '').replace(',', '.'));
  if (!String(v ?? '').trim() || Number.isNaN(n)) return esc(v);
  return n.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' });
}

function valorTexto(tipo: string, v: ValorCampo | undefined): string {
  if (v === undefined || v === null || v === '') return '<span class="vazio">—</span>';
  if (tipo === 'data') return esc(dataBR(v as string) || v);
  if (tipo === 'moeda') return moeda(v);
  if (Array.isArray(v)) return (v as any[]).map(esc).join(', ');
  return multi(v);
}

function tabela(campo: any, linhas: Record<string, string>[] = []): string {
  const cols = campo.colunas || [];
  const uteis = linhas.filter(l => Object.values(l || {}).some(x => String(x || '').trim()));
  if (!uteis.length) return '<p class="vazio">Sem itens.</p>';
  return `<table><thead><tr>${cols.map((c: any) => `<th style="${c.largura ? `width:${c.largura}` : ''}">${esc(c.label)}</th>`).join('')}</tr></thead>
  <tbody>${uteis.map(l => `<tr>${cols.map((c: any) => `<td>${c.tipo === 'data' ? esc(dataBR(l[c.id]) || l[c.id] || '') : multi(l[c.id] || '')}</td>`).join('')}</tr>`).join('')}</tbody></table>`;
}

function checks(campo: any, marcados: string[] = []): string {
  return `<ul class="checks">${(campo.opcoes || []).map((o: string) => `<li>${marcados.includes(o) ? '☑' : '☐'} ${esc(o)}</li>`).join('')}</ul>`;
}

function corpoDocumento(f: Ferramenta, d: DocumentoMetodo, slides: boolean): string {
  return f.secoes.map(s => {
    const campos = s.campos.map(c => {
      const v = d.dados[c.id];
      if (c.tipo === 'tabela') return `<div class="campo largo"><div class="rotulo">${esc(c.label)}</div>${tabela(c, v as any)}</div>`;
      if (c.tipo === 'checks') return `<div class="campo largo"><div class="rotulo">${esc(c.label)}</div>${checks(c, v as any)}</div>`;
      return `<div class="campo ${c.largo || c.tipo === 'textarea' ? 'largo' : ''}"><div class="rotulo">${esc(c.label)}</div><div class="valor">${valorTexto(c.tipo, v)}</div></div>`;
    }).join('');
    return `<section class="${slides ? 'slide' : ''}"><h2>${esc(s.titulo)}</h2><div class="grade">${campos}</div></section>`;
  }).join('');
}

function corpoContrato(d: DocumentoMetodo): string {
  const v = (k: string) => esc(d.dados[k] as string) || '__________';
  const op = (d.dados.opcionais as string[]) || [];
  let n = 0;
  const cl = (titulo: string, texto: string) => `<h3>Cláusula ${++n}ª — ${titulo}</h3><p>${texto}</p>`;
  return `
  <p class="aviso">Modelo para adaptação. Antes de assinar, peça a um advogado que revise o texto e ajuste ao seu caso.</p>
  <p><b>CONTRATANTE:</b> ${v('contratanteNome')}, inscrito(a) no CPF/CNPJ ${v('contratanteDoc')}, com endereço em ${v('contratanteEndereco')}${d.dados.contratanteRepresentante ? `, neste ato representado(a) por ${v('contratanteRepresentante')}` : ''}.</p>
  <p><b>CONTRATADA:</b> ${v('contratadaNome')}, inscrito(a) no CPF/CNPJ ${v('contratadaDoc')}, com endereço em ${v('contratadaEndereco')}.</p>
  <p>As partes acima firmam o presente Contrato de Prestação de Serviços de Consultoria, regido pelas cláusulas abaixo e pelo Código Civil brasileiro.</p>
  ${cl('Do objeto', `A CONTRATADA prestará à CONTRATANTE serviços de consultoria empresarial com o seguinte tema: ${multi(d.dados.objeto) || '__________'}. A proposta aprovada integra este contrato. Serviços fora desse escopo dependem de acordo por escrito.`)}
  ${cl('Do prazo', `Os serviços começam ${v('inicio')} e têm prazo estimado de ${v('prazo')}. Atrasos causados pela falta de informações, acessos ou aprovações da CONTRATANTE prorrogam o prazo pelo mesmo período.`)}
  ${cl('Da forma de execução', `Os serviços serão executados de forma ${v('modalidade').toLowerCase()}, conforme o cronograma combinado, com autonomia técnica da CONTRATADA e sem vínculo de subordinação.`)}
  ${cl('Das obrigações da CONTRATADA', 'Executar os serviços com técnica e boa-fé; manter a CONTRATANTE informada sobre o andamento; entregar os materiais previstos nos prazos combinados; emitir o documento fiscal correspondente a cada pagamento, quando aplicável.')}
  ${cl('Das obrigações da CONTRATANTE', 'Fornecer em tempo hábil as informações e materiais necessários; indicar um responsável pelo acompanhamento; participar das reuniões combinadas; efetuar os pagamentos nas datas acordadas; responder pelas decisões de negócio e pela execução das recomendações.')}
  ${cl('Do valor e do pagamento', `Pelos serviços, a CONTRATANTE pagará o valor total de ${moeda(d.dados.valor) || '__________'}, da seguinte forma: ${v('pagamento')}. Em caso de atraso, incidirá multa de ${esc(d.dados.multa || '2')}% sobre o valor devido e juros de ${esc(d.dados.juros || '1')}% ao mês, podendo a CONTRATADA suspender os serviços até a regularização.`)}
  ${op.includes('Confidencialidade') ? cl('Da confidencialidade', 'As partes manterão em sigilo as informações de negócio, financeiras e estratégicas a que tiverem acesso em razão deste contrato, durante sua vigência e após o seu término.') : ''}
  ${op.includes('Proteção de dados (LGPD)') ? cl('Da proteção de dados', 'Os dados pessoais compartilhados serão usados somente para a execução deste contrato, conforme a Lei nº 13.709/2018 (LGPD), e eliminados quando não forem mais necessários.') : ''}
  ${op.includes('Propriedade dos materiais') ? cl('Dos materiais', 'Os materiais entregues poderão ser usados livremente pela CONTRATANTE em seu negócio. Métodos, modelos e ferramentas próprios da CONTRATADA continuam de sua titularidade.') : ''}
  ${op.includes('Sem garantia de resultado financeiro') ? cl('Dos resultados', 'A CONTRATADA se compromete com a qualidade técnica dos serviços. Os resultados financeiros dependem também de fatores de mercado e da execução pela CONTRATANTE, não sendo garantidos.') : ''}
  ${op.includes('Rescisão com aviso prévio') ? cl('Da rescisão', `Qualquer das partes poderá encerrar este contrato mediante aviso por escrito com ${esc(d.dados.avisoPrevio || '15')} dias de antecedência, sendo devidos os valores dos serviços já prestados.`) : ''}
  ${cl('Do foro', `Fica eleito o foro da comarca de ${v('foro')} para resolver questões deste contrato.`)}
  <p style="margin-top:28px">${v('local')}, ${esc(dataBR(d.dados.data as string)) || '___/___/_____'}.</p>
  <div class="assinaturas">
    <div><div class="linha"></div>CONTRATANTE<br>${v('contratanteNome')}</div>
    <div><div class="linha"></div>CONTRATADA<br>${v('contratadaNome')}</div>
  </div>
  <div class="assinaturas">
    <div><div class="linha"></div>Testemunha 1 — CPF</div>
    <div><div class="linha"></div>Testemunha 2 — CPF</div>
  </div>`;
}

export function imprimirDocumento(f: Ferramenta, d: DocumentoMetodo) {
  const slides = f.impressao === 'slides';
  const contrato = f.impressao === 'contrato';
  const corpo = contrato ? corpoContrato(d) : corpoDocumento(f, d, slides);
  const html = `<!DOCTYPE html><html lang="pt-BR"><head><meta charset="utf-8"><title>${esc(f.titulo)} — ${esc(d.empresaNome)}</title>
  <style>
    @page { size: ${slides ? 'A4 landscape' : 'A4'}; margin: 16mm; }
    * { box-sizing: border-box; }
    body { font-family: 'Segoe UI', Arial, sans-serif; color: #1e293b; font-size: 11.5pt; line-height: 1.5; margin: 0; }
    header { border-bottom: 3px solid #059669; padding-bottom: 10px; margin-bottom: 18px; }
    header small { color: #059669; font-weight: 800; letter-spacing: .12em; text-transform: uppercase; font-size: 8.5pt; }
    h1 { margin: 2px 0 0; font-size: 20pt; }
    header .cliente { color: #475569; font-weight: 600; }
    h2 { font-size: 13pt; color: #065f46; border-left: 4px solid #10b981; padding-left: 8px; margin: 22px 0 10px; }
    h3 { font-size: 11.5pt; margin: 16px 0 4px; }
    section { break-inside: avoid-page; }
    .slide { break-after: page; min-height: 150mm; }
    .slide h2 { font-size: 22pt; border: 0; padding: 0; }
    .slide .valor { font-size: 14pt; }
    .grade { display: grid; grid-template-columns: 1fr 1fr; gap: 8px 18px; }
    .campo.largo { grid-column: 1 / -1; }
    .rotulo { font-size: 8.5pt; font-weight: 700; text-transform: uppercase; color: #64748b; letter-spacing: .05em; }
    .valor { padding: 2px 0 6px; border-bottom: 1px solid #e2e8f0; min-height: 22px; }
    .vazio { color: #94a3b8; }
    table { width: 100%; border-collapse: collapse; margin-top: 4px; font-size: 10pt; }
    th { background: #ecfdf5; color: #065f46; text-align: left; padding: 6px; border: 1px solid #d1fae5; }
    td { padding: 6px; border: 1px solid #e2e8f0; vertical-align: top; }
    ul.checks { list-style: none; padding: 0; margin: 4px 0; columns: 2; }
    .aviso { background: #fffbeb; border: 1px solid #fde68a; padding: 8px 10px; font-size: 9.5pt; border-radius: 6px; }
    .assinaturas { display: flex; gap: 40px; margin-top: 46px; text-align: center; font-size: 10pt; }
    .assinaturas > div { flex: 1; }
    .linha { border-top: 1px solid #334155; margin-bottom: 4px; }
    footer { margin-top: 28px; font-size: 8.5pt; color: #94a3b8; text-align: center; }
  </style></head><body>
  <header><small>${contrato ? 'Contrato de prestação de serviços de consultoria' : 'Consultoria Empresarial'}</small>
    <h1>${esc(f.titulo)}</h1><div class="cliente">${esc(d.empresaNome)} · ${esc(dataBR(d.atualizadoEm) || '')}</div></header>
  ${corpo}
  <footer>Gerado pelo Consultoria Pro</footer>
  <script>window.onload = function () { setTimeout(function () { window.print(); }, 300); };</script>
  </body></html>`;
  const janela = window.open('', '_blank');
  if (!janela) {
    alert('O navegador bloqueou a janela de impressão. Permita pop-ups para este site e tente de novo.');
    return;
  }
  janela.document.open();
  janela.document.write(html);
  janela.document.close();
}
