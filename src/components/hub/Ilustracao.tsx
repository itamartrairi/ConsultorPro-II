import React from 'react';
import type { LucideIcon } from 'lucide-react';

/**
 * Ilustrações leves (SVG desenhado no código, sem imagens externas) para os cartões
 * das páginas de etapa. Cada "cena" lembra o que a ferramenta faz: documento, gráfico,
 * calendário, pessoas, checklist, quadro kanban, alvo, conversa, contrato, nota fiscal...
 */
export type Cena =
  | 'documento' | 'grafico' | 'calendario' | 'pessoas' | 'checklist' | 'kanban'
  | 'alvo' | 'conversa' | 'contrato' | 'nota' | 'apresentacao' | 'formulario'
  | 'lupa' | 'engrenagem' | 'ajuda' | 'licenca' | 'medidor' | 'perguntas' | 'relatorio' | 'linhaTempo';

export type Tema = 'emerald' | 'sky' | 'violet' | 'amber' | 'rose' | 'indigo' | 'teal' | 'orange' | 'slate' | 'cyan';

const CORES: Record<Tema, { de: string; ate: string; forte: string; suave: string; texto: string }> = {
  emerald: { de: '#d1fae5', ate: '#a7f3d0', forte: '#059669', suave: '#6ee7b7', texto: '#065f46' },
  sky:     { de: '#e0f2fe', ate: '#bae6fd', forte: '#0284c7', suave: '#7dd3fc', texto: '#075985' },
  violet:  { de: '#ede9fe', ate: '#ddd6fe', forte: '#7c3aed', suave: '#c4b5fd', texto: '#5b21b6' },
  amber:   { de: '#fef3c7', ate: '#fde68a', forte: '#d97706', suave: '#fcd34d', texto: '#92400e' },
  rose:    { de: '#ffe4e6', ate: '#fecdd3', forte: '#e11d48', suave: '#fda4af', texto: '#9f1239' },
  indigo:  { de: '#e0e7ff', ate: '#c7d2fe', forte: '#4f46e5', suave: '#a5b4fc', texto: '#3730a3' },
  teal:    { de: '#ccfbf1', ate: '#99f6e4', forte: '#0d9488', suave: '#5eead4', texto: '#115e59' },
  orange:  { de: '#ffedd5', ate: '#fed7aa', forte: '#ea580c', suave: '#fdba74', texto: '#9a3412' },
  slate:   { de: '#f1f5f9', ate: '#e2e8f0', forte: '#475569', suave: '#cbd5e1', texto: '#334155' },
  cyan:    { de: '#cffafe', ate: '#a5f3fc', forte: '#0891b2', suave: '#67e8f9', texto: '#155e75' },
};

export const corDoTema = (t: Tema) => CORES[t];

function Papel({ x, y, w, h, c, linhas = 4 }: { x: number; y: number; w: number; h: number; c: any; linhas?: number }) {
  return (
    <g>
      <rect x={x + 4} y={y + 5} width={w} height={h} rx={8} fill="#0f172a" opacity={0.08} />
      <rect x={x} y={y} width={w} height={h} rx={8} fill="#fff" />
      <rect x={x + 10} y={y + 10} width={w * 0.45} height={7} rx={3.5} fill={c.forte} opacity={0.85} />
      {Array.from({ length: linhas }).map((_, i) => (
        <rect key={i} x={x + 10} y={y + 26 + i * 11} width={(w - 20) * (i % 3 === 2 ? 0.6 : 0.9)} height={5} rx={2.5} fill={c.suave} opacity={0.7} />
      ))}
    </g>
  );
}

function CenaSvg({ cena, c }: { cena: Cena; c: any }) {
  switch (cena) {
    case 'grafico':
    case 'relatorio':
      return (
        <g>
          <rect x={150} y={26} width={150} height={108} rx={10} fill="#fff" />
          {[38, 62, 48, 80, 70].map((h, i) => (
            <rect key={i} x={166 + i * 25} y={120 - h} width={15} height={h} rx={4} fill={i === 3 ? c.forte : c.suave} />
          ))}
          <polyline points="166,92 191,74 216,84 241,52 266,60" fill="none" stroke={c.texto} strokeWidth={2.5} strokeLinecap="round" />
          {cena === 'relatorio' && <Papel x={196} y={8} w={70} h={44} c={c} linhas={2} />}
        </g>
      );
    case 'calendario':
    case 'linhaTempo':
      return (
        <g>
          <rect x={150} y={22} width={150} height={116} rx={10} fill="#fff" />
          <rect x={150} y={22} width={150} height={24} rx={10} fill={c.forte} />
          {Array.from({ length: 12 }).map((_, i) => (
            <rect key={i} x={160 + (i % 4) * 34} y={56 + Math.floor(i / 4) * 26} width={26} height={18} rx={4}
              fill={i === 5 ? c.forte : c.de} />
          ))}
          {cena === 'linhaTempo' && <line x1={160} y1={130} x2={290} y2={130} stroke={c.texto} strokeWidth={3} strokeDasharray="6 5" />}
        </g>
      );
    case 'pessoas':
      return (
        <g>
          {[0, 1, 2].map(i => (
            <g key={i} transform={`translate(${170 + i * 42}, ${i === 1 ? 40 : 56})`}>
              <circle cx={18} cy={18} r={16} fill={i === 1 ? c.forte : c.suave} />
              <rect x={0} y={40} width={36} height={44} rx={14} fill={i === 1 ? c.forte : c.suave} opacity={0.9} />
              <circle cx={18} cy={18} r={9} fill="#fff" opacity={0.5} />
            </g>
          ))}
        </g>
      );
    case 'checklist':
      return (
        <g>
          <rect x={155} y={18} width={140} height={122} rx={10} fill="#fff" />
          {[0, 1, 2, 3].map(i => (
            <g key={i}>
              <rect x={168} y={32 + i * 26} width={16} height={16} rx={4} fill={i < 3 ? c.forte : c.de} />
              {i < 3 && <polyline points={`${172},${40 + i * 26} ${175},${44 + i * 26} ${181},${36 + i * 26}`} fill="none" stroke="#fff" strokeWidth={2.4} strokeLinecap="round" />}
              <rect x={192} y={36 + i * 26} width={i % 2 ? 70 : 90} height={7} rx={3.5} fill={c.suave} />
            </g>
          ))}
        </g>
      );
    case 'kanban':
      return (
        <g>
          {[0, 1, 2].map(col => (
            <g key={col}>
              <rect x={150 + col * 52} y={20} width={46} height={120} rx={8} fill="#fff" opacity={0.85} />
              <rect x={156 + col * 52} y={28} width={30} height={6} rx={3} fill={c.forte} />
              {Array.from({ length: 3 - col }).map((_, i) => (
                <rect key={i} x={156 + col * 52} y={42 + i * 30} width={34} height={24} rx={5} fill={col === 2 ? c.forte : c.de} stroke={c.suave} />
              ))}
            </g>
          ))}
        </g>
      );
    case 'alvo':
    case 'medidor':
      return cena === 'alvo' ? (
        <g>
          {[52, 38, 24, 10].map((r, i) => (
            <circle key={r} cx={226} cy={80} r={r} fill={i % 2 === 0 ? '#fff' : c.suave} />
          ))}
          <line x1={226} y1={80} x2={286} y2={30} stroke={c.texto} strokeWidth={3} strokeLinecap="round" />
          <polygon points="286,30 276,32 284,40" fill={c.texto} />
        </g>
      ) : (
        <g>
          <path d="M166 118 A60 60 0 0 1 286 118" fill="none" stroke="#fff" strokeWidth={18} strokeLinecap="round" />
          <path d="M166 118 A60 60 0 0 1 256 66" fill="none" stroke={c.forte} strokeWidth={18} strokeLinecap="round" />
          <line x1={226} y1={118} x2={258} y2={78} stroke={c.texto} strokeWidth={4} strokeLinecap="round" />
          <circle cx={226} cy={118} r={8} fill={c.texto} />
        </g>
      );
    case 'conversa':
    case 'perguntas':
      return (
        <g>
          <rect x={150} y={24} width={110} height={52} rx={14} fill="#fff" />
          <polygon points="170,76 182,76 168,90" fill="#fff" />
          <rect x={196} y={84} width={104} height={48} rx={14} fill={c.forte} />
          <polygon points="282,132 270,132 286,144" fill={c.forte} />
          {cena === 'perguntas'
            ? <text x={205} y={62} fontSize={30} fontWeight={900} fill={c.forte}>?</text>
            : [0, 1].map(i => <rect key={i} x={164} y={38 + i * 14} width={i ? 56 : 80} height={6} rx={3} fill={c.suave} />)}
          {[0, 1].map(i => <rect key={i} x={210} y={98 + i * 14} width={i ? 50 : 74} height={6} rx={3} fill="#fff" opacity={0.75} />)}
        </g>
      );
    case 'contrato':
      return (
        <g>
          <Papel x={168} y={14} w={110} h={130} c={c} linhas={6} />
          <path d="M184 128 q10 -16 20 0 t20 0 t20 -6" fill="none" stroke={c.texto} strokeWidth={2.5} strokeLinecap="round" />
          <circle cx={262} cy={118} r={14} fill={c.forte} opacity={0.9} />
          <circle cx={262} cy={118} r={8} fill="#fff" opacity={0.6} />
        </g>
      );
    case 'nota':
      return (
        <g>
          <path d="M176 16 h96 v128 l-12 -8 l-12 8 l-12 -8 l-12 8 l-12 -8 l-12 8 l-12 -8 l-12 8 z" fill="#fff" />
          {[0, 1, 2, 3].map(i => <rect key={i} x={188} y={34 + i * 16} width={i === 3 ? 40 : 70} height={6} rx={3} fill={c.suave} />)}
          <rect x={188} y={104} width={70} height={12} rx={4} fill={c.forte} />
        </g>
      );
    case 'apresentacao':
      return (
        <g>
          <rect x={150} y={18} width={150} height={96} rx={8} fill="#fff" />
          <rect x={222} y={114} width={6} height={26} fill={c.texto} />
          <rect x={196} y={138} width={58} height={6} rx={3} fill={c.texto} />
          <rect x={164} y={32} width={60} height={8} rx={4} fill={c.forte} />
          {[40, 58, 30].map((h, i) => <rect key={i} x={240 + i * 16} y={100 - h} width={11} height={h} rx={3} fill={i === 1 ? c.forte : c.suave} />)}
          {[0, 1, 2].map(i => <rect key={i} x={164} y={52 + i * 14} width={58} height={6} rx={3} fill={c.suave} />)}
        </g>
      );
    case 'formulario':
      return (
        <g>
          <rect x={160} y={14} width={130} height={132} rx={10} fill="#fff" />
          {[0, 1, 2, 3].map(i => (
            <g key={i}>
              <rect x={174} y={26 + i * 28} width={46} height={5} rx={2.5} fill={c.forte} opacity={0.8} />
              <rect x={174} y={35 + i * 28} width={102} height={11} rx={4} fill={c.de} stroke={c.suave} />
            </g>
          ))}
        </g>
      );
    case 'lupa':
      return (
        <g>
          <Papel x={156} y={22} w={100} h={110} c={c} linhas={6} />
          <circle cx={258} cy={88} r={28} fill="#fff" fillOpacity={0.55} stroke={c.texto} strokeWidth={7} />
          <line x1={278} y1={108} x2={298} y2={130} stroke={c.texto} strokeWidth={9} strokeLinecap="round" />
        </g>
      );
    case 'engrenagem':
      return (
        <g>
          <g transform="translate(212 78)">
            {Array.from({ length: 8 }).map((_, i) => (
              <rect key={i} x={-7} y={-46} width={14} height={18} rx={3} fill={c.forte} transform={`rotate(${i * 45})`} />
            ))}
            <circle r={34} fill={c.forte} />
            <circle r={13} fill="#fff" />
          </g>
          <g transform="translate(274 116)">
            {Array.from({ length: 6 }).map((_, i) => (
              <rect key={i} x={-5} y={-26} width={10} height={12} rx={2} fill={c.suave} transform={`rotate(${i * 60})`} />
            ))}
            <circle r={18} fill={c.suave} />
            <circle r={7} fill="#fff" />
          </g>
        </g>
      );
    case 'licenca':
      return (
        <g>
          <rect x={150} y={36} width={150} height={92} rx={12} fill="#fff" />
          <circle cx={186} cy={82} r={20} fill={c.forte} />
          <polygon points="186,68 190,78 201,78 192,85 196,96 186,89 176,96 180,85 171,78 182,78" fill="#fff" />
          {[0, 1, 2].map(i => <rect key={i} x={216} y={64 + i * 14} width={i === 2 ? 40 : 66} height={6} rx={3} fill={c.suave} />)}
        </g>
      );
    case 'ajuda':
      return (
        <g>
          <circle cx={226} cy={80} r={52} fill="#fff" />
          <text x={208} y={102} fontSize={64} fontWeight={900} fill={c.forte}>?</text>
        </g>
      );
    case 'documento':
    default:
      return (
        <g>
          <Papel x={196} y={10} w={96} h={118} c={c} linhas={6} />
          <Papel x={160} y={30} w={96} h={118} c={c} linhas={6} />
        </g>
      );
  }
}

interface Props {
  cena: Cena;
  tema: Tema;
  icone: LucideIcon;
  className?: string;
  altura?: number;
}

/** Faixa ilustrada usada no topo de cada cartão e no cabeçalho das páginas de etapa. */
export function Ilustracao({ cena, tema, icone: Icone, className, altura = 140 }: Props) {
  const c = CORES[tema];
  const gid = `g-${tema}-${cena}`;
  return (
    <div className={`relative w-full overflow-hidden ${className || ''}`} style={{ height: altura }} aria-hidden="true">
      <svg viewBox="0 0 320 160" preserveAspectRatio="xMidYMid slice" className="absolute inset-0 w-full h-full">
        <defs>
          <linearGradient id={gid} x1="0" y1="0" x2="1" y2="1">
            <stop offset="0%" stopColor={c.de} />
            <stop offset="100%" stopColor={c.ate} />
          </linearGradient>
        </defs>
        <rect width="320" height="160" fill={`url(#${gid})`} />
        <circle cx="40" cy="150" r="70" fill="#fff" opacity="0.35" />
        <circle cx="300" cy="10" r="46" fill="#fff" opacity="0.3" />
        <circle cx="128" cy="20" r="6" fill={c.forte} opacity="0.25" />
        <circle cx="110" cy="132" r="4" fill={c.forte} opacity="0.3" />
        <CenaSvg cena={cena} c={c} />
      </svg>
      <div className="absolute left-5 top-1/2 -translate-y-1/2 w-16 h-16 rounded-2xl bg-white shadow-lg flex items-center justify-center"
        style={{ color: c.forte, boxShadow: `0 10px 25px -8px ${c.forte}66` }}>
        <Icone size={32} strokeWidth={2.2} />
      </div>
    </div>
  );
}
