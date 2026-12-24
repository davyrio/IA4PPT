import { PatternId } from '../planner/catalog';

/**
 * Vignette schématique d'un modèle de diapositive (64 × 36), indépendante de la charte :
 * blocs neutres, accent de la marque, traits pour le texte.
 */
const N = 'fill-ink-200 dark:fill-ink-700';
const A = 'fill-brand-500';
const T = 'fill-ink-300 dark:fill-ink-600';

type R = [number, number, number, number];
const box = (r: R, c = N, rx = 1.5) => <rect x={r[0]} y={r[1]} width={r[2]} height={r[3]} rx={rx} className={c} />;
const line = (x: number, y: number, w: number) => <rect x={x} y={y} width={w} height={1.6} rx={0.8} className={T} />;
const range = (n: number) => Array.from({ length: n }, (_, i) => i);

function shapes(id: PatternId) {
  switch (id) {
    case 'cards':
      return range(3).map((i) => (
        <g key={i}>
          {box([4 + i * 19.3, 6, 17, 24])}
          {box([7 + i * 19.3, 9, 6, 2.4], A, 1)}
          {line(7 + i * 19.3, 15, 11)}
          {line(7 + i * 19.3, 19, 9)}
        </g>
      ));
    case 'kpis':
      return range(3).map((i) => (
        <g key={i}>
          <text x={12 + i * 20} y={20} textAnchor="middle" fontSize={11} fontWeight={700} className={A}>
            {['42', '7', '%'][i]}
          </text>
          {line(5 + i * 20, 25, 14)}
        </g>
      ));
    case 'process':
      return range(4).map((i) => (
        <g key={i}>
          <circle cx={9 + i * 15.3} cy={12} r={4} className={i === 0 ? A : N} />
          {i < 3 && <rect x={13 + i * 15.3} y={11.4} width={7.3} height={1.2} className={T} />}
          {line(4 + i * 15.3, 20, 10)}
          {line(4 + i * 15.3, 24, 8)}
        </g>
      ));
    case 'timeline':
      return (
        <>
          <rect x={4} y={17.4} width={56} height={1.2} className={T} />
          {range(4).map((i) => (
            <g key={i}>
              <circle cx={10 + i * 15} cy={18} r={2.4} className={A} />
              {line(5 + i * 15, i % 2 ? 23 : 10, 10)}
            </g>
          ))}
        </>
      );
    case 'comparison':
      return (
        <>
          {box([4, 5, 27, 26])}
          {box([33, 5, 27, 26])}
          {box([4, 5, 27, 4], A, 1.5)}
          {box([33, 5, 27, 4], T, 1.5)}
          {range(3).map((i) => (
            <g key={i}>
              {line(7, 13 + i * 5, 20)}
              {line(36, 13 + i * 5, 20)}
            </g>
          ))}
        </>
      );
    case 'table':
      return (
        <>
          {box([4, 5, 56, 5], A, 1)}
          {range(4).map((i) => <g key={i}>{box([4, 11.5 + i * 5.2, 56, 4.4], i % 2 ? N : 'fill-ink-100 dark:fill-ink-800', 0.8)}</g>)}
        </>
      );
    case 'rows':
      return range(4).map((i) => (
        <g key={i}>
          {box([4, 4.5 + i * 7, 14, 5.5], A, 1)}
          {box([20, 4.5 + i * 7, 40, 5.5], N, 1)}
        </g>
      ));
    case 'swot':
      return range(4).map((i) => <g key={i}>{box([4 + (i % 2) * 28.5, 4 + Math.floor(i / 2) * 14.5, 27, 13.5], i === 0 ? A : N)}</g>);
    case 'pyramid':
      return range(4).map((i) => <polygon key={i} points={`${32 - (i + 1) * 6.5},${8 + i * 6.5 + 5.5} ${32 + (i + 1) * 6.5},${8 + i * 6.5 + 5.5} ${32 + i * 6.5 + 1},${8 + i * 6.5} ${32 - i * 6.5 - 1},${8 + i * 6.5}`} className={i === 0 ? A : N} />);
    case 'funnel':
      return range(5).map((i) => <g key={i}>{box([8 + i * 4.5, 4 + i * 5.8, 48 - i * 9, 4.8], i === 4 ? A : N, 1)}</g>);
    case 'columns':
      return range(3).map((i) => (
        <g key={i}>
          {box([4 + i * 19.3, 6, 17, 3], A, 1)}
          {line(4 + i * 19.3, 13, 15)}
          {line(4 + i * 19.3, 17.5, 13)}
          {line(4 + i * 19.3, 22, 15)}
        </g>
      ));
    case 'imageText':
      return (
        <>
          {box([4, 5, 26, 26], N)}
          <polygon points="7,28 15,17 21,24 24,21 28,28" className={T} />
          {line(34, 9, 22)}
          {line(34, 14, 24)}
          {line(34, 19, 20)}
          {line(34, 24, 23)}
        </>
      );
    case 'gallery':
      return range(3).map((i) => (
        <g key={i}>
          {box([4 + i * 19.3, 5, 17, 17])}
          <polygon points={`${6 + i * 19.3},20 ${11 + i * 19.3},13 ${15 + i * 19.3},18 ${19 + i * 19.3},20`} className={T} />
          {line(5 + i * 19.3, 26, 13)}
        </g>
      ));
    case 'quote':
      return (
        <>
          <text x={6} y={20} fontSize={22} fontWeight={700} className={A}>
            “
          </text>
          {line(18, 11, 40)}
          {line(18, 16, 36)}
          {line(18, 21, 30)}
          {box([18, 26, 12, 2], A, 1)}
        </>
      );
    case 'chart':
      return (
        <>
          <rect x={6} y={29.4} width={36} height={1} className={T} />
          <polyline points="7,25 14,20 21,22 28,13 35,15 41,8" fill="none" strokeWidth={2} strokeLinecap="round" strokeLinejoin="round" className="stroke-brand-500" />
          <polyline points="7,27 14,25 21,26 28,21 35,22 41,19" fill="none" strokeWidth={1.4} strokeLinecap="round" className="stroke-ink-300 dark:stroke-ink-600" />
          <text x={46} y={15} fontSize={7} fontWeight={700} className={A}>
            +12
          </text>
          {line(46, 18.5, 13)}
          {line(46, 22.5, 10)}
        </>
      );
    case 'gantt':
      return (
        <>
          {[0, 1, 2].map((i) => (
            <g key={i}>{box([24 + i * 12, 4, 6, 28], 'fill-ink-100 dark:fill-ink-800', 0)}</g>
          ))}
          {[0, 1, 2, 3, 4].map((i) => (
            <g key={i}>
              {line(4, 6 + i * 5.4, 15)}
              {box([[20, 26, 32, 22, 40][i], 5.4 + i * 5.4, [10, 14, 12, 20, 18][i], 2.8], i % 2 ? 'fill-amber-400' : A, 1.4)}
            </g>
          ))}
        </>
      );
    case 'gap':
      return (
        <>
          {box([4, 5, 16, 16], A)}
          {box([22, 5, 16, 16], N)}
          {box([4, 23.5, 34, 6], 'fill-amber-300', 1)}
          {range(3).map((i) => (
            <g key={i}>{box([43 + i * 6, 20 - i * 5, 4.5, 10 + i * 5], i === 2 ? A : N, 0.6)}</g>
          ))}
        </>
      );
    case 'tiles':
      return (
        <>
          {box([4, 5, 16, 26], A)}
          {range(6).map((i) => (
            <g key={i}>
              {box([22 + (i % 3) * 13, 5 + Math.floor(i / 3) * 13.5, 12, 12.5], N, 1)}
              {i < 2 && <circle cx={28 + i * 13} cy={11} r={3} fill="none" strokeWidth={1.6} className="stroke-brand-500" />}
            </g>
          ))}
        </>
      );
    case 'balance':
      return [0, 1].map((k) => (
        <g key={k}>
          {box([6 + k * 28, 5 + k * 3, 11, 14 - k], A, 0.6)}
          {box([6 + k * 28, 20 + k, 11, 11 - k], T, 0.6)}
          {box([18.5 + k * 28, 5 + k * 3, 11, 9], T, 0.6)}
          {box([18.5 + k * 28, 15 + k * 3, 11, 16 - k * 3], N, 0.6)}
        </g>
      ));
    case 'bullets':
    default:
      return range(4).map((i) => (
        <g key={i}>
          <circle cx={8} cy={8.8 + i * 6.2} r={1.5} className={A} />
          {line(12, 8 + i * 6.2, [44, 38, 42, 30][i])}
        </g>
      ));
  }
}

export default function PatternThumb({ id, className = '' }: { id: PatternId; className?: string }) {
  return (
    <svg viewBox="0 0 64 36" className={className} aria-hidden="true">
      {shapes(id)}
    </svg>
  );
}
