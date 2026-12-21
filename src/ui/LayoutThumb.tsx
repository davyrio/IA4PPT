import { LayoutInfo, Rect, zoneLabel } from '../template/profile';

interface Props {
  layout: LayoutInfo;
  slide: { width: number; height: number };
  background: string;
  /** Zones supplémentaires à surligner (zone de contenu des mises en page composées) */
  overlays?: { box: Rect; label: string }[];
  showLabels?: boolean;
  className?: string;
}

const ZONE_STYLE = {
  title: { fill: 'rgba(239,72,62,0.16)', stroke: '#EF483E' },
  picture: { fill: 'rgba(0,170,219,0.16)', stroke: '#00AADB' },
  text: { fill: 'rgba(100,100,110,0.10)', stroke: '#8A8A94' },
  footer: { fill: 'transparent', stroke: '#B8B8C0' },
};

/** Schéma d'une disposition : décor du masque + zones interprétées. */
export default function LayoutThumb({ layout, slide, background, overlays = [], showLabels = false, className }: Props) {
  const { width: W, height: H } = slide;
  const font = W / 34;
  const id = `hatch-${layout.index}`;
  return (
    <svg viewBox={`0 0 ${W} ${H}`} className={className} role="img" aria-label={`Schéma de « ${layout.name} »`}>
      <defs>
        <pattern id={id} width={0.8} height={0.8} patternUnits="userSpaceOnUse" patternTransform="rotate(45)">
          <rect width={0.8} height={0.8} fill="#D9D9DE" />
          <line x1={0} y1={0} x2={0} y2={0.8} stroke="#C4C4CA" strokeWidth={0.4} />
        </pattern>
      </defs>
      <rect width={W} height={H} fill={layout.background ?? background} />
      {layout.decorations.map((d, i) =>
        d.kind === 'fill' ? (
          <rect key={i} x={d.box.x} y={d.box.y} width={d.box.w} height={d.box.h} fill={d.color} />
        ) : d.kind === 'picture' ? (
          <rect key={i} x={d.box.x} y={d.box.y} width={d.box.w} height={d.box.h} fill={`url(#${id})`} opacity={0.9} />
        ) : d.kind === 'line' ? (
          <line key={i} x1={d.box.x} y1={d.box.y} x2={d.box.x + d.box.w} y2={d.box.y + d.box.h} stroke="#999" strokeWidth={0.08} />
        ) : null
      )}
      {layout.zones.map((z) => {
        const footer = ['footer', 'slideNumber', 'dateFooter', 'header'].includes(z.key);
        const s = footer ? ZONE_STYLE.footer : z.key === 'title' ? ZONE_STYLE.title : ZONE_STYLE[z.kind];
        return (
          <g key={`${z.key}-${z.idx}`}>
            <rect
              x={z.box.x}
              y={z.box.y}
              width={z.box.w}
              height={Math.max(z.box.h, 0.25)}
              fill={s.fill}
              stroke={s.stroke}
              strokeWidth={0.09}
              strokeDasharray={footer ? '0.3 0.2' : undefined}
              rx={0.12}
            />
            {showLabels && !footer && (
              <text x={z.box.x + 0.25} y={z.box.y + Math.min(font * 1.1, Math.max(z.box.h, 0.25) - 0.05)} fontSize={font} fill="#3A3A42" fontFamily="Segoe UI, sans-serif">
                {zoneLabel(z.key)}
              </text>
            )}
          </g>
        );
      })}
      {overlays.map((o, i) => (
        <g key={`o${i}`}>
          <rect x={o.box.x} y={o.box.y} width={o.box.w} height={o.box.h} fill="rgba(107,185,137,0.18)" stroke="#2F9E62" strokeWidth={0.1} strokeDasharray="0.4 0.25" />
          <text x={o.box.x + 0.25} y={o.box.y + font * 1.1} fontSize={font} fill="#1F7A49" fontFamily="Segoe UI, sans-serif">
            {o.label}
          </text>
        </g>
      ))}
    </svg>
  );
}
