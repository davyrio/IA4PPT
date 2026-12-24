import { useState } from 'react';
import { AlertTriangle, Bot, CheckCircle2, ChevronDown, ChevronRight, Copy, Loader2, RefreshCw, RotateCcw, Sparkles, User } from 'lucide-react';
import { useStore } from '../../state/store';
import { groupByRole, LayoutInfo, ROLES, roleLabel, RoleId, TemplateProfile, Warning, zoneLabel } from '../../template/profile';
import LayoutThumb from '../LayoutThumb';
import { charterHealth } from '../../template/health';

const fmt = (v: number) => v.toLocaleString('fr-FR', { maximumFractionDigits: 2 });

function Section({ title, children, aside }: { title: string; children: React.ReactNode; aside?: React.ReactNode }) {
  return (
    <section className="space-y-2">
      <div className="flex items-center justify-between gap-2">
        <h2 className="text-xs font-semibold uppercase tracking-wide text-ink-500">{title}</h2>
        {aside}
      </div>
      {children}
    </section>
  );
}

function Summary({ profile, fromCache, readMs, inDocument }: { profile: TemplateProfile; fromCache: boolean; readMs: number; inDocument: boolean }) {
  const { refreshTemplate } = useStore();
  const linked = profile.layouts.filter((l) => l.layoutId).length;
  const health = charterHealth(profile, inDocument);
  const tone = {
    ok: 'border-emerald-200 bg-emerald-50 text-emerald-800 dark:border-emerald-900/50 dark:bg-emerald-900/10 dark:text-emerald-200',
    partial: 'border-amber-200 bg-amber-50 text-amber-800 dark:border-amber-900/50 dark:bg-amber-900/10 dark:text-amber-200',
    blocking: 'border-red-200 bg-red-50 text-red-800 dark:border-red-900/50 dark:bg-red-900/10 dark:text-red-200',
  }[health.level];
  const headline = { ok: 'Charte prête', partial: 'Charte partiellement couverte', blocking: 'Charte inutilisable' }[health.level];
  return (
    <div className="space-y-2">
    <div className={`rounded-xl border px-3 py-2 text-xs ${tone}`}>
      <p className="font-semibold">{headline}</p>
      <ul className="mt-0.5 space-y-0.5">
        {health.details.map((d, i) => (
          <li key={i}>{d}</li>
        ))}
      </ul>
    </div>
    <div className="rounded-xl border border-ink-100 p-3 dark:border-ink-800">
      <div className="flex items-start justify-between gap-2">
        <div className="min-w-0">
          <p className="truncate text-sm font-semibold">{profile.themeName || profile.master.name || 'Masque sans nom'}</p>
          <p className="text-[11px] text-ink-500 dark:text-ink-400">
            {profile.layouts.length} dispositions · {fmt(profile.slide.width)} × {fmt(profile.slide.height)} cm
          </p>
        </div>
        <button className="btn-secondary shrink-0 px-2 py-1 text-[11px]" onClick={() => refreshTemplate(true)} title="Relire et réanalyser le masque (les corrections manuelles sont gardées)">
          <RefreshCw className="h-3 w-3" /> Réanalyser
        </button>
      </div>
      <div className="mt-2 grid grid-cols-2 gap-2 text-xs">
        <div className="rounded-lg bg-ink-50 px-2 py-1.5 dark:bg-ink-900">
          <p className="text-[10px] uppercase text-ink-400">Titres</p>
          <p className="truncate" style={{ fontFamily: profile.fonts.heading }}>{profile.fonts.heading || '—'}</p>
        </div>
        <div className="rounded-lg bg-ink-50 px-2 py-1.5 dark:bg-ink-900">
          <p className="text-[10px] uppercase text-ink-400">Texte</p>
          <p className="truncate" style={{ fontFamily: profile.fonts.body }}>{profile.fonts.body || '—'}</p>
        </div>
      </div>
      <p className="mt-2 text-[10px] text-ink-400">
        {fromCache ? 'Analyse reprise du cache' : `Analysé en ${profile.ms} ms`} · lecture {readMs} ms · empreinte {profile.fingerprint.slice(0, 8)}
      </p>
      <p className={`mt-0.5 text-[10px] ${inDocument && linked < profile.layouts.length ? 'text-amber-600' : 'text-ink-400'}`}>
        {inDocument ? `Dispositions retrouvées dans PowerPoint : ${linked} / ${profile.layouts.length}` : "Fichier d'exemple : pas de rattachement à PowerPoint"}
      </p>
    </div>
    </div>
  );
}

function Palette({ profile }: { profile: TemplateProfile }) {
  return (
    <Section title="Couleurs">
      <div className="flex flex-wrap gap-1.5">
        {profile.palette.accents.map((a) => (
          <div
            key={a.hex}
            className="flex h-9 w-[54px] flex-col justify-end rounded-md px-1 pb-0.5 text-[9px] font-medium"
            style={{ background: a.hex, color: a.textOn }}
            title={`${a.hex} (${a.source})${a.usage ? ` · ${a.usage} dispositions` : ''}${a.readableOnWhite ? '' : ' · trop clair pour du texte sur fond blanc'}`}
          >
            {a.hex.slice(1)}
          </div>
        ))}
      </div>
      <p className="text-[11px] text-ink-500 dark:text-ink-400">
        Texte {profile.palette.text}, fond {profile.palette.background}. Les couleurs des intercalaires viennent d'abord ; les couleurs claires ne servent pas au texte.
      </p>
    </Section>
  );
}

function WarningItem({ w, fromIa }: { w: Warning; fromIa?: boolean }) {
  const Icon = fromIa ? Bot : w.action === 'report' ? AlertTriangle : CheckCircle2;
  const color = w.action === 'report' ? 'text-amber-500' : fromIa ? 'text-ink-400' : 'text-emerald-600';
  return (
    <li className="flex gap-2 text-xs">
      <Icon className={`mt-0.5 h-3.5 w-3.5 shrink-0 ${color}`} />
      <span>
        {w.text}
        {fromIa && <span className="text-ink-400"> (relecture IA)</span>}
      </span>
    </li>
  );
}

function Attention({ profile }: { profile: TemplateProfile }) {
  const { reviewTemplate, reviewing, configured } = useStore();
  const [open, setOpen] = useState(false);
  const [copied, setCopied] = useState(false);
  const r = profile.review;
  const items = [...profile.warnings.map((w) => ({ w, ia: false })), ...r.remarks.map((w) => ({ w, ia: true }))];
  const report = items.filter((i) => i.w.action === 'report');
  const auto = items.filter((i) => i.w.action === 'auto');

  const copy = () => {
    const name = profile.themeName || profile.master.name || 'masque';
    const text = `Points à vérifier dans le masque « ${name} » (analyse InexIA) :\n${report.map((i) => `- ${i.w.text}`).join('\n')}`;
    navigator.clipboard.writeText(text).then(() => {
      setCopied(true);
      setTimeout(() => setCopied(false), 1500);
    });
  };

  const reviewLine = reviewing ? (
    <span className="flex items-center gap-1.5"><Loader2 className="h-3 w-3 animate-spin" /> Relecture par l'IA en cours…</span>
  ) : r.status === 'done' ? (
    <span>Relu par l'IA ({r.model}) · {r.corrections.length ? `${r.corrections.length} correction${r.corrections.length > 1 ? 's' : ''} de rôle` : 'aucune correction de rôle'}</span>
  ) : r.status === 'error' ? (
    <span className="text-danger-600">Relecture IA impossible : {r.error}</span>
  ) : (
    <span>{configured ? "Pas encore relu par l'IA" : 'Relecture IA : configurez le modèle dans les Réglages'}</span>
  );

  return (
    <Section
      title="Points d'attention"
      aside={
        <button className="text-[11px] text-ink-500 underline-offset-2 hover:underline disabled:opacity-40" onClick={reviewTemplate} disabled={reviewing || !configured}>
          <Sparkles className="mr-1 inline h-3 w-3" />
          {r.status === 'pending' ? "Relire avec l'IA" : 'Relire à nouveau'}
        </button>
      }
    >
      <div className="rounded-lg border border-ink-100 p-2.5 dark:border-ink-800">
        <div className="flex items-center justify-between gap-2">
          <p className="text-xs font-semibold">À transmettre au responsable du masque ({report.length})</p>
          {report.length > 0 && (
            <button className="btn-secondary shrink-0 px-2 py-0.5 text-[11px]" onClick={copy} title="Copier la liste pour l'envoyer">
              {copied ? <CheckCircle2 className="h-3 w-3" /> : <Copy className="h-3 w-3" />} {copied ? 'Copié' : 'Copier'}
            </button>
          )}
        </div>
        {report.length ? (
          <ul className="mt-1.5 space-y-1.5">{report.map((i, k) => <WarningItem key={k} w={i.w} fromIa={i.ia} />)}</ul>
        ) : (
          <p className="mt-1 text-xs text-ink-500">Aucun défaut repéré.</p>
        )}
        <p className="mt-1.5 text-[11px] text-ink-500 dark:text-ink-400">Défauts du masque lui-même, sans effet sur l'utilisation : à transmettre si vous le souhaitez.</p>
      </div>

      <div className="rounded-lg border border-ink-100 p-2.5 dark:border-ink-800">
        <button className="flex w-full items-center justify-between gap-2 text-left" onClick={() => setOpen(!open)}>
          <span className="text-xs font-semibold">Gérés automatiquement ({auto.length})</span>
          {open ? <ChevronDown className="h-3.5 w-3.5 text-ink-400" /> : <ChevronRight className="h-3.5 w-3.5 text-ink-400" />}
        </button>
        <p className="mt-0.5 text-[11px] text-ink-500 dark:text-ink-400">Pièges du masque que l'application contourne : rien à faire.</p>
        {open && <ul className="mt-1.5 space-y-1.5">{auto.map((i, k) => <WarningItem key={k} w={i.w} fromIa={i.ia} />)}</ul>}
      </div>
      <p className="text-[11px] text-ink-400">{reviewLine}</p>
    </Section>
  );
}

function SourceBadge({ layout }: { layout: LayoutInfo }) {
  if (layout.roleSource === 'auto') return null;
  const ia = layout.roleSource === 'ia';
  return (
    <span className={`inline-flex items-center gap-0.5 rounded px-1 text-[9px] font-medium ${ia ? 'bg-brand-50 text-brand-700 dark:bg-brand-700/20 dark:text-brand-100' : 'bg-ink-100 text-ink-700 dark:bg-ink-800 dark:text-ink-200'}`}>
      {ia ? <Bot className="h-2.5 w-2.5" /> : <User className="h-2.5 w-2.5" />}
      {ia ? 'IA' : 'corrigé'}
    </span>
  );
}

function LayoutDetail({ layout, profile }: { layout: LayoutInfo; profile: TemplateProfile }) {
  const { setRoleOverride } = useStore();
  const zones = layout.zones.filter((z) => !['footer', 'slideNumber', 'dateFooter', 'header'].includes(z.key));
  return (
    <div className="col-span-3 space-y-2 rounded-lg border border-ink-100 p-2.5 dark:border-ink-800">
      <LayoutThumb layout={layout} slide={profile.slide} background={profile.palette.background} showLabels className="w-full rounded border border-ink-100 dark:border-ink-800" />
      <p className="text-xs font-medium">« {layout.name} »</p>
      <p className="text-[11px] text-ink-500 dark:text-ink-400">{layout.reason}{layout.roleSource !== 'auto' && ` · analyse : ${roleLabel(layout.autoRole)}`}</p>
      {zones.length > 0 && (
        <ul className="grid grid-cols-2 gap-x-3 gap-y-0.5 text-[11px]">
          {zones.map((z) => (
            <li key={`${z.key}-${z.idx}`} className="flex justify-between gap-2">
              <span>{zoneLabel(z.key)}</span>
              <span className="text-ink-400">idx {z.idx}{z.kind === 'picture' ? ' · image' : ''}</span>
            </li>
          ))}
        </ul>
      )}
      <div className="flex items-center gap-2">
        <select className="field py-1 text-xs" value={layout.role} onChange={(e) => setRoleOverride(layout.index, e.target.value as RoleId)} aria-label="Rôle de la disposition">
          {ROLES.map((r) => (
            <option key={r.id} value={r.id}>{r.label}</option>
          ))}
        </select>
        {layout.roleSource === 'user' && (
          <button className="btn-secondary shrink-0 px-2 py-1 text-[11px]" onClick={() => setRoleOverride(layout.index, null)} title="Revenir au rôle proposé">
            <RotateCcw className="h-3 w-3" /> Rétablir
          </button>
        )}
      </div>
    </div>
  );
}

const COLS = 3;
const MAX_VISIBLE = 6;

function RoleGroup({ role, layouts, profile }: { role: RoleId; layouts: LayoutInfo[]; profile: TemplateProfile }) {
  const [selected, setSelected] = useState<number | null>(null);
  const [collapsed, setCollapsed] = useState(role === 'other' || role === 'blank');
  const [all, setAll] = useState(false);
  const hint = ROLES.find((r) => r.id === role)?.hint;
  const sel = layouts.find((l) => l.index === selected);
  const visible = all ? layouts : layouts.slice(0, MAX_VISIBLE);
  // La fiche détaillée s'insère sous la rangée de la miniature choisie
  const pos = visible.findIndex((l) => l.index === selected);
  const rowEnd = pos < 0 ? -1 : Math.min(Math.floor(pos / COLS) * COLS + COLS - 1, visible.length - 1);

  return (
    <div className="space-y-1.5">
      <button className="flex w-full items-baseline gap-1.5 text-left" onClick={() => setCollapsed(!collapsed)}>
        {collapsed ? <ChevronRight className="h-3.5 w-3.5 self-center text-ink-400" /> : <ChevronDown className="h-3.5 w-3.5 self-center text-ink-400" />}
        <span className="text-sm font-medium">{roleLabel(role)}</span>
        <span className="text-[11px] text-ink-400">{layouts.length === 1 ? '1 disposition' : role === 'other' || role === 'blank' ? `${layouts.length} dispositions` : `${layouts.length} variantes`}</span>
      </button>
      {!collapsed && (
        <>
          <p className="pl-5 text-[11px] text-ink-500 dark:text-ink-400">{hint}</p>
          <div className="grid grid-cols-3 gap-1.5">
            {visible.map((l, i) => (
              <FragmentRow key={l.index} last={i === rowEnd} detail={sel && <LayoutDetail layout={sel} profile={profile} />}>
                <button
                  className={`group text-left ${selected === l.index ? 'ring-2 ring-brand-500' : ''} rounded-md`}
                  onClick={() => setSelected(selected === l.index ? null : l.index)}
                  title={l.name}
                >
                  <LayoutThumb layout={l} slide={profile.slide} background={profile.palette.background} className="w-full rounded-md border border-ink-100 transition group-hover:border-ink-300 dark:border-ink-800" />
                  <span className="mt-0.5 flex items-center gap-1 text-[10.5px] text-ink-600 dark:text-ink-300">
                    {l.accent && <span className="h-2 w-2 shrink-0 rounded-full" style={{ background: l.accent }} />}
                    <span className="truncate">{l.name}</span>
                    <SourceBadge layout={l} />
                  </span>
                </button>
              </FragmentRow>
            ))}
          </div>
          {layouts.length > MAX_VISIBLE && (
            <button className="pl-5 text-[11px] text-ink-500 hover:underline" onClick={() => setAll(!all)}>
              {all ? 'Réduire' : layouts.length - MAX_VISIBLE === 1 ? "Voir l'autre variante" : `Voir les ${layouts.length - MAX_VISIBLE} autres variantes`}
            </button>
          )}
        </>
      )}
    </div>
  );
}

function FragmentRow({ children, detail, last }: { children: React.ReactNode; detail?: React.ReactNode; last: boolean }) {
  return (
    <>
      {children}
      {last && detail}
    </>
  );
}

function Frame({ profile }: { profile: TemplateProfile }) {
  const frame = profile.layouts.find((l) => l.index === profile.frameLayout);
  return (
    <Section title="Mises en page composées">
      <p className="text-[11px] text-ink-500 dark:text-ink-400">
        Cartes, chiffres clés, étapes, frises et tableaux sont dessinés sur {frame ? `« ${frame.name} »` : 'un cadre générique'}, dans la zone verte, sous la ligne « message ».
      </p>
      {frame && (
        <LayoutThumb
          layout={{ ...frame, zones: frame.zones.filter((z) => z.key === 'title' || ['footer', 'slideNumber', 'dateFooter'].includes(z.key)) }}
          slide={profile.slide}
          background={profile.palette.background}
          overlays={[
            { box: profile.messageArea, label: 'Message' },
            { box: profile.contentArea, label: `Contenu ${fmt(profile.contentArea.w)} × ${fmt(profile.contentArea.h)} cm` },
          ]}
          showLabels
          className="w-full rounded-md border border-ink-100 dark:border-ink-800"
        />
      )}
    </Section>
  );
}

export default function CharterView() {
  const { template, refreshTemplate } = useStore();

  if (template.status !== 'ready') {
    const msg =
      template.status === 'loading'
        ? 'Lecture du masque du document…'
        : template.status === 'unavailable'
          ? "Ouvrez InexIA dans PowerPoint : la charte est lue dans le masque du document ouvert."
          : `Le masque n'a pas pu être lu : ${template.error}`;
    return (
      <div className="flex flex-1 flex-col items-center justify-center gap-3 px-6 text-center text-sm text-ink-500">
        {template.status === 'loading' && <Loader2 className="h-5 w-5 animate-spin" />}
        <p>{msg}</p>
        {template.status === 'error' && (
          <button className="btn-secondary" onClick={() => refreshTemplate()}>
            <RefreshCw className="h-4 w-4" /> Réessayer
          </button>
        )}
      </div>
    );
  }

  const { profile } = template;
  const groups = groupByRole(profile);
  return (
    <div className="flex-1 space-y-5 overflow-y-auto px-4 py-4">
      <Summary profile={profile} fromCache={template.fromCache} readMs={template.readMs} inDocument={template.source === 'document'} />
      <Attention profile={profile} />
      <Palette profile={profile} />
      <Section title="Types de diapositives">
        <p className="text-[11px] text-ink-500 dark:text-ink-400">Rôles déduits de la structure des dispositions, pas de leurs noms. Cliquez une miniature pour voir ses zones ou corriger son rôle.</p>
        <div className="space-y-4">
          {groups.map((g) => (
            <RoleGroup key={g.role} role={g.role} layouts={g.layouts} profile={profile} />
          ))}
        </div>
      </Section>
      <Frame profile={profile} />
    </div>
  );
}
