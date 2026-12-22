import { useEffect, useState } from 'react';
import { ArrowDown, ArrowUp, FileUp, Loader2, RotateCcw, Search, Trash2 } from 'lucide-react';
import { AdminLibrary, deleteLibraryVisual, getLibrary, putLibrary, restoreLibraryVisual } from '../api';
import { PatternId } from '../../planner/catalog';
import { thumbUrl } from '../../state/library';
import PatternThumb from '../../ui/PatternThumb';
import { DeleteVisualDialog } from '../../ui/views/AdminImport';
import { Badge, Card, Loading, Page, Switch } from './kit';
import { go, useAdmin } from './hooks';

type Lib = AdminLibrary;
type Tab = 'modeles' | 'visuels';

const fitsLabel = (v: Lib['visuals'][number], pattern: string) => (v.grid ? `≤ ${v.grid.rows} × ${v.grid.cols}` : `${v.fits[pattern].join(' ou ')} élém.`);

export default function LibraryPage() {
  const { notify, fail } = useAdmin();
  const [saved, setSaved] = useState<Lib | null>(null);
  const [draft, setDraft] = useState<Lib | null>(null);
  const [busy, setBusy] = useState(false);
  const [tab, setTab] = useState<Tab>('modeles');
  const [deleting, setDeleting] = useState<{ v: Lib['visuals'][number]; busy: boolean } | null>(null);
  const [q, setQ] = useState('');
  const [filter, setFilter] = useState<'all' | 'on' | 'off' | 'added'>('all');

  // Bibliothèque relue après un ajout ou une suppression : modifications en cours conservées
  const merge = (l: Lib) => {
    setDraft((d) => {
      if (!d) return structuredClone(l);
      const mine = new Map(d.visuals.map((v) => [v.id, v]));
      return { ...l, patterns: d.patterns, visuals: l.visuals.map((v) => (mine.has(v.id) ? { ...v, label: mine.get(v.id)!.label, enabled: mine.get(v.id)!.enabled } : v)) };
    });
    setSaved(l);
  };

  useEffect(() => {
    getLibrary()
      .then((l) => {
        setSaved(l);
        setDraft(structuredClone(l));
      })
      .catch((e) => notify(fail(e), 'error'));
  }, [fail, notify]);

  const confirmDelete = async () => {
    if (!deleting) return;
    setDeleting({ ...deleting, busy: true });
    try {
      merge(await deleteLibraryVisual(deleting.v.id));
      notify(`Visuel « ${deleting.v.label} » supprimé.`);
    } catch (e) {
      notify(fail(e), 'error');
    }
    setDeleting(null);
  };
  const restore = async (id: string, label: string) => {
    try {
      merge(await restoreLibraryVisual(id));
      notify(`Visuel « ${label} » restauré.`);
    } catch (e) {
      notify(fail(e), 'error');
    }
  };

  const changed = !!draft && JSON.stringify(draft) !== JSON.stringify(saved);
  const setPattern = (i: number, v: Partial<Lib['patterns'][number]>) => setDraft((d) => d && { ...d, patterns: d.patterns.map((p, j) => (j === i ? { ...p, ...v } : p)) });
  const setVisual = (id: string, v: Partial<Lib['visuals'][number]>) => setDraft((d) => d && { ...d, visuals: d.visuals.map((p) => (p.id === id ? { ...p, ...v } : p)) });
  const move = (i: number, by: number) =>
    setDraft((d) => {
      if (!d || i + by < 0 || i + by >= d.patterns.length) return d;
      const patterns = [...d.patterns];
      [patterns[i], patterns[i + by]] = [patterns[i + by], patterns[i]];
      return { ...d, patterns };
    });

  const save = async () => {
    if (!draft) return;
    setBusy(true);
    try {
      const l = await putLibrary({
        patterns: draft.patterns.map((p) => ({ id: p.id, label: p.label, when: p.when, enabled: p.enabled !== false })),
        visuals: draft.visuals.map((v) => ({ id: v.id, label: v.label, enabled: v.enabled })),
      });
      setSaved(l);
      setDraft(structuredClone(l));
      notify(`Bibliothèque enregistrée (version ${l.version}). Les utilisateurs la reçoivent sous 5 minutes.`);
    } catch (e) {
      notify(fail(e), 'error');
    } finally {
      setBusy(false);
    }
  };

  const showPattern = (id: string) => {
    setTab('modeles');
    setTimeout(() => document.getElementById(`modele-${id}`)?.scrollIntoView({ behavior: 'smooth', block: 'center' }), 50);
  };

  if (!draft) return <Loading label="Lecture de la bibliothèque…" />;

  const visuals = draft.visuals.filter(
    (v) => (filter === 'all' || (filter === 'on' ? v.enabled : filter === 'off' ? !v.enabled : v.added)) && (!q.trim() || `${v.label} ${v.id}`.toLowerCase().includes(q.trim().toLowerCase()))
  );
  const on = draft.visuals.filter((v) => v.enabled).length;

  return (
    <Page
      title="Bibliothèque"
      description="Modèles de diapositive que l'IA peut choisir dans un plan, et visuels de la trame graphique qui les présentent."
      actions={
        <button className="btn-secondary px-3 py-1.5 text-[13px]" onClick={() => go('imports')}>
          <FileUp className="h-3.5 w-3.5" /> Ajouter des visuels
        </button>
      }
    >
      <div className="flex items-center gap-1 border-b border-ink-200 dark:border-ink-800">
        {(
          [
            ['modeles', `Modèles de diapositive`, draft.patterns.length],
            ['visuels', 'Visuels de la trame', draft.visuals.length],
          ] as const
        ).map(([id, label, n]) => (
          <button key={id} onClick={() => setTab(id)} className={`-mb-px border-b-2 px-3 py-2 text-[13.5px] ${tab === id ? 'border-brand-500 font-medium text-ink-900 dark:text-ink-50' : 'border-transparent text-ink-500 hover:text-ink-800'}`}>
            {label} <span className="ml-1 rounded-full bg-ink-100 px-1.5 text-[11px] tabular-nums text-ink-500 dark:bg-ink-800">{n}</span>
          </button>
        ))}
      </div>

      {tab === 'modeles' && (
        <Card padded={false} title="Modèles de diapositive" description="La consigne dit à l'IA quand choisir le modèle. « Liste à puces » reste toujours actif : c'est le modèle de repli. L'ordre est celui proposé dans le volet.">
          <ul className="divide-y divide-ink-100 dark:divide-ink-800">
            {draft.patterns.map((p, i) => {
              const enabled = p.enabled !== false;
              const locked = p.id === 'bullets';
              const attached = draft.visuals.filter((v) => v.fits[p.id]?.length);
              return (
                <li key={p.id} id={`modele-${p.id}`} className={`grid scroll-mt-24 grid-cols-[auto_8rem_1fr_auto] items-start gap-4 px-5 py-4 ${enabled ? '' : 'bg-ink-50/60 dark:bg-ink-950/30'}`}>
                  <div className="pt-1">
                    <Switch checked={enabled} disabled={locked} onChange={(v) => setPattern(i, { enabled: v })} label={`Activer ${p.label}`} />
                  </div>
                  <PatternThumb id={p.id as PatternId} className={`h-[4.5rem] w-32 rounded-lg border border-ink-100 bg-white dark:border-ink-800 dark:bg-ink-900 ${enabled ? '' : 'opacity-50'}`} />
                  <div className="min-w-0 space-y-2">
                    <div className="flex items-center gap-2">
                      <input className="field max-w-xs py-1 text-[13.5px] font-medium" value={p.label} onChange={(e) => setPattern(i, { label: e.target.value })} aria-label="Libellé" />
                      <code className="text-[11px] text-ink-400">{p.id}</code>
                      {p.needs && <Badge tone="info" title="Nécessite une disposition du masque">masque</Badge>}
                      {!enabled && <Badge>inactif</Badge>}
                    </div>
                    <textarea className="field py-1.5 text-[13px]" rows={2} value={p.when} onChange={(e) => setPattern(i, { when: e.target.value })} aria-label="Quand l'utiliser" />
                    {attached.length ? (
                      <div className="flex flex-wrap items-end gap-2">
                        {attached.map((v) => (
                          <figure key={v.id} title={`${v.label}${v.enabled ? '' : ' (inactif)'}`} className={`w-24 ${v.enabled ? '' : 'opacity-40 grayscale'}`}>
                            <span className="flex h-14 items-center justify-center rounded-md border border-ink-100 bg-white dark:border-ink-800">{v.thumb && <img src={thumbUrl(v.id)} alt="" loading="lazy" className="max-h-12 max-w-[5.6rem] object-contain" />}</span>
                            <figcaption className="truncate pt-0.5 text-center text-[11px] text-ink-500">{fitsLabel(v, p.id)}</figcaption>
                          </figure>
                        ))}
                        <span className="pb-4 text-[12px] text-ink-500">
                          {attached.filter((v) => v.enabled).length} visuel{attached.filter((v) => v.enabled).length > 1 ? 's' : ''} actif{attached.filter((v) => v.enabled).length > 1 ? 's' : ''} ; sinon dessiné par le code
                        </span>
                      </div>
                    ) : (
                      <p className="text-[12px] text-ink-500">Aucun visuel de la trame : toujours dessiné par le code.</p>
                    )}
                  </div>
                  <span className="flex flex-col gap-1">
                    <button className="icon-btn h-7 w-7" title="Monter" disabled={i === 0} onClick={() => move(i, -1)}>
                      <ArrowUp className="h-3.5 w-3.5" />
                    </button>
                    <button className="icon-btn h-7 w-7" title="Descendre" disabled={i === draft.patterns.length - 1} onClick={() => move(i, 1)}>
                      <ArrowDown className="h-3.5 w-3.5" />
                    </button>
                  </span>
                </li>
              );
            })}
          </ul>
        </Card>
      )}

      {tab === 'visuels' && (
        <Card
          padded={false}
          title="Visuels de la trame"
          description={`${on} actifs sur ${draft.visuals.length}. Un visuel inactif n'est plus proposé ni utilisé automatiquement.`}
        >
          <div className="flex flex-wrap items-center gap-3 border-b border-ink-100 px-5 py-3 dark:border-ink-800">
            <div className="relative w-72">
              <Search className="pointer-events-none absolute left-3 top-1/2 h-4 w-4 -translate-y-1/2 text-ink-400" />
              <input className="field py-1.5 pl-9 text-[13px]" placeholder="Rechercher un visuel" value={q} onChange={(e) => setQ(e.target.value)} />
            </div>
            <div className="flex rounded-lg border border-ink-200 p-0.5 text-[12.5px] dark:border-ink-700">
              {(
                [
                  ['all', 'Tous'],
                  ['on', 'Actifs'],
                  ['off', 'Inactifs'],
                  ['added', 'Ajoutés'],
                ] as const
              ).map(([id, label]) => (
                <button key={id} onClick={() => setFilter(id)} className={`rounded-md px-2.5 py-1 ${filter === id ? 'bg-ink-900 text-white dark:bg-ink-100 dark:text-ink-900' : 'text-ink-600 hover:bg-ink-100 dark:text-ink-300 dark:hover:bg-ink-800'}`}>
                  {label}
                </button>
              ))}
            </div>
          </div>
          <div className="grid gap-4 p-5 sm:grid-cols-2 lg:grid-cols-3 2xl:grid-cols-4">
            {visuals.map((v) => (
              <div key={v.id} className={`flex flex-col overflow-hidden rounded-xl border ${v.enabled ? 'border-ink-200 dark:border-ink-700' : 'border-dashed border-ink-300 dark:border-ink-700'}`}>
                <div className={`flex h-32 items-center justify-center bg-white p-2 ${v.enabled ? '' : 'opacity-50 grayscale'}`}>{v.thumb && <img src={thumbUrl(v.id)} alt="" loading="lazy" className="max-h-28 max-w-full object-contain" />}</div>
                <div className="flex flex-1 flex-col gap-2 border-t border-ink-100 p-3 dark:border-ink-800">
                  <div className="flex items-center gap-2">
                    <Switch checked={v.enabled} onChange={(x) => setVisual(v.id, { enabled: x })} label={`Activer ${v.label}`} />
                    <input className="min-w-0 flex-1 rounded-md border border-transparent bg-transparent px-1.5 py-0.5 text-[13px] font-medium hover:border-ink-200 focus:border-ink-400 focus:outline-none dark:hover:border-ink-700" value={v.label} onChange={(e) => setVisual(v.id, { label: e.target.value })} aria-label="Libellé" />
                    <button className="icon-btn h-7 w-7 shrink-0 hover:text-red-600" title="Supprimer ce visuel…" onClick={() => setDeleting({ v, busy: false })}>
                      <Trash2 className="h-3.5 w-3.5" />
                    </button>
                  </div>
                  <div className="flex flex-wrap gap-1">
                    {Object.keys(v.fits).map((k) => (
                      <button key={k} onClick={() => showPattern(k)} title="Voir le modèle de diapositive">
                        <Badge tone="neutral">
                          {draft.patterns.find((p) => p.id === k)?.label ?? k} · {fitsLabel(v, k)}
                        </Badge>
                      </button>
                    ))}
                  </div>
                  <p className="mt-auto text-[11.5px] text-ink-400">
                    {typeof v.source === 'number' ? `Trame, page ${v.source}` : `Import ${v.source}`}
                    {v.added && ' · ajouté'}
                  </p>
                </div>
              </div>
            ))}
            {!visuals.length && <p className="col-span-full py-6 text-center text-[13px] text-ink-500">Aucun visuel ne correspond.</p>}
          </div>
          {!!saved?.removed?.length && (
            <div className="border-t border-ink-100 px-5 py-3 text-[12.5px] text-ink-500 dark:border-ink-800">
              Visuels livrés retirés :{' '}
              {saved.removed.map((r, j) => (
                <span key={r.id}>
                  {j > 0 && ', '}
                  {r.label}{' '}
                  <button className="inline-flex items-center gap-0.5 text-ink-700 underline hover:text-brand-600 dark:text-ink-200" onClick={() => restore(r.id, r.label)}>
                    <RotateCcw className="h-3 w-3" /> restaurer
                  </button>
                </span>
              ))}
            </div>
          )}
        </Card>
      )}

      {changed && (
        <div className="sticky bottom-4 z-20 mx-auto flex max-w-xl animate-fadein items-center gap-3 rounded-2xl border border-ink-200 bg-white px-4 py-3 shadow-xl dark:border-ink-700 dark:bg-ink-900">
          <span className="flex-1 text-[13px] text-ink-700 dark:text-ink-200">Modifications non enregistrées</span>
          <button className="text-[13px] text-ink-500 hover:underline" onClick={() => saved && setDraft(structuredClone(saved))}>
            Annuler
          </button>
          <button className="btn-primary px-3 py-1.5 text-[13px]" onClick={save} disabled={busy}>
            {busy && <Loader2 className="h-3.5 w-3.5 animate-spin" />} Enregistrer
          </button>
        </div>
      )}
      {deleting && <DeleteVisualDialog visual={deleting.v} lib={draft} busy={deleting.busy} onCancel={() => setDeleting(null)} onConfirm={confirmDelete} />}
    </Page>
  );
}
