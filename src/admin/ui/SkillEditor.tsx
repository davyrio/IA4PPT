import { ReactNode, useCallback, useEffect, useMemo, useState } from 'react';
import { ArrowLeft, Copy, Download, FileText, History, Loader2, Plus, RotateCcw, Save, Trash2 } from 'lucide-react';
import { AdminConnector, createSkill, deleteSkill, exportSkill, getSkill, listConnectors, listSkills, publishSkill, restoreSkill, saveSkill, SkillVersion, skillVersions } from '../api';
import { Evaluator } from '../../data/formula';
import { packageName } from '../../skills/transfer';
import { ALL_OTHERS } from '../../skills/services';
import { replacements, slidesUsing } from '../../skills/needs';
import type { SkillInput, SkillMissing, SkillContent, SkillDef, SkillSummary } from '../../skills/types';
import { AppBadge, Badge, Card, Empty, Field, Loading, Notice, Page, Switch } from './kit';
import { go, useAdmin, when } from './hooks';
import OutlineTab from './SkillOutlineTab';
import FiguresTab from './SkillFiguresTab';
import SkillAssistant from './SkillAssistant';
import { findLeaks } from '../../skills/sensitive';
import { NO_TRIAL, Trial } from '../../skills/trial';
import { checkFigures } from '../../data/formula';
import { Remove, SetDraft } from './SkillParts';
import { CONTEXTS, OUTPUTS } from './outlookLabels';
import { APPS } from '../../apps/app';

type Tab = 'assistant' | 'general' | 'consignes' | 'donnees' | 'calculs' | 'trame' | 'versions';

const contentOf = ({ app, context, output, mode, name, description, instructions, references, inputs, connectors, connectorsOff, web, outline, figures }: SkillDef): SkillContent => ({ app, context, output, mode, name, description, instructions, references, inputs, connectors, connectorsOff, web, outline, figures });
const newId = () => Math.random().toString(36).slice(2, 10);

export default function SkillEditor({ id, assistant }: { id: string; assistant?: boolean }) {
  const { notify, fail } = useAdmin();
  const [saved, setSaved] = useState<SkillDef | null>(null);
  const [draft, setDraftState] = useState<SkillContent | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [tab, setTab] = useState<Tab>(assistant ? 'assistant' : 'general');
  const [trial, setTrial] = useState<Trial>(NO_TRIAL);
  const [busy, setBusy] = useState(false);
  const [confirm, setConfirm] = useState<'delete' | 'leave' | 'publish' | 'export' | null>(null);
  // Textes et noms des exemples de l'assistant : servent au contrôle avant publication, jamais enregistrés
  const [seen, setSeen] = useState<{ text: string; names: string[] }>({ text: '', names: [] });

  const take = useCallback((s: SkillDef) => {
    setSaved(s);
    setDraftState(contentOf(s));
  }, []);
  useEffect(() => {
    getSkill(id)
      .then(take)
      .catch((e) => setError(fail(e)));
  }, [id, take, fail]);

  const setDraft: SetDraft = useCallback((f) => setDraftState((d) => d && f(d)), []);
  const changed = useMemo(() => !!saved && !!draft && JSON.stringify(contentOf(saved)) !== JSON.stringify(draft), [saved, draft]);
  // Fermeture de l'onglet avec des modifications non enregistrées
  useEffect(() => {
    if (!changed) return;
    const stop = (e: BeforeUnloadEvent) => e.preventDefault();
    window.addEventListener('beforeunload', stop);
    return () => window.removeEventListener('beforeunload', stop);
  }, [changed]);

  const run = async (f: () => Promise<void>) => {
    setBusy(true);
    try {
      await f();
    } catch (e) {
      notify(fail(e), 'error');
    } finally {
      setBusy(false);
    }
  };

  if (error) return <Page title="Skill" back={<Back onClick={() => go('skills')} />}><Notice tone="danger" title="Skill illisible">{error}</Notice></Page>;
  if (!saved || !draft) return <Loading label="Lecture du Skill…" />;

  const save = () =>
    run(async () => {
      const s = await saveSkill(id, draft, saved.version);
      take(s);
      notify(`Version ${s.version} enregistrée${s.enabled ? ' et proposée aux utilisateurs' : ' (brouillon)'}.`);
    });
  const leaks = confirm === 'publish' || confirm === 'export' ? findLeaks(contentOf(saved), seen.text, seen.names) : [];
  /** Publication : données de client cherchées d'abord, l'administrateur confirme s'il y en a */
  const publish = (enabled: boolean, checked = false) => {
    if (enabled && !checked && findLeaks(contentOf(saved), seen.text, seen.names).length) return setConfirm('publish');
    setConfirm(null);
    void run(async () => {
      const bad = enabled ? checkFigures(saved.figures) : new Map<string, string>();
      if (bad.size) throw new Error(`Formule à corriger avant de publier : ${[...bad].slice(0, 3).map(([k, v]) => `${k} (${v})`).join(', ')}.`);
      const s = await publishSkill(id, enabled);
      setSaved((x) => x && { ...x, enabled: s.enabled });
      notify(enabled ? 'Skill publié : il apparaît dans InexIA.' : 'Skill retiré : il redevient un brouillon.');
    });
  };
  /** Fichier transportable de la version enregistrée ; données de client signalées d'abord */
  const download = (checked = false) => {
    if (!checked && findLeaks(contentOf(saved), seen.text, seen.names).length) return setConfirm('export');
    setConfirm(null);
    void run(async () => {
      const p = await exportSkill(id);
      const a = document.createElement('a');
      a.href = URL.createObjectURL(new Blob([JSON.stringify(p, null, 2)], { type: 'application/json' }));
      a.download = packageName(id, p.version);
      a.click();
      window.setTimeout(() => URL.revokeObjectURL(a.href), 10_000);
      notify(`Version ${p.version} exportée.${changed ? ' Vos modifications non enregistrées n\'y sont pas.' : ''}`);
    });
  };
  const duplicate = () =>
    run(async () => {
      const s = await createSkill({ ...draft, name: `${draft.name.slice(0, 70)} (copie)` });
      notify('Copie créée en brouillon.');
      go('skills', s.id);
    });
  const remove = () =>
    run(async () => {
      await deleteSkill(id);
      notify(`« ${saved.name} » supprimé.`);
      go('skills');
    });

  const TABS: [Tab, string, number?][] = [
    ['assistant', 'Assistant'],
    ['general', 'Général'],
    ['consignes', 'Consignes', draft.references.length || undefined],
    ['donnees', 'Fichiers et données', draft.inputs.length + draft.connectors.length || undefined],
    ['calculs', 'Calculs', draft.figures.length || undefined],
    ...(draft.app === 'outlook' ? [] : [['trame', 'Trame', draft.outline.sections.reduce((n, s) => n + s.slides.length, 0) || undefined] as [Tab, string, number?]]),
    ['versions', 'Versions'],
  ];

  return (
    <Page
      back={<Back onClick={() => (changed ? setConfirm('leave') : go('skills'))} />}
      title={draft.name || 'Sans nom'}
      description={
        <span className="flex items-center gap-2">
          <Badge tone={saved.enabled ? 'success' : 'neutral'} dot>
            {saved.enabled ? 'Publié' : 'Brouillon'}
          </Badge>
          <AppBadge app={saved.app} />
          Version {saved.version}, {when(saved.updatedAt)}
        </span>
      }
      actions={
        <>
          <button className="btn-secondary px-3 py-1.5 text-[13px]" disabled={busy} onClick={() => download()} title="Fichier à importer dans un autre environnement InexIA">
            <Download className="h-3.5 w-3.5" /> Exporter
          </button>
          <button className="btn-secondary px-3 py-1.5 text-[13px]" disabled={busy} onClick={duplicate}>
            <Copy className="h-3.5 w-3.5" /> Dupliquer
          </button>
          <button className="btn-secondary px-3 py-1.5 text-[13px]" disabled={busy} onClick={() => setConfirm('delete')}>
            <Trash2 className="h-3.5 w-3.5" /> Supprimer
          </button>
          <button className="btn-primary px-3 py-1.5 text-[13px]" disabled={busy || !changed} onClick={save}>
            {busy ? <Loader2 className="h-3.5 w-3.5 animate-spin" /> : <Save className="h-3.5 w-3.5" />} Enregistrer
          </button>
        </>
      }
    >
      {confirm && (
        <Notice
          tone="warning"
          title={confirm === 'delete' ? `Supprimer « ${saved.name} » ?` : leaks.length ? 'Ce Skill semble contenir des données de client.' : 'Des modifications ne sont pas enregistrées.'}
          action={
            <span className="flex gap-2">
              <button className="btn-secondary px-3 py-1 text-[12.5px]" onClick={() => setConfirm(null)}>
                Annuler
              </button>
              <button className="btn-primary px-3 py-1 text-[12.5px]" onClick={() => (confirm === 'delete' ? void remove() : confirm === 'publish' ? publish(true, true) : confirm === 'export' ? download(true) : go('skills'))}>
                {confirm === 'delete' ? 'Supprimer' : confirm === 'publish' ? 'Publier quand même' : confirm === 'export' ? 'Exporter quand même' : 'Quitter sans enregistrer'}
              </button>
            </span>
          }
        >
          {confirm === 'delete' ? 'Il ne sera plus proposé. Ses versions restent sur le serveur, dans le dossier « skills-removed ».' : leaks.length ? `${leaks.slice(0, 8).map((l) => `${l.where} : ${l.text} (${l.why})`).join(' ; ')}${leaks.length > 8 ? `, et ${leaks.length - 8} autres` : ''}. ${confirm === 'export' ? 'Ces éléments seraient dans le fichier.' : 'Tous les utilisateurs verraient ces éléments.'}` : 'Quitter cette page les perd.'}
        </Notice>
      )}
      <div className="flex flex-wrap items-center gap-1 border-b border-ink-200 dark:border-ink-800">
        {TABS.map(([t, label, n]) => (
          <button key={t} onClick={() => setTab(t)} className={`-mb-px border-b-2 px-3 py-2 text-[13.5px] ${tab === t ? 'border-brand-500 font-medium' : 'border-transparent text-ink-500 hover:text-ink-800'}`}>
            {label}
            {n !== undefined && <span className="ml-1.5 text-[11.5px] tabular-nums text-ink-400">{n}</span>}
          </button>
        ))}
      </div>
      <div className="space-y-6" hidden={tab !== 'assistant'}>
        <SkillAssistant draft={draft} setDraft={setDraft} trial={trial} setTrial={setTrial} onLeaks={setSeen} />
      </div>
      {tab === 'general' && <General saved={saved} draft={draft} setDraft={setDraft} changed={changed} busy={busy} publish={publish} />}
      {tab === 'consignes' && <Instructions draft={draft} setDraft={setDraft} />}
      {tab === 'donnees' && <Inputs id={id} draft={draft} setDraft={setDraft} />}
      {tab === 'calculs' && <FiguresTab draft={draft} setDraft={setDraft} trial={trial} setTrial={setTrial} />}
      {tab === 'trame' && <OutlineTab draft={draft} setDraft={setDraft} trial={trial} />}
      {tab === 'versions' && (
        <Versions
          id={id}
          current={saved.version}
          busy={busy}
          onRestore={(v) =>
            run(async () => {
              take(await restoreSkill(id, v));
              notify(`Version ${v} reprise dans une nouvelle version.`);
            })
          }
        />
      )}
    </Page>
  );
}

function Back({ onClick }: { onClick: () => void }) {
  return (
    <button className="inline-flex items-center gap-1.5 text-[13px] text-ink-500 hover:text-ink-800" onClick={onClick}>
      <ArrowLeft className="h-3.5 w-3.5" /> Tous les Skills
    </button>
  );
}

function General({ saved, draft, setDraft, changed, busy, publish }: { saved: SkillDef; draft: SkillContent; setDraft: SetDraft; changed: boolean; busy: boolean; publish: (v: boolean) => void }) {
  return (
    <>
      <Card title="Présentation" description="Ce que l'utilisateur voit en choisissant le Skill.">
        <div className="space-y-4">
          <Field label="Nom">
            <input className="field" value={draft.name} maxLength={80} onChange={(e) => setDraft((d) => ({ ...d, name: e.target.value }))} />
          </Field>
          <Field label="Description" hint="Une ou deux phrases : ce que le Skill produit, et quand s'en servir.">
            <textarea className="field min-h-20" value={draft.description} maxLength={500} onChange={(e) => setDraft((d) => ({ ...d, description: e.target.value }))} />
          </Field>
        </div>
      </Card>
      {draft.app === 'outlook' ? (
        <Card title="Usage dans Outlook" description="Ce que l'utilisateur doit avoir ouvert, et ce que le Skill produit.">
          <div className="grid gap-4 md:grid-cols-2">
            <Field label="S'applique à" hint="Si rien de tel n'est ouvert, InexIA demande à l'utilisateur de l'ouvrir ou de le désigner.">
              <select className="field" value={draft.context} onChange={(e) => setDraft((d) => ({ ...d, context: e.target.value as SkillContent['context'] }))}>
                {Object.entries(CONTEXTS).map(([k, v]) => (
                  <option key={k} value={k}>
                    {v}
                  </option>
                ))}
              </select>
            </Field>
            <Field label="Produit" hint="Un brouillon ou une invitation est toujours relu et envoyé par l'utilisateur.">
              <select className="field" value={draft.output} onChange={(e) => setDraft((d) => ({ ...d, output: e.target.value as SkillContent['output'] }))}>
                {Object.entries(OUTPUTS).map(([k, v]) => (
                  <option key={k} value={k}>
                    {v}
                  </option>
                ))}
              </select>
            </Field>
          </div>
        </Card>
      ) : (
      <Card title="Type de Skill" description="Ce que l'utilisateur peut encore choisir.">
        <div className="grid gap-3 md:grid-cols-2" role="radiogroup" aria-label="Type de Skill">
          {(
            [
              ['fixed', 'Restitution imposée', "Diapositives, ordre, tableaux et calculs sont fixés par la trame. L'IA n'écrit que les commentaires laissés libres."],
              ['free', 'Méthode', "Règles, vocabulaire et calculs du métier. L'utilisateur choisit librement la forme ; la trame, s'il y en a une, n'est qu'un conseil."],
            ] as const
          ).map(([m, label, text]) => (
            <button
              key={m}
              type="button"
              role="radio"
              aria-checked={draft.mode === m}
              onClick={() => setDraft((d) => ({ ...d, mode: m }))}
              className={`rounded-xl border px-4 py-3 text-left ${draft.mode === m ? 'border-brand-500 bg-brand-50/60 dark:bg-brand-700/10' : 'border-ink-200 hover:border-ink-400 dark:border-ink-700'}`}
            >
              <span className="block text-[13.5px] font-medium">{label}</span>
              <span className="mt-1 block text-[12.5px] text-ink-500">{text}</span>
            </button>
          ))}
        </div>
        {draft.mode === 'fixed' && !draft.outline.sections.some((s) => s.slides.length) && <p className="mt-3 text-[12.5px] text-amber-700 dark:text-amber-400">La trame est vide : décrivez les diapositives dans l'onglet Trame, sinon rien n'est imposé.</p>}
      </Card>
      )}
      <Card
        title="Publication"
        description={saved.enabled ? 'Tous les utilisateurs peuvent choisir ce Skill. Chaque enregistrement leur est proposé aussitôt.' : "Le Skill n'est visible que des personnes qui ont son code d'essai."}
        actions={<Switch checked={saved.enabled} disabled={busy || changed} onChange={publish} label="Publier le Skill" />}
      >
        {changed ? (
          <p className="text-[13px] text-ink-500">Enregistrez vos modifications avant de changer la publication.</p>
        ) : saved.enabled ? (
          <p className="text-[13px] text-ink-500">Pour préparer un changement sans toucher à la version publiée, dupliquez le Skill et travaillez sur la copie.</p>
        ) : (
          <p className="text-[13px] text-ink-600 dark:text-ink-300">
            Pour l'essayer dans {APPS[draft.app].name}, tapez <code className="rounded bg-ink-100 px-1.5 py-0.5 font-mono text-[12.5px] dark:bg-ink-800">/{saved.code}</code> dans la conversation.
          </p>
        )}
      </Card>
    </>
  );
}

function Instructions({ draft, setDraft }: { draft: SkillContent; setDraft: SetDraft }) {
  const setRef = (i: number, v: Partial<SkillContent['references'][number]>) => setDraft((d) => ({ ...d, references: d.references.map((r, k) => (k === i ? { ...r, ...v } : r)) }));
  return (
    <>
      <Card title="Consignes" description="La méthode, écrite comme pour un collègue : objectif, démarche, règles à respecter, ton, contrôles. L'IA les suit dans la discussion et la rédaction.">
        <textarea className="field min-h-80 font-mono text-[12.5px] leading-relaxed" value={draft.instructions} onChange={(e) => setDraft((d) => ({ ...d, instructions: e.target.value }))} placeholder={'Objectif : …\nPublic : …\nRègles :\n- …'} />
      </Card>
      <Card
        title="Annexes"
        description="Textes de référence longs : règles de calcul, catalogue, vocabulaire."
        actions={
          <button className="btn-secondary px-3 py-1.5 text-[13px]" onClick={() => setDraft((d) => ({ ...d, references: [...d.references, { name: 'Nouvelle annexe', text: '' }] }))}>
            <Plus className="h-3.5 w-3.5" /> Ajouter
          </button>
        }
      >
        {!draft.references.length ? (
          <p className="text-[13px] text-ink-500">Aucune annexe.</p>
        ) : (
          <div className="space-y-3">
            {draft.references.map((r, i) => (
              <details key={i} className="rounded-xl border border-ink-200 dark:border-ink-700" open={!r.text}>
                <summary className="flex cursor-pointer items-center gap-2 px-4 py-2.5 text-[13.5px]">
                  <FileText className="h-4 w-4 text-ink-400" /> <span className="flex-1 truncate">{r.name}</span>
                  <span className="text-[12px] tabular-nums text-ink-400">{r.text.length.toLocaleString('fr-FR')} caractères</span>
                </summary>
                <div className="space-y-3 border-t border-ink-100 px-4 py-3 dark:border-ink-800">
                  <div className="flex gap-2">
                    <input className="field" aria-label="Nom de l'annexe" value={r.name} onChange={(e) => setRef(i, { name: e.target.value })} />
                    <Remove label="Retirer l'annexe" onClick={() => setDraft((d) => ({ ...d, references: d.references.filter((_, k) => k !== i) }))} />
                  </div>
                  <textarea className="field min-h-60 font-mono text-[12.5px]" aria-label="Texte de l'annexe" value={r.text} onChange={(e) => setRef(i, { text: e.target.value })} />
                </div>
              </details>
            ))}
          </div>
        )}
      </Card>
    </>
  );
}

function Inputs({ id, draft, setDraft }: { id: string; draft: SkillContent; setDraft: SetDraft }) {
  const { notify, fail } = useAdmin();
  const [connectors, setConnectors] = useState<AdminConnector[] | null>(null);
  useEffect(() => {
    listConnectors()
      .then((r) => setConnectors(r.connectors.filter((c) => !c.apps || c.apps.includes(draft.app))))
      .catch((e) => {
        notify(fail(e), 'error');
        setConnectors([]);
      });
  }, [notify, fail, draft.app]);
  const [skills, setSkills] = useState<SkillSummary[]>([]);
  useEffect(() => {
    listSkills()
      .then(setSkills)
      .catch(() => undefined);
  }, []);
  // Un Skill ne se complète pas lui-même
  const others = skills.filter((s) => s.id !== id);
  const set = (i: number, v: Partial<SkillContent['inputs'][number]>) => setDraft((d) => ({ ...d, inputs: d.inputs.map((x, k) => (k === i ? { ...x, ...v } : x)) }));
  return (
    <>
      <Card
        title="Données attendues"
        description="Ce dont le Skill a besoin, et ce qui se passe si une donnée manque ou si un service ne répond pas."
        actions={
          <button className="btn-secondary px-3 py-1.5 text-[13px]" onClick={() => setDraft((d) => ({ ...d, inputs: [...d.inputs, { id: newId(), label: '', kind: 'file', accept: 'xlsx', hint: '', connector: '', skill: '', check: '', missing: 'ask' }] }))}>
            <Plus className="h-3.5 w-3.5" /> Ajouter
          </button>
        }
      >
        {!draft.inputs.length ? (
          <p className="text-[13px] text-ink-500">Rien de particulier : l'utilisateur décrit son besoin.</p>
        ) : (
          <ul className="space-y-3">
            {draft.inputs.map((x, i) => {
              const slides = slidesUsing(draft, x);
              const ask = replacements(draft, x);
              const wrong = x.check.trim() && new Evaluator({ figures: draft.figures, books: [], balances: new Map(), given: [] }).evaluate(x.check).error;
              return (
                <li key={x.id} className="space-y-2 rounded-xl border border-ink-200 p-3 dark:border-ink-700">
                  <div className="flex items-center gap-2">
                    <select className="field w-36 shrink-0" aria-label="Type" value={x.kind} onChange={(e) => set(i, { kind: e.target.value as SkillInput['kind'], ...(e.target.value === 'connector' && !x.connector ? { connector: draft.connectors[0] ?? connectors?.[0]?.id ?? '' } : {}) })}>
                      <option value="file">Fichier</option>
                      <option value="text">Information</option>
                      <option value="connector">Connecteur</option>
                      <option value="skill">Autre Skill</option>
                    </select>
                    <input className="field" aria-label="Nom" placeholder={x.kind === 'file' ? "Export des coûts du mois" : x.kind === 'text' ? 'Mois à présenter' : x.kind === 'skill' ? 'Règles de rédaction du cabinet' : 'Balances des deux derniers exercices'} value={x.label} onChange={(e) => set(i, { label: e.target.value })} />
                    {x.kind === 'file' && <input className="field w-32 shrink-0" aria-label="Formats acceptés" placeholder="xlsx, csv" value={x.accept} onChange={(e) => set(i, { accept: e.target.value })} />}
                    {x.kind === 'connector' && (
                      <select className="field w-40 shrink-0" aria-label="Connecteur" value={x.connector} onChange={(e) => set(i, { connector: e.target.value })}>
                        {!connectors?.some((c) => c.id === x.connector) && <option value={x.connector}>{x.connector || 'À choisir'}</option>}
                        {connectors?.map((c) => (
                          <option key={c.id} value={c.id}>
                            {c.name}
                          </option>
                        ))}
                      </select>
                    )}
                    {x.kind === 'skill' && (
                      <select className="field w-56 shrink-0" aria-label="Autre Skill" title="Ses consignes et ses annexes complètent celles de ce Skill" value={x.skill} onChange={(e) => set(i, { skill: e.target.value, ...(x.label ? {} : { label: skills.find((s) => s.id === e.target.value)?.name ?? '' }) })}>
                        {!others.some((s) => s.id === x.skill) && <option value={x.skill}>{x.skill || 'À choisir'}</option>}
                        {others.map((s) => (
                          <option key={s.id} value={s.id}>
                            {s.name}
                            {s.enabled ? '' : ' (brouillon)'}
                          </option>
                        ))}
                      </select>
                    )}
                    <Remove label="Retirer" onClick={() => setDraft((d) => ({ ...d, inputs: d.inputs.filter((_, k) => k !== i) }))} />
                  </div>
                  <input className="field" aria-label="Précision" placeholder="Précision affichée à l'utilisateur, par exemple comment la remplacer (facultatif)" value={x.hint} onChange={(e) => set(i, { hint: e.target.value })} />
                  <div className="flex flex-wrap items-center gap-2 text-[13px]">
                    <span className="shrink-0">Si elle manque</span>
                    <select className="field w-72" aria-label="Si elle manque" value={x.missing} onChange={(e) => set(i, { missing: e.target.value as SkillMissing })}>
                      <option value="ask">Demander à l'utilisateur</option>
                      <option value="skip">Continuer et le signaler</option>
                      <option value="stop">{draft.app === 'outlook' ? 'Ne rien produire' : 'Ne pas créer la présentation'}</option>
                    </select>
                    {x.kind !== 'skill' && <input className="field min-w-52 flex-1 font-mono text-[12.5px]" aria-label="Contrôle" title="Formule qui a une valeur quand la donnée est là" placeholder="Contrôle : exercices >= 2 (facultatif)" value={x.check} onChange={(e) => set(i, { check: e.target.value })} />}
                  </div>
                  {x.kind === 'skill' && skills.some((s) => s.id === x.skill && !s.enabled) && <p className="text-[12px] text-amber-800 dark:text-amber-200">Ce Skill est un brouillon : il ne sera ouvert aux utilisateurs qu'une fois publié.</p>}
                  {wrong && <p className="text-[12px] text-danger-700 dark:text-danger-100">Contrôle : {wrong}</p>}
                  {(slides.length > 0 || (ask.length > 0 && x.kind !== 'text')) && (
                    <p className="text-[12px] text-ink-500" title={slides.join('\n')}>
                      {slides.length > 0 && `Sans elle, ${slides.length} diapositive${slides.length > 1 ? 's sont concernées' : ' est concernée'}${slides.length <= 3 ? ` : ${slides.join(', ')}` : ''}. `}
                      {ask.length > 0 && x.kind !== 'text' && `L'utilisateur peut saisir à la place : ${ask.join(', ')}.`}
                    </p>
                  )}
                </li>
              );
            })}
          </ul>
        )}
      </Card>
      <Card title="Connecteurs et recherche web" description="Appliqués pendant le Skill seulement. L'utilisateur en est informé et retrouve ses réglages quand il ne l'utilise plus.">
        {!connectors ? (
          <Loading />
        ) : (
          <ul className="space-y-2">
            <Service name="Recherche web" value={draft.web} onChange={(web) => setDraft((d) => ({ ...d, web }))} />
            {connectors.map((c) => {
              const needed = draft.inputs.some((x) => x.kind === 'connector' && x.connector === c.id);
              return (
                <Service
                  key={c.id}
                  name={c.name}
                  note={[!c.enabled && 'Coupé dans Connecteurs : personne ne peut l\'employer', needed && 'Donne une donnée attendue : toujours activé'].filter(Boolean).join('. ')}
                  value={needed || draft.connectors.includes(c.id) ? 'on' : draft.connectorsOff.includes(c.id) ? 'off' : 'user'}
                  disabled={needed}
                  onChange={(v) =>
                    setDraft((d) => ({
                      ...d,
                      connectors: [...d.connectors.filter((x) => x !== c.id), ...(v === 'on' ? [c.id] : [])],
                      connectorsOff: [...d.connectorsOff.filter((x) => x !== c.id), ...(v === 'off' ? [c.id] : [])],
                    }))
                  }
                />
              );
            })}
            <li className="border-t border-ink-100 pt-3 dark:border-ink-800">
              <label className="flex items-center gap-3 text-[13.5px]">
                <Switch checked={draft.connectorsOff.includes(ALL_OTHERS)} onChange={(v) => setDraft((d) => ({ ...d, connectorsOff: [...d.connectorsOff.filter((x) => x !== ALL_OTHERS), ...(v ? [ALL_OTHERS] : [])] }))} label="Désactiver tous les autres connecteurs" />
                Désactiver tous les connecteurs que ce Skill n'active pas, y compris ceux ajoutés plus tard
              </label>
            </li>
          </ul>
        )}
      </Card>
    </>
  );
}

/** Conduite d'un service pendant le Skill. */
function Service({ name, note, value, disabled, onChange }: { name: string; note?: string; value: SkillContent['web']; disabled?: boolean; onChange: (v: SkillContent['web']) => void }) {
  return (
    <li className="flex items-center gap-3 text-[13.5px]">
      <span className="min-w-0 flex-1">
        {name}
        {note && <span className="block text-[12px] text-ink-500">{note}</span>}
      </span>
      <select className="field w-60 shrink-0" aria-label={name} value={value} disabled={disabled} onChange={(e) => onChange(e.target.value as SkillContent['web'])}>
        <option value="user">Au choix de l'utilisateur</option>
        <option value="on">Activer</option>
        <option value="off">Désactiver</option>
      </select>
    </li>
  );
}

function Versions({ id, current, busy, onRestore }: { id: string; current: number; busy: boolean; onRestore: (v: number) => void }): ReactNode {
  const { notify, fail } = useAdmin();
  const [list, setList] = useState<SkillVersion[] | null>(null);
  useEffect(() => {
    skillVersions(id)
      .then(setList)
      .catch((e) => notify(fail(e), 'error'));
  }, [id, current, notify, fail]);
  if (!list) return <Loading />;
  return (
    <Card padded={false} title="Versions enregistrées" description="Reprendre une version en crée une nouvelle : rien n'est perdu.">
      {!list.length ? (
        <Empty icon={<History className="h-5 w-5" />} title="Aucune version" />
      ) : (
        <ul className="divide-y divide-ink-100 dark:divide-ink-800">
          {list.map((v) => (
            <li key={v.version} className="flex items-center gap-3 px-5 py-3 text-[13.5px]">
              <span className="w-24 font-medium">Version {v.version}</span>
              <span className="flex-1 truncate text-ink-500">
                {v.name} · {when(v.updatedAt)} · {v.updatedBy}
              </span>
              {v.version === current ? (
                <Badge tone="info">En cours</Badge>
              ) : (
                <button className="btn-secondary px-2.5 py-1 text-[12.5px]" disabled={busy} onClick={() => onRestore(v.version)}>
                  <RotateCcw className="h-3.5 w-3.5" /> Reprendre
                </button>
              )}
            </li>
          ))}
        </ul>
      )}
    </Card>
  );
}
