import { useEffect, useRef, useState } from 'react';
import { FileUp, Loader2, Plus, BookOpenCheck, Sparkles } from 'lucide-react';
import { createSkill, listSkills, previewImport } from '../api';
import { emptySkill, SkillSummary } from '../../skills/types';
import { importSkillFile } from '../../skills/importZip';
import { Badge, Card, Empty, Loading, Page } from './kit';
import { go, useAdmin, when } from './hooks';
import SkillEditor from './SkillEditor';
import SkillImport, { Incoming } from './SkillImport';
import { OUTPUTS } from './outlookLabels';
import { APP_IDS, AppId, APPS, isApp } from '../../apps/app';

const LAST_APP = 'inexia.admin.skillsApp';

export default function SkillsPage({ id, assistant }: { id?: string; assistant?: boolean }) {
  return id ? <SkillEditor key={id} id={id} assistant={assistant} /> : <SkillList />;
}

function SkillList() {
  const { notify, fail } = useAdmin();
  const [skills, setSkills] = useState<SkillSummary[] | null>(null);
  const [busy, setBusy] = useState(false);
  const [app, setApp] = useState<AppId>(() => (isApp(sessionStorage.getItem(LAST_APP)) ? (sessionStorage.getItem(LAST_APP) as AppId) : 'powerpoint'));
  const show = (a: AppId) => {
    sessionStorage.setItem(LAST_APP, a);
    setApp(a);
  };
  const [incoming, setIncoming] = useState<Incoming | null>(null);
  const file = useRef<HTMLInputElement>(null);

  useEffect(() => {
    listSkills()
      .then(setSkills)
      .catch((e) => {
        notify(fail(e), 'error');
        setSkills([]);
      });
  }, [notify, fail]);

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
  const add = (assistant = false) =>
    run(async () => {
      const s = await createSkill({ ...emptySkill(app), name: 'Nouveau Skill' });
      go('skills', s.id, ...(assistant ? ['assistant'] : []));
    });
  const importFile = (f: File) =>
    run(async () => {
      if (/\.json$/i.test(f.name)) {
        if (f.size > 3_000_000) throw new Error('Fichier trop volumineux (3 Mo au plus).');
        let pkg: unknown;
        try {
          pkg = JSON.parse((await f.text()).replace(/^\uFEFF/, ''));
        } catch {
          throw new Error('Fichier illisible : choisissez un Skill exporté d\'InexIA (.inexia-skill.json).');
        }
        return setIncoming({ file: f.name, pkg, preview: await previewImport(pkg) });
      }
      const r = await importSkillFile(f);
      const s = await createSkill({ ...r.skill, app });
      notify(`« ${s.name} » importé en brouillon.`);
      if (r.ignored.length) notify(`Non repris, car un Skill n'exécute pas de code : ${r.ignored.join(', ')}. Ses calculs sont à recréer dans l'onglet « Calculs ».`, 'info');
      if (r.others.length) notify(`L'archive contient d'autres Skills, non importés : ${r.others.join(', ')}.`, 'info');
      go('skills', s.id);
    });

  const list = skills?.filter((s) => s.app === app);

  return (
    <Page
      title="Skills"
      description="Méthodes prêtes à l'emploi : l'utilisateur choisit un Skill avec « / » ou le menu « + », et InexIA suit ses consignes. Chaque Skill est fait pour une application."
      actions={
        <>
          <input
            ref={file}
            type="file"
            accept=".json,.zip,.skill,.md"
            className="hidden"
            onChange={(e) => {
              const f = e.target.files?.[0];
              e.target.value = '';
              if (f) void importFile(f);
            }}
          />
          <button className="btn-secondary px-3 py-1.5 text-[13px]" disabled={busy} onClick={() => file.current?.click()}>
            {busy ? <Loader2 className="h-3.5 w-3.5 animate-spin" /> : <FileUp className="h-3.5 w-3.5" />} Importer
          </button>
          <button className="btn-secondary px-3 py-1.5 text-[13px]" disabled={busy} onClick={() => add()}>
            <Plus className="h-3.5 w-3.5" /> Nouveau
          </button>
          <button className="btn-primary px-3 py-1.5 text-[13px]" disabled={busy} onClick={() => add(true)}>
            <Sparkles className="h-3.5 w-3.5" /> Créer avec l'IA
          </button>
        </>
      }
    >
      {incoming && <SkillImport key={incoming.file + incoming.preview.exportedAt} incoming={incoming} onCancel={() => setIncoming(null)} />}
      <div className="flex gap-1 border-b border-ink-200 dark:border-ink-800" role="tablist" aria-label="Application">
        {APP_IDS.map((a) => (
          <button key={a} role="tab" aria-selected={app === a} onClick={() => show(a)} className={`-mb-px border-b-2 px-3 py-2 text-[13.5px] ${app === a ? 'border-brand-500 font-medium' : 'border-transparent text-ink-500 hover:text-ink-800'}`}>
            {APPS[a].name}
            {skills && <span className="ml-1.5 text-[11.5px] tabular-nums text-ink-400">{skills.filter((s) => s.app === a).length}</span>}
          </button>
        ))}
      </div>
      {!list ? (
        <Loading label="Lecture des Skills…" />
      ) : (
        <Card padded={false}>
          {!list.length ? (
            <Empty icon={<BookOpenCheck className="h-5 w-5" />} title={`Aucun Skill pour ${APPS[app].name}`}>
              Créez-en un avec l'IA à partir d'exemples, importez un Skill exporté d'un autre environnement InexIA (.json), ou une archive .zip au format standard (SKILL.md et ses références).
            </Empty>
          ) : (
            <ul className="divide-y divide-ink-100 dark:divide-ink-800">
              {list.map((s) => (
                <li key={s.id}>
                  <button className="flex w-full items-start gap-4 px-5 py-4 text-left hover:bg-ink-50 dark:hover:bg-ink-800/50" onClick={() => go('skills', s.id)}>
                    <span className="mt-0.5 flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-brand-50 text-brand-600 dark:bg-brand-700/20">
                      <BookOpenCheck className="h-4 w-4" />
                    </span>
                    <span className="min-w-0 flex-1">
                      <span className="flex items-center gap-2">
                        <span className="truncate text-[14px] font-medium">{s.name}</span>
                        <Badge tone={s.enabled ? 'success' : 'neutral'} dot>
                          {s.enabled ? 'Publié' : 'Brouillon'}
                        </Badge>
                        <Badge>{s.app === 'outlook' ? OUTPUTS[s.output] : s.mode === 'fixed' ? 'Restitution imposée' : 'Méthode'}</Badge>
                      </span>
                      <span className="mt-0.5 line-clamp-2 block text-[12.5px] text-ink-500">{s.description || 'Sans description'}</span>
                    </span>
                    <span className="shrink-0 text-right text-[12px] text-ink-500">
                      Version {s.version}
                      <span className="block text-ink-400">{when(s.updatedAt)}</span>
                    </span>
                  </button>
                </li>
              ))}
            </ul>
          )}
        </Card>
      )}
    </Page>
  );
}
