import { useMemo, useState } from 'react';
import { Loader2 } from 'lucide-react';
import { checkFigures } from '../../data/formula';
import { findLeaks } from '../../skills/sensitive';
import type { ImportMap, ImportPreview, PackageRef } from '../../skills/transfer';
import { importPackage } from '../api';
import { Card, Notice } from './kit';
import { go, useAdmin, when } from './hooks';
import { APPS } from '../../apps/app';

export interface Incoming {
  file: string;
  pkg: unknown;
  preview: ImportPreview;
}

/** Skill exporté d'un autre environnement : ce qui change ici, et les correspondances à confirmer. */
export default function SkillImport({ incoming, onCancel }: { incoming: Incoming; onCancel: () => void }) {
  const { notify, fail } = useAdmin();
  const { preview: p, pkg } = incoming;
  const [busy, setBusy] = useState(false);
  const [map, setMap] = useState<ImportMap>(() => ({ connectors: Object.fromEntries(p.connectors.map((c) => [c.id, c.match])), skills: Object.fromEntries(p.skills.map((s) => [s.id, s.match])) }));
  const old = p.existing;
  const bad = useMemo(() => [...checkFigures(p.skill.figures)], [p]);
  const leaks = useMemo(() => findLeaks(p.skill, '', []), [p]);
  const lost = [...p.connectors.filter((c) => !map.connectors[c.id]), ...p.skills.filter((s) => !map.skills[s.id])];

  const run = async (expected?: number) => {
    setBusy(true);
    try {
      const s = await importPackage(pkg, map, expected);
      notify(expected === undefined ? `« ${s.name} » importé en brouillon.` : `« ${s.name} » mis à jour : version ${s.version}${s.enabled ? ', proposée aux utilisateurs' : ' (brouillon)'}.`);
      go('skills', s.id);
    } catch (e) {
      notify(fail(e), 'error');
      setBusy(false);
    }
  };
  const warnings = [
    old?.enabled && 'Ce Skill est publié ici : la mise à jour sera proposée aux utilisateurs tout de suite.',
    old?.source && old.source > p.version && `Une version plus récente (${old.source}) a déjà été importée ici ; ce fichier contient la version ${p.version}.`,
    old?.edited && "Il a été modifié ici, hors import : la mise à jour remplace ces modifications (elles restent dans l'onglet « Versions »).",
    lost.length && `Sans correspondance ici : ${lost.map((x) => x.name).join(', ')}. Le Skill le signalera à l'utilisateur, avec la conduite prévue si la donnée manque.`,
    bad.length && `Formules non comprises par cette version de l'application : ${bad.slice(0, 3).map(([k, v]) => `${k} (${v})`).join(', ')}.`,
    leaks.length && `Données de client possibles : ${leaks.slice(0, 4).map((l) => `${l.where} : ${l.text}`).join(' ; ')}.`,
  ].filter((x): x is string => !!x);

  return (
    <Card
      title={`Importer « ${p.skill.name} » dans ${APPS[p.skill.app].name}`}
      description={`${incoming.file}. Version ${p.version} de l'environnement de départ${p.exportedAt ? `, exportée ${when(p.exportedAt)}` : ''}.`}
      footer={
        <div className="flex flex-wrap justify-end gap-2">
          <button className="btn-secondary px-3 py-1.5 text-[13px]" disabled={busy} onClick={onCancel}>
            Annuler
          </button>
          <button className={`${old ? 'btn-secondary' : 'btn-primary'} px-3 py-1.5 text-[13px]`} disabled={busy} onClick={() => void run()}>
            {busy && !old && <Loader2 className="h-3.5 w-3.5 animate-spin" />} {old ? 'Créer un Skill séparé' : 'Importer en brouillon'}
          </button>
          {old && (
            <button className="btn-primary px-3 py-1.5 text-[13px]" disabled={busy} onClick={() => void run(old.version)}>
              {busy && <Loader2 className="h-3.5 w-3.5 animate-spin" />} Mettre à jour
            </button>
          )}
        </div>
      }
    >
      <div className="space-y-4 text-[13.5px]">
        <p>
          {old
            ? `Ce Skill existe déjà ici${old.name === p.skill.name ? '' : ` sous le nom « ${old.name} »`} (version ${old.version}). « Mettre à jour » en crée la version ${old.version + 1}. « Créer un Skill séparé » ajoute un brouillon à côté.`
            : 'Il sera créé en brouillon : vous pourrez l\'essayer avec son code avant de le publier.'}
        </p>
        <Links title="Connecteurs" refs={p.connectors} here={p.here.connectors} value={map.connectors} onChange={(connectors) => setMap((m) => ({ ...m, connectors }))} />
        <Links title="Autres Skills" refs={p.skills} here={p.here.skills} value={map.skills} onChange={(skills) => setMap((m) => ({ ...m, skills }))} />
        {warnings.length > 0 && (
          <Notice tone="warning" title="À savoir avant d'importer">
            <ul className="list-disc space-y-1 pl-4">
              {warnings.map((w) => (
                <li key={w}>{w}</li>
              ))}
            </ul>
          </Notice>
        )}
      </div>
    </Card>
  );
}

function Links({ title, refs, here, value, onChange }: { title: string; refs: PackageRef[]; here: PackageRef[]; value: Record<string, string>; onChange: (v: Record<string, string>) => void }) {
  if (!refs.length) return null;
  return (
    <div>
      <p className="mb-1.5 font-medium">{title}</p>
      <ul className="space-y-2">
        {refs.map((r) => (
          <li key={r.id} className="flex items-center gap-3">
            <span className="min-w-0 flex-1 truncate">{r.name}</span>
            <select className="field w-72 shrink-0" aria-label={`Correspondance de ${r.name}`} value={value[r.id] ?? ''} onChange={(e) => onChange({ ...value, [r.id]: e.target.value })}>
              <option value="">Aucune correspondance ici</option>
              {here.map((h) => (
                <option key={h.id} value={h.id}>
                  {h.name}
                </option>
              ))}
            </select>
          </li>
        ))}
      </ul>
    </div>
  );
}
