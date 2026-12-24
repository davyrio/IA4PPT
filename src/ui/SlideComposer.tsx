import { Wand2, Zap } from 'lucide-react';
import { slideTitles } from '../edit/slides';
import { useStore } from '../state/store';
import Composer, { ComposerProps, MenuItem } from './Composer';

/** Zone de saisie de PowerPoint : mention d'une diapositive, création directe, application automatique. */
export default function SlideComposer(props: Pick<ComposerProps, 'draft' | 'onDraftConsumed'>) {
  const { settings, updateSettings, template, requestAutoApply } = useStore();
  const inDocument = template.status === 'ready' && template.source === 'document';
  const toggle = (key: 'directBuild' | 'autoApply') => updateSettings({ ...settings, [key]: !settings[key] });
  return (
    <Composer
      {...props}
      mentions={inDocument ? slideTitles : undefined}
      placeholder={inDocument ? 'Décrivez la présentation à créer… (@ pour une diapositive, / pour un Skill)' : 'Décrivez la présentation à créer… (/ pour un Skill)'}
      menuItems={(close) => (
        <>
          <MenuItem icon={Zap} label="Créer directement" hint="Diapositives créées sans attendre la validation du plan" checked={settings.directBuild} onClick={() => toggle('directBuild')} />
          <MenuItem
            icon={Wand2}
            label="Appliquer automatiquement"
            hint="Plan et mises en forme, sans demander l'accord"
            checked={settings.autoApply}
            onClick={() => {
              close();
              if (settings.autoApply) toggle('autoApply');
              else requestAutoApply();
            }}
          />
        </>
      )}
      chips={
        <>
          {settings.directBuild && (
            <button className="inline-flex items-center gap-1 rounded-full bg-amber-50 px-2 py-0.5 text-[11px] text-amber-700 hover:bg-amber-100 dark:bg-amber-500/10 dark:text-amber-300" onClick={() => toggle('directBuild')} title="Création directe activée (cliquer pour désactiver)">
              <Zap className="h-3 w-3" /> Direct
            </button>
          )}
          {settings.autoApply && (
            <button className="inline-flex items-center gap-1 rounded-full bg-violet-50 px-2 py-0.5 text-[11px] text-violet-700 hover:bg-violet-100 dark:bg-violet-500/10 dark:text-violet-300" onClick={() => toggle('autoApply')} title="Application automatique activée : plan et mises en forme sans demander l'accord (cliquer pour désactiver)">
              <Wand2 className="h-3 w-3" /> Auto
            </button>
          )}
        </>
      }
    />
  );
}
