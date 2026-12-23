import { Trash2 } from 'lucide-react';
import type { SkillContent } from '../../skills/types';

export type SetDraft = (f: (d: SkillContent) => SkillContent) => void;

export function Remove({ label, onClick }: { label: string; onClick: () => void }) {
  return (
    <button type="button" className="shrink-0 rounded-lg p-2 text-ink-400 hover:bg-brand-50 hover:text-brand-700 dark:hover:bg-brand-700/20" title={label} aria-label={label} onClick={onClick}>
      <Trash2 className="h-4 w-4" />
    </button>
  );
}
