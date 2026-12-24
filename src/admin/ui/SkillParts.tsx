import { Trash2 } from 'lucide-react';
import type { SkillContent } from '../../skills/types';

export type SetDraft = (f: (d: SkillContent) => SkillContent) => void;

export function Remove({ label, onClick }: { label: string; onClick: () => void }) {
  return (
    <button type="button" className="shrink-0 rounded-lg p-2 text-ink-400 hover:bg-danger-50 hover:text-danger-700 dark:hover:bg-danger-700/20" title={label} aria-label={label} onClick={onClick}>
      <Trash2 className="h-4 w-4" />
    </button>
  );
}
