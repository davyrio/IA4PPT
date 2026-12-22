import { useStore } from '../state/store';
import { formatDollars } from '../llm/usage';

const day = (iso?: string) => (iso ? new Date(iso).toLocaleDateString('fr-FR', { day: 'numeric', month: 'long' }) : '');

/**
 * Sous la zone de saisie : coût estimé de la présentation en cours et part du budget de la clé
 * consommée (rien si la clé n'a pas de plafond). Vert, orange au-delà de 80 %, rouge une fois
 * le plafond atteint (avec la date de remise à zéro).
 */
export default function UsageLine() {
  const { conversation, budget } = useStore();
  const cost = conversation.cost ?? 0;
  const pct = budget ? Math.floor(budget.ratio * 100) : 0;
  const full = budget && budget.ratio >= 1 ? budget.limits.filter((l) => l.spend >= l.max) : [];
  const tone = !budget ? '' : full.length ? 'bg-red-500' : budget.ratio >= 0.8 ? 'bg-amber-500' : 'bg-emerald-500';
  const detail = budget?.limits.map((l) => `Par ${l.label} : ${formatDollars(l.spend)} sur ${formatDollars(l.max)}${l.resetAt ? `, remis à zéro le ${day(l.resetAt)}` : ''}`).join('\n');

  return (
    <div className="mt-1.5 flex items-center gap-2 text-[10px] text-ink-400">
      <span className="w-16 shrink-0 truncate" title="Coût estimé des appels au modèle pour cette présentation (plan, rédaction, retouches), d'après les tarifs du proxy. La recherche web n'est pas comptée.">
        {cost > 0 ? `≈ ${formatDollars(cost)}` : ''}
      </span>
      <span className="min-w-0 flex-1 truncate text-center">InexIA peut se tromper. Relisez avant diffusion.</span>
      <span className="flex w-16 shrink-0 items-center justify-end gap-1" title={budget ? `Budget de votre clé\n${detail}` : undefined}>
        {budget && (
          <>
            {full.length ? (
              <span className="truncate text-red-600">Budget atteint</span>
            ) : (
              <>
                <span className="relative h-1.5 w-8 overflow-hidden rounded-full bg-ink-200 dark:bg-ink-700">
                  <span className={`absolute inset-y-0 left-0 rounded-full ${tone}`} style={{ width: `${Math.min(100, pct)}%` }} />
                </span>
                <span>{pct} %</span>
              </>
            )}
          </>
        )}
      </span>
    </div>
  );
}
