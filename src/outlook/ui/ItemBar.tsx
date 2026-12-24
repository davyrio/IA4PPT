import { AlertTriangle, CalendarDays, Mail, PenLine } from 'lucide-react';
import { isInternal } from '../people';
import { hour, longDate } from '../slots';
import { useOutlook } from '../store';

const LABEL = { read: 'Mail ouvert', compose: 'Brouillon en cours', event: 'Rendez-vous ouvert', eventCompose: 'Invitation en cours' };
const ICON = { read: Mail, compose: PenLine, event: CalendarDays, eventCompose: CalendarDays };

/** Élément d'Outlook dont parle « ce mail », et rappel si l'expéditeur est externe. */
export default function ItemBar() {
  const { item, domains, account } = useOutlook();
  if (item.kind === 'none') return null;
  const Icon = ICON[item.kind];
  const outside = item.kind === 'read' && item.from && domains.length > 0 && !isInternal(item.from.address, domains);
  return (
    <div className="flex items-start gap-2 border-t border-ink-100 px-4 py-2 text-[11px] dark:border-ink-800">
      <Icon className="mt-0.5 h-3.5 w-3.5 shrink-0 text-brand-500" />
      <div className="min-w-0 flex-1">
        <p className="truncate font-medium text-ink-800 dark:text-ink-100" title={item.subject}>
          {LABEL[item.kind]} : {item.subject || 'sans objet'}
        </p>
        {(item.from || item.start) && (
          <p className="truncate text-ink-500">
            {item.start ? `${longDate(item.start)}${item.end ? ` à ${hour(item.end)}` : ''}${item.kind === 'read' && item.from ? `, ${item.from.name || item.from.address}` : ''}` : item.from?.address === account?.email ? 'De vous' : item.from?.name || item.from?.address}
          </p>
        )}
        {outside && (
          <p className="flex items-center gap-1 text-amber-700 dark:text-amber-300">
            <AlertTriangle className="h-3 w-3 shrink-0" /> <span className="truncate">Expéditeur externe : {item.from!.address}</span>
          </p>
        )}
      </div>
    </div>
  );
}
