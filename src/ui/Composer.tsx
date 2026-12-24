import ModelPicker from './ModelPicker';
import UsageLine from './UsageLine';
import { ClipboardEvent, DragEvent, KeyboardEvent, useEffect, useRef, useState } from 'react';
import { ArrowUp, BookOpenCheck, Check, ChevronRight, Globe, Paperclip, Plug, Plus, Square, Zap, Wand2 } from 'lucide-react';
import { useStore } from '../state/store';
import { ACCEPT, Attachment, MAX_TOTAL_BYTES, readAttachment } from '../llm/attachments';
import ConnectorsMenu from './ConnectorsMenu';
import AttachmentChip from './AttachmentChip';
import { slideTitles } from '../edit/slides';
import { SkillChip, SkillList } from './SkillPicker';
import { ServicesRestored } from './SkillServices';
import { useSkillSearch } from './useSkillSearch';
import { ATTACH_EVENT } from './NeedsCard';
import { fetchTrial, parseSlash } from '../skills/client';
import type { SkillSummary } from '../skills/types';

interface Pending {
  key: string;
  name: string;
  attachment?: Attachment;
  error?: string;
}

export default function Composer({ draft, onDraftConsumed }: { draft?: string; onDraftConsumed?: () => void }) {
  const { send, stop, busy, settings, live, updateSettings, template, modelBlocker, connectors, requestAutoApply, skill, skills, pickSkill, conversation } = useStore();
  const [text, setText] = useState('');
  const [files, setFiles] = useState<Pending[]>([]);
  const [menu, setMenu] = useState<null | 'main' | 'connectors' | 'skills'>(null);
  const [dragging, setDragging] = useState(false);
  const ref = useRef<HTMLTextAreaElement>(null);
  const fileInput = useRef<HTMLInputElement>(null);
  const menuRef = useRef<HTMLDivElement>(null);
  const inDocument = template.status === 'ready' && template.source === 'document';
  // Mention « @diapoN » : liste des diapositives quand le texte se termine par « @… » sans numéro
  const mentionOpen = inDocument && /(^|\s)@(?:d(?:i(?:a(?:p(?:o(?:s(?:i(?:t(?:i(?:v(?:e)?)?)?)?)?)?)?)?)?)?|s(?:l(?:i(?:d(?:e)?)?)?)?)?$/i.test(text);
  const [slides, setSlides] = useState<{ index: number; title: string }[] | null>(null);
  useEffect(() => {
    if (!mentionOpen) return;
    slideTitles()
      .then(setSlides)
      .catch(() => setSlides([]));
  }, [mentionOpen]);
  const mention = (n: number) => {
    const t = text.replace(/@\w*$/, `@diapo${n} `);
    setText(t);
    requestAnimationFrame(() => {
      ref.current?.focus();
      ref.current?.setSelectionRange(t.length, t.length);
    });
  };

  // « Joindre un fichier » depuis la carte des données manquantes
  useEffect(() => {
    const open = () => fileInput.current?.click();
    window.addEventListener(ATTACH_EVENT, open);
    return () => window.removeEventListener(ATTACH_EVENT, open);
  }, []);

  // « / » en début de saisie : liste des Skills, filtrée au fil de la frappe
  const [slashClosed, setSlashClosed] = useState(false);
  const slash = !slashClosed && /^\/(?:[^\n]{0,60}|essai-[^\n]*)$/i.test(text) ? text.slice(1) : null;
  const slashSearch = useSkillSearch(slash);
  const [skillQuery, setSkillQuery] = useState('');
  const menuSearch = useSkillSearch(menu === 'skills' ? skillQuery : null);
  const [at, setAt] = useState(0);
  useEffect(() => setAt(0), [slash]);
  /** « / » suivi d'un Skill introuvable : le message n'est pas envoyé */
  const [slashError, setSlashError] = useState('');
  const [resolving, setResolving] = useState(false);
  useEffect(() => {
    if (!text.startsWith('/')) setSlashClosed(false);
    setSlashError('');
  }, [text]);
  const choose = (s: SkillSummary) => {
    pickSkill(s);
    if (slash !== null) setText('');
    setMenu(null);
    setSkillQuery('');
    requestAnimationFrame(() => ref.current?.focus());
  };

  // « Modifier… » dans la barre de diapositive : la mention est posée dans la zone de saisie
  useEffect(() => {
    const onCompose = (e: Event) => {
      const t = String((e as CustomEvent).detail ?? '');
      setText((cur) => (cur.trim() ? `${t}${cur.replace(/^@\S+\s*/, '')}` : t));
      requestAnimationFrame(() => {
        const el = ref.current;
        el?.focus();
        el?.setSelectionRange(el.value.length, el.value.length);
      });
    };
    window.addEventListener('inexia:compose', onCompose);
    return () => window.removeEventListener('inexia:compose', onCompose);
  }, []);

  // Suggestion choisie dans l'écran d'accueil
  useEffect(() => {
    if (draft !== undefined) {
      setText(draft);
      onDraftConsumed?.();
      requestAnimationFrame(() => {
        ref.current?.focus();
        ref.current?.setSelectionRange(draft.length, draft.length);
      });
    }
  }, [draft, onDraftConsumed]);

  // Hauteur automatique (jusqu'à ~8 lignes)
  useEffect(() => {
    const el = ref.current;
    if (!el) return;
    el.style.height = 'auto';
    el.style.height = `${Math.min(el.scrollHeight, 180)}px`;
  }, [text]);

  // Fermeture du menu au clic à l'extérieur
  useEffect(() => {
    if (!menu) return;
    const close = (e: MouseEvent) => {
      if (!menuRef.current?.contains(e.target as Node)) setMenu(null);
    };
    document.addEventListener('mousedown', close);
    return () => document.removeEventListener('mousedown', close);
  }, [menu]);

  const addFiles = (list: FileList | File[]) => {
    const arr = Array.from(list);
    if (!arr.length) return;
    const items = arr.map((f) => ({ key: `${f.name}-${f.size}-${Math.random()}`, name: f.name }));
    setFiles((cur) => [...cur, ...items]);
    arr.forEach(async (f, i) => {
      const key = items[i].key;
      try {
        const attachment = await readAttachment(f);
        setFiles((cur) => {
          const total = cur.reduce((n, p) => n + (p.attachment?.size ?? 0), 0) + attachment.size;
          return cur.map((p) => (p.key === key ? (total > MAX_TOTAL_BYTES ? { ...p, error: `Trop de fichiers : ${MAX_TOTAL_BYTES / 1024 / 1024} Mo au plus par message` } : { ...p, attachment }) : p));
        });
      } catch (e) {
        setFiles((cur) => cur.map((p) => (p.key === key ? { ...p, error: e instanceof Error ? e.message : String(e) } : p)));
      }
    });
  };

  const reading = files.some((f) => !f.attachment && !f.error);
  const ready = files.filter((f) => f.attachment).map((f) => f.attachment!);
  const canSend = !busy && !reading && !resolving && !modelBlocker && (text.trim() || ready.length > 0 || (!!skill?.def && !conversation.messages.some((m) => m.role === 'user')));

  const submit = async () => {
    if (!canSend) return;
    let t = text;
    // « /Skill demande » en un seul message : le Skill est activé, puis la demande est envoyée
    const start = parseSlash(t, skills ?? []);
    if (start) {
      if ('unknown' in start) return setSlashError(`Aucun Skill ne correspond à « /${start.unknown} ». Choisissez-le dans la liste, ou retirez « / » pour envoyer ce texte tel quel.`);
      let s: SkillSummary;
      if ('code' in start) {
        setResolving(true);
        try {
          s = await fetchTrial(start.code);
        } catch (e) {
          return setSlashError(`Le Skill « ${start.code} » n'a pas pu être activé : ${e instanceof Error ? e.message : String(e)} Votre message n'est pas envoyé.`);
        } finally {
          setResolving(false);
        }
      } else s = start.skill;
      pickSkill(s);
      t = start.rest;
    }
    setText('');
    setFiles([]);
    send(t, ready);
  };

  const onKey = (e: KeyboardEvent<HTMLTextAreaElement>) => {
    if (slash !== null) {
      const n = slashSearch.list.length;
      if (e.key === 'Escape') {
        setSlashClosed(true);
        return;
      }
      if (n && (e.key === 'ArrowDown' || e.key === 'ArrowUp')) {
        e.preventDefault();
        setAt((i) => (i + (e.key === 'ArrowDown' ? 1 : n - 1)) % n);
        return;
      }
      if ((e.key === 'Enter' && !e.shiftKey) || e.key === 'Tab') {
        e.preventDefault();
        // Une demande suit le code ou le nom du Skill : tout part en un seul message
        const start = parseSlash(text, skills ?? []);
        const whole = !!start && ('unknown' in start ? !n : !!start.rest);
        if (whole && e.key === 'Enter') void submit();
        else if (n) choose(slashSearch.list[Math.min(at, n - 1)]);
        return;
      }
    }
    if (mentionOpen && e.key === 'Escape') {
      setText((t) => t.replace(/@\w*$/, ''));
      return;
    }
    if (e.key === 'Enter' && !e.shiftKey && !e.nativeEvent.isComposing) {
      e.preventDefault();
      void submit();
    }
  };

  const onDrop = (e: DragEvent) => {
    e.preventDefault();
    setDragging(false);
    if (e.dataTransfer.files?.length) addFiles(e.dataTransfer.files);
  };
  const onPaste = (e: ClipboardEvent) => {
    if (e.clipboardData.files?.length) {
      e.preventDefault();
      addFiles(e.clipboardData.files);
    }
  };

  const toggle = (key: 'webSearch' | 'directBuild' | 'autoApply') => updateSettings({ ...settings, [key]: !settings[key] });
  const activeConnectors = (connectors ?? []).filter((c) => c.connected && !live.connectorsOff.includes(c.id));
  // Recherche web imposée par le Skill : le réglage de l'utilisateur ne se change pas d'ici
  const webFixed = !!skill?.def && skill.def.web !== 'user';

  return (
    <div className="shrink-0 px-3 pb-3 pt-1">
      <div
        onDragOver={(e) => {
          e.preventDefault();
          setDragging(true);
        }}
        onDragLeave={() => setDragging(false)}
        onDrop={onDrop}
        className={`relative rounded-2xl border bg-white shadow-sm transition-shadow focus-within:shadow-md dark:bg-ink-900 ${
          dragging ? 'border-brand-500 ring-2 ring-brand-500/20' : 'border-ink-200 focus-within:border-ink-300 dark:border-ink-700'
        }`}
      >
        {mentionOpen && (
          <div className="absolute bottom-full left-0 z-20 mb-1 max-h-64 w-full overflow-y-auto rounded-xl border border-ink-200 bg-white p-1 text-[12px] shadow-lg dark:border-ink-700 dark:bg-ink-900">
            <p className="px-2 py-1 text-[10px] font-semibold uppercase tracking-wide text-ink-400">Modifier la diapositive…</p>
            {!slides && <p className="px-2 py-1.5 text-ink-500">Lecture des diapositives…</p>}
            {slides?.map((s) => (
              <button
                key={s.index}
                className="flex w-full items-baseline gap-2 rounded-lg px-2 py-1 text-left hover:bg-ink-50 dark:hover:bg-ink-800"
                onMouseDown={(e) => {
                  e.preventDefault();
                  mention(s.index);
                }}
              >
                <span className="w-6 shrink-0 text-right tabular-nums text-ink-400">{s.index}</span>
                <span className="truncate text-ink-800 dark:text-ink-100">{s.title || 'Sans titre'}</span>
              </button>
            ))}
          </div>
        )}
        {slash !== null && (
          <div className="absolute bottom-full left-0 z-20 mb-1 max-h-72 w-full overflow-y-auto rounded-xl border border-ink-200 bg-white p-1 shadow-lg dark:border-ink-700 dark:bg-ink-900">
            <p className="px-2 py-1 text-[10px] font-semibold uppercase tracking-wide text-ink-400">Skills</p>
            <SkillList {...slashSearch} active={at} onPick={choose} />
          </div>
        )}
        <ServicesRestored />
        <SkillChip files={files.map((f) => f.name)} onAttach={() => fileInput.current?.click()} />
        {files.length > 0 && (
          <div className="flex flex-wrap gap-1.5 px-2.5 pt-2.5">
            {files.map((f) => (
              <AttachmentChip key={f.key} name={f.name} attachment={f.attachment} loading={!f.attachment && !f.error} error={f.error} onRemove={() => setFiles((cur) => cur.filter((x) => x.key !== f.key))} />
            ))}
          </div>
        )}
        {slashError && (
          <p role="alert" className="px-3.5 pt-2 text-[12px] leading-snug text-red-700 dark:text-red-300">
            {slashError}
          </p>
        )}
        <textarea
          ref={ref}
          value={text}
          onChange={(e) => setText(e.target.value)}
          onKeyDown={onKey}
          onPaste={onPaste}
          rows={1}
          placeholder={dragging ? 'Déposez vos fichiers ici' : inDocument ? 'Décrivez la présentation à créer… (@ pour une diapositive, / pour un Skill)' : 'Décrivez la présentation à créer… (/ pour un Skill)'}
          className="block w-full resize-none bg-transparent px-3.5 pt-3 text-sm leading-relaxed text-ink-900 placeholder:text-ink-400 focus:outline-none dark:text-ink-100"
        />
        <div className="flex flex-wrap items-center gap-1 px-2 pb-2 pt-1">
          <div className="relative" ref={menuRef}>
            <button className="icon-btn h-8 w-8" title="Fichiers, recherche web, options" onClick={() => setMenu(menu ? null : 'main')} aria-expanded={!!menu}>
              <Plus className="h-4 w-4" />
            </button>
            {menu && (
              <div className="absolute bottom-10 left-0 z-20 w-64 rounded-xl border border-ink-200 bg-white p-1 text-[13px] shadow-lg dark:border-ink-700 dark:bg-ink-900">
                {menu === 'main' ? (
                  <>
                    <MenuItem
                      icon={Paperclip}
                      label="Ajouter des fichiers ou photos"
                      onClick={() => {
                        setMenu(null);
                        fileInput.current?.click();
                      }}
                    />
                    <MenuItem
                      icon={BookOpenCheck}
                      label="Skills"
                      hint={skill ? skill.ref.name : skills === null ? 'Serveur InexIA injoignable' : skills?.length ? `${skills.length} méthode${skills.length > 1 ? 's' : ''} prête${skills.length > 1 ? 's' : ''} à l'emploi` : 'Méthodes prêtes à l\'emploi'}
                      chevron
                      onClick={() => setMenu('skills')}
                    />
                    <MenuItem icon={Globe} label="Recherche web" hint={webFixed ? `${live.webSearch ? 'Activée' : 'Désactivée'} par le Skill` : undefined} checked={live.webSearch} onClick={webFixed ? undefined : () => toggle('webSearch')} />
                    <MenuItem icon={Zap} label="Créer directement" hint="Diapositives créées sans attendre la validation du plan" checked={settings.directBuild} onClick={() => toggle('directBuild')} />
                    <MenuItem
                      icon={Wand2}
                      label="Appliquer automatiquement"
                      hint="Plan et mises en forme, sans demander l'accord"
                      checked={settings.autoApply}
                      onClick={() => {
                        setMenu(null);
                        if (settings.autoApply) toggle('autoApply');
                        else requestAutoApply();
                      }}
                    />
                    <MenuItem
                      icon={Plug}
                      label="Connecteurs"
                      hint={connectors === null ? 'Serveur InexIA injoignable' : !connectors?.length ? 'Aucun connecteur proposé' : activeConnectors.length ? `${activeConnectors.map((c) => c.name).join(', ')} : utilisé${activeConnectors.length > 1 ? 's' : ''}` : `${connectors.length} disponible${connectors.length > 1 ? 's' : ''}`}
                      chevron
                      onClick={() => setMenu('connectors')}
                    />
                  </>
                ) : (
                  <>
                    <button className="mb-1 flex w-full items-center gap-1 rounded-lg px-2 py-1 text-[11px] text-ink-500 hover:bg-ink-100 dark:hover:bg-ink-800" onClick={() => setMenu('main')}>
                      ‹ Retour
                    </button>
                    {menu === 'connectors' ? (
                      <ConnectorsMenu />
                    ) : (
                      <>
                        <input className="field mb-1 py-1 text-[12.5px]" placeholder="Rechercher un Skill" aria-label="Rechercher un Skill" value={skillQuery} onChange={(e) => setSkillQuery(e.target.value)} autoFocus />
                        <div className="max-h-64 overflow-y-auto">
                          <SkillList {...menuSearch} onPick={choose} />
                        </div>
                      </>
                    )}
                  </>
                )}
              </div>
            )}
          </div>
          <input
            ref={fileInput}
            type="file"
            multiple
            accept={ACCEPT}
            className="hidden"
            onChange={(e) => {
              if (e.target.files) addFiles(e.target.files);
              e.target.value = '';
            }}
          />
          {activeConnectors.map((c) => (
            <button
              key={c.id}
              className="inline-flex max-w-[8rem] items-center gap-1 rounded-full bg-emerald-50 px-2 py-0.5 text-[11px] text-emerald-700 hover:bg-emerald-100 dark:bg-emerald-500/10 dark:text-emerald-300"
              onClick={() => setMenu('connectors')}
              title={`${c.name} : l'IA peut consulter vos données (cliquer pour régler)`}
            >
              <Plug className="h-3 w-3 shrink-0" /> <span className="truncate">{c.name}</span>
            </button>
          ))}
          {live.webSearch && (
            <button className="inline-flex items-center gap-1 rounded-full bg-sky-50 px-2 py-0.5 text-[11px] text-sky-700 hover:bg-sky-100 dark:bg-sky-500/10 dark:text-sky-300" onClick={() => (webFixed ? setMenu('main') : toggle('webSearch'))} title={webFixed ? 'Recherche web activée par le Skill' : 'Recherche web activée (cliquer pour désactiver)'}>
              <Globe className="h-3 w-3" /> Web
            </button>
          )}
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
          <ModelPicker />
          {busy ? (
            <button onClick={stop} className="inline-flex h-8 w-8 shrink-0 items-center justify-center rounded-full bg-ink-900 text-white dark:bg-ink-100 dark:text-ink-900" title="Arrêter">
              <Square className="h-3 w-3 fill-current" />
            </button>
          ) : (
            <button
              onClick={submit}
              disabled={!canSend}
              className="inline-flex h-8 w-8 shrink-0 items-center justify-center rounded-full bg-brand-500 text-white transition-colors hover:bg-brand-600 disabled:bg-ink-200 disabled:text-ink-400 dark:disabled:bg-ink-800 dark:disabled:text-ink-600"
              title={reading ? 'Lecture des fichiers en cours' : 'Envoyer (Entrée)'}
            >
              <ArrowUp className="h-4 w-4" />
            </button>
          )}
        </div>
      </div>
      {modelBlocker && <p className="mt-1.5 rounded-lg bg-red-50 px-2.5 py-1.5 text-[11px] text-red-700 dark:bg-red-500/10 dark:text-red-300">{modelBlocker}</p>}
      <UsageLine />
    </div>
  );
}

function MenuItem({
  icon: Icon,
  label,
  hint,
  checked,
  chevron,
  onClick,
}: {
  icon: typeof Plus;
  label: string;
  hint?: string;
  checked?: boolean;
  chevron?: boolean;
  onClick?: () => void;
}) {
  return (
    <button className="flex w-full items-center gap-2.5 rounded-lg px-2 py-1.5 text-left text-ink-800 hover:bg-ink-100 disabled:opacity-60 dark:text-ink-100 dark:hover:bg-ink-800" onClick={onClick} disabled={!onClick}>
      <Icon className="h-4 w-4 shrink-0 text-ink-500" />
      <span className="min-w-0 flex-1">
        <span className="block truncate">{label}</span>
        {hint && <span className="block truncate text-[10.5px] text-ink-400">{hint}</span>}
      </span>
      {checked && <Check className="h-4 w-4 shrink-0 text-sky-600" />}
      {chevron && <ChevronRight className="h-4 w-4 shrink-0 text-ink-400" />}
    </button>
  );
}
