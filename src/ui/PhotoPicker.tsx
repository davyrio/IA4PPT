import { FormEvent, useEffect, useState } from 'react';
import { Loader2, Search } from 'lucide-react';
import { orientationOf, Photo, searchPhotos } from '../images/search';
import { PlacedPhoto } from '../images/insert';
import { useStore } from '../state/store';

/** Choix d'une autre photo pour une zone d'image : recherche modifiable, vignettes, crédits. */
export default function PhotoPicker({ target, onPick }: { target: PlacedPhoto; onPick: (p: Photo) => Promise<void> }) {
  const { settings } = useStore();
  const [query, setQuery] = useState(target.query);
  const [page, setPage] = useState(1);
  const [results, setResults] = useState<Photo[]>([]);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState('');
  const [placing, setPlacing] = useState<string | null>(null);

  const run = async (q: string, p: number) => {
    setLoading(true);
    setError('');
    try {
      setResults(await searchPhotos(q, settings, { perPage: 6, page: p, orientation: orientationOf(target.ratio, 1) }));
      setPage(p);
    } catch (e) {
      setError(e instanceof Error ? e.message : String(e));
    } finally {
      setLoading(false);
    }
  };
  useEffect(() => {
    run(target.query, 1);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [target.slideId, target.zone]);

  const submit = (e: FormEvent) => {
    e.preventDefault();
    if (query.trim()) run(query.trim(), 1);
  };
  const pick = async (p: Photo) => {
    setPlacing(p.source + p.id);
    setError('');
    try {
      await onPick(p);
    } catch (e) {
      setError(e instanceof Error ? e.message : String(e));
    } finally {
      setPlacing(null);
    }
  };

  return (
    <div className="mt-2 space-y-2 rounded-lg border border-ink-100 p-2 dark:border-ink-800">
      <form onSubmit={submit} className="flex gap-1.5">
        <input className="field h-7 py-0 text-xs" value={query} onChange={(e) => setQuery(e.target.value)} aria-label="Recherche d'images (en anglais de préférence)" placeholder="Mots-clés en anglais" />
        <button className="btn-secondary h-7 shrink-0 px-2" title="Rechercher" disabled={loading}>
          {loading ? <Loader2 className="h-3.5 w-3.5 animate-spin" /> : <Search className="h-3.5 w-3.5" />}
        </button>
      </form>
      {error && <p className="text-[11px] text-danger-600">{error}</p>}
      <div className="grid grid-cols-3 gap-1.5">
        {results.map((p) => {
          const key = p.source + p.id;
          const current = target.photo && target.photo.source + target.photo.id === key;
          return (
            <button
              key={key}
              onClick={() => pick(p)}
              disabled={!!placing}
              title={`${p.alt}\nPhoto : ${p.author} sur ${p.source === 'unsplash' ? 'Unsplash' : 'Pexels'}`}
              className={`relative aspect-[4/3] overflow-hidden rounded-md bg-ink-100 ring-offset-1 hover:ring-2 hover:ring-brand-500 disabled:opacity-60 dark:bg-ink-800 ${current ? 'ring-2 ring-brand-500' : ''}`}
            >
              <img src={p.thumb} alt={p.alt} className="h-full w-full object-cover" loading="lazy" />
              {placing === key && (
                <span className="absolute inset-0 flex items-center justify-center bg-black/40">
                  <Loader2 className="h-4 w-4 animate-spin text-white" />
                </span>
              )}
            </button>
          );
        })}
      </div>
      <div className="flex items-center justify-between text-[10.5px] text-ink-400">
        <span>Photos Unsplash et Pexels, libres de droits</span>
        {results.length > 0 && (
          <button className="hover:text-ink-700 hover:underline" disabled={loading} onClick={() => run(query.trim() || target.query, page + 1)}>
            Autres photos
          </button>
        )}
      </div>
    </div>
  );
}
