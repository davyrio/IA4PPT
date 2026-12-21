import { readOpenDocument } from './file';
import { readPackage } from '../template/ooxml';

export type TemplateSummary =
  | { status: 'loading' }
  | { status: 'unavailable'; reason: string }
  | { status: 'error'; error: string }
  | {
      status: 'ready';
      themeName: string;
      layoutCount: number;
      masterCount: number;
      headingFont: string;
      bodyFont: string;
      ms: number;
    };

/** Lecture rapide du masque du document ouvert (version minimale, enrichie à l'étape 2). */
export async function readTemplateSummary(): Promise<TemplateSummary> {
  if (typeof Office === 'undefined' || Office.context?.host !== Office.HostType.PowerPoint) {
    return { status: 'unavailable', reason: 'Hors de PowerPoint' };
  }
  const t = performance.now();
  try {
    const { bytes } = await readOpenDocument();
    const pkg = await readPackage(bytes);
    const theme = pkg.masters[0]?.theme;
    return {
      status: 'ready',
      themeName: theme?.name || 'sans nom',
      layoutCount: pkg.masters.reduce((n, m) => n + m.layouts.length, 0),
      masterCount: pkg.masters.length,
      headingFont: theme?.headingFont ?? '',
      bodyFont: theme?.bodyFont ?? '',
      ms: Math.round(performance.now() - t),
    };
  } catch (e) {
    return { status: 'error', error: e instanceof Error ? e.message : String(e) };
  }
}
