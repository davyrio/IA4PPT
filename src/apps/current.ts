import { appOfPath, APPS } from './app';

/** Application de ce volet, lue une fois dans son adresse. */
export const currentApp = appOfPath(typeof location === 'undefined' ? '/' : location.pathname);
export const appName = APPS[currentApp].name;
