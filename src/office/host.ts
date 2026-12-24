/** Vrai dans une application Office. L'administration ne s'ouvre que dans un navigateur. */
export const inOffice = () => typeof Office !== 'undefined' && !!Office.context?.host;
