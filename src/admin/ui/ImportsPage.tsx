import { useEffect, useState } from 'react';
import { AdminLibrary, getLibrary } from '../api';
import { ImportVisuals } from '../../ui/views/AdminImport';
import { Loading, Page } from './kit';
import { useAdmin } from './hooks';

/** Ajout de visuels à la bibliothèque depuis un PPTX (analyse par l'IA, construction par le code). */
export default function ImportsPage() {
  const { notify, fail } = useAdmin();
  const [lib, setLib] = useState<AdminLibrary | null>(null);
  useEffect(() => {
    getLibrary()
      .then(setLib)
      .catch((e) => notify(fail(e), 'error'));
  }, [fail, notify]);
  return (
    <Page
      title="Imports PPTX"
      description="Importez un PPTX de la trame, choisissez une diapositive : l'IA propose le modèle et le rôle de chaque zone de texte, vous corrigez, puis le visuel est construit par le code (formes d'origine, textes remplacés par des champs)."
    >
      {lib ? (
        <ImportVisuals
          lib={lib}
          onLibrary={(l) => {
            setLib(l);
            notify('Bibliothèque mise à jour.');
          }}
          fail={fail}
        />
      ) : (
        <Loading />
      )}
    </Page>
  );
}
