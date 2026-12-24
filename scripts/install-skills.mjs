/**
 * Importe et publie les Skills Outlook fournis (skills/outlook) dans les données du serveur :
 *   npm run skills:outlook
 * Un Skill déjà présent (même uid) n'est pas touché : vos modifications restent. INEXIA_DATA désigne un autre dossier.
 */
import fs from 'node:fs';
import { allSkills, publishSkill } from '../server/skills.ts';
import { readPackage, runImport } from '../server/transfer.ts';

const here = new Set(allSkills().map((s) => s.uid));
for (const f of fs.readdirSync('skills/outlook')) {
  const p = JSON.parse(fs.readFileSync(`skills/outlook/${f}`, 'utf8'));
  if (here.has(readPackage(p).uid)) {
    console.log(`déjà présent : ${p.skill.name}`);
    continue;
  }
  const s = runImport(p, {}, 'installation');
  publishSkill(s.id, true);
  console.log(`publié : ${s.name} (${s.id})`);
}
