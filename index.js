const { chromium } = require('playwright');
const XLSX = require('xlsx');

// ── Lecture Excel ────────────────────────────────────────────────────────────
const workbook = XLSX.readFile('users.xlsx');
const sheet    = workbook.Sheets[workbook.SheetNames[0]];
const users    = XLSX.utils.sheet_to_json(sheet).map(row => ({
  matricule : String(row['matricule']     ?? '').trim(),
  prenom    : String(row['PRENOMS ']      ?? '').trim(),
  nom       : String(row['NOMS']          ?? '').trim(),
  telephone : String(row['NUMEROS']       ?? '').trim(),
  email     : String(row['Adresse Email'] ?? '').trim(),
}));

console.log(`📋 ${users.length} utilisateurs chargés depuis users.xlsx`);

// ── Fermer tout overlay Angular ───────────────────────────────────────────────
async function fermerOverlay(page) {
  try {
    await page.keyboard.press('Escape');
    await page.waitForTimeout(500);
    const backdrop = page.locator('.cdk-overlay-backdrop');
    if (await backdrop.isVisible({ timeout: 500 }).catch(() => false)) {
      await backdrop.click({ force: true });
      await page.waitForTimeout(500);
    }
  } catch (_) {}
}

// ── Sélection nz-select EXACTE ────────────────────────────────────────────────
async function selectOption(page, triggerId, texteExact) {
  // S'assurer qu'aucun overlay ne traîne
  const autreDropdown = page.locator('.ant-select-dropdown:not(.ant-select-dropdown-hidden)');
  if (await autreDropdown.isVisible({ timeout: 300 }).catch(() => false)) {
    await page.keyboard.press('Escape');
    await page.waitForTimeout(400);
  }

  await page.click(`#${triggerId}`);
  await page.waitForSelector(
    '.ant-select-dropdown:not(.ant-select-dropdown-hidden)',
    { timeout: 6000 }
  );
  await page.waitForTimeout(400);

  // Regex ^ $ pour correspondance exacte
  const option = page.locator(
    '.ant-select-dropdown:not(.ant-select-dropdown-hidden) .ant-select-item-option'
  ).filter({ hasText: new RegExp(`^\\s*${texteExact}\\s*$`) }).first();

  await option.waitFor({ state: 'visible', timeout: 5000 });
  await option.click();
  await page.waitForTimeout(500);
}

// ── Programme principal ──────────────────────────────────────────────────────
(async () => {
  const browser = await chromium.launch({
    headless: false,
    args: ['--start-maximized']
  });

  const context = await browser.newContext({ viewport: null });
  const page    = await context.newPage();

  // ── Login manuel ─────────────────────────────────────────────────────────
  await page.goto('https://boseter.diotali.com/login', { waitUntil: 'networkidle' });

  console.log('');
  console.log('🔐 ================================================');
  console.log('   1. Connecte-toi avec ton identifiant + OTP');
  console.log('      dans le navigateur qui vient de s\'ouvrir.');
  console.log('   2. Attends d\'être bien sur la page Utilisateurs.');
  console.log('   3. Reviens ici et appuie sur ENTRÉE.');
  console.log('🔐 ================================================');
  console.log('');

  await new Promise(res => process.stdin.once('data', res));

  // Vérifier connexion
  if (page.url().includes('/login') || page.url().includes('/auth')) {
    console.log('❌ Pas encore connecté. Relance et connecte-toi avant d\'appuyer sur ENTRÉE.');
    await browser.close();
    process.exit(1);
  }

  // Naviguer vers la page utilisateurs
  if (!page.url().includes('/bo/users')) {
    await page.goto('https://boseter.diotali.com/bo/users', { waitUntil: 'networkidle', timeout: 15000 });
    await page.waitForTimeout(2000);
  }

  // Attendre le bouton exact "Ajouter un utilisateur"
  await page.waitForSelector('button:has-text("Ajouter un utilisateur")', { timeout: 15000 });
  console.log('✅ Connecté ! Démarrage de l\'import...\n');

  // ── Import ───────────────────────────────────────────────────────────────
  let success = 0;
  let errors  = 0;

  for (const user of users) {
    if (!user.prenom && !user.nom) {
      console.warn(`⚠️  Ligne ignorée (vide) :`, user);
      continue;
    }

    console.log(`👤 Traitement : ${user.prenom} ${user.nom}`);

    try {
      // Revenir sur la page users si besoin
      if (!page.url().includes('/bo/users')) {
        await page.goto('https://boseter.diotali.com/bo/users', { waitUntil: 'networkidle' });
        await page.waitForSelector('button:has-text("Ajouter un utilisateur")', { timeout: 10000 });
        await page.waitForTimeout(1000);
      }

      // Fermer tout overlay résiduel
      await fermerOverlay(page);
      await page.waitForTimeout(500);

      // ── Cliquer sur "Ajouter un utilisateur" (texte exact) ───────────────
      const btnAjouter = page.locator('button', { hasText: /^[\s\+]*Ajouter un utilisateur[\s]*$/ }).first();
      await btnAjouter.waitFor({ state: 'visible', timeout: 5000 });
      await btnAjouter.click();

      // Attendre que le popup soit STABLE (le champ typeUoId visible et stable)
      await page.waitForSelector('#typeUoId', { state: 'visible', timeout: 8000 });
      await page.waitForTimeout(800); // laisser Angular finir d'initialiser le formulaire

      // Vérifier que le popup est toujours ouvert (il ne doit pas se refermer)
      const popupOuvert = await page.locator('#typeUoId').isVisible({ timeout: 1000 }).catch(() => false);
      if (!popupOuvert) {
        throw new Error('Le popup s\'est refermé avant remplissage');
      }

      // ── Sélections ───────────────────────────────────────────────────────
      await selectOption(page, 'typeUoId',     'Caisse');
      await selectOption(page, 'uoId',         'DAKAR');
      await selectOption(page, 'functionCode', 'Vente');

      // ── Champs texte ─────────────────────────────────────────────────────
      await page.fill('#matricule',   user.matricule);
      await page.fill('#firstname',   user.prenom);
      await page.fill('#lastname',    user.nom);
      await page.fill('#email',       user.email);
      await page.fill('#phoneNumber', user.telephone);
      await page.fill('#address',     'DAKAR');

      // ── Soumettre ────────────────────────────────────────────────────────
      // Cibler le bouton "Créer l'utilisateur" DANS le popup uniquement
      const btnCreer = page.locator('.ant-modal-footer button, nz-modal-container button')
        .filter({ hasText: /Créer/ })
        .last();

      // Fallback si pas dans modal-footer
      const btnCreerFallback = page.locator('button').filter({ hasText: /Créer l.utilisateur/ }).last();

      if (await btnCreer.isVisible({ timeout: 1000 }).catch(() => false)) {
        await btnCreer.click();
      } else {
        await btnCreerFallback.click();
      }

      // Attendre fermeture popup
      await page.waitForSelector('#typeUoId', { state: 'hidden', timeout: 10000 });

      console.log(`   ✅ Créé : ${user.prenom} ${user.nom}`);
      success++;
      await page.waitForTimeout(1500);

    } catch (err) {
      console.error(`   ❌ Erreur : ${err.message.split('\n')[0]}`);
      errors++;

      // Fermer le popup proprement
      await fermerOverlay(page);
      try {
        const btnAnnuler = page.locator('button').filter({ hasText: /Annuler/ });
        if (await btnAnnuler.isVisible({ timeout: 1000 }).catch(() => false)) {
          await btnAnnuler.click();
        }
      } catch (_) {}
      await page.waitForTimeout(2000);
    }
  }

  console.log(`\n════════════════════════════════`);
  console.log(`✅ Succès  : ${success}`);
  console.log(`❌ Erreurs : ${errors}`);
  console.log(`════════════════════════════════`);
  console.log('🏁 Import terminé');

  await browser.close();
})();