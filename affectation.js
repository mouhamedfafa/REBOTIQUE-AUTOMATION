const { chromium } = require('playwright');
const XLSX = require('xlsx');

// ── Lecture Excel ────────────────────────────────────────────────────────────
const workbook = XLSX.readFile('encadrants.xlsx');
const sheet    = workbook.Sheets[workbook.SheetNames[0]];
const rows     = XLSX.utils.sheet_to_json(sheet).map(row => ({
  matricule : String(row['ID BILLETTIQUE'] ?? '').trim(),
  nom       : String(row['PRENOMS ET NOM'] ?? '').trim(),
}));

console.log(`📋 ${rows.length} lignes chargées`);

// ── Attendre connexion automatique ───────────────────────────────────────────
async function attendreConnexion(page, timeoutMs = 180000) {
  console.log('\n🔐 Connecte-toi dans le navigateur (identifiant + OTP).');
  console.log('   Le script détecte automatiquement quand tu es connecté.\n');
  const debut = Date.now();
  while (Date.now() - debut < timeoutMs) {
    const url = page.url();
    if (!url.includes('/login') && !url.includes('/auth') && !url.includes('/otp')) {
      console.log(`\n✅ Connexion détectée ! URL : ${url}`);
      await page.waitForLoadState('networkidle', { timeout: 15000 }).catch(() => {});
      await page.waitForTimeout(2000);
      return true;
    }
    process.stdout.write(`\r⏳ Attente connexion... ${Math.round((Date.now() - debut) / 1000)}s`);
    await page.waitForTimeout(1000);
  }
  return false;
}

// ── Fermer proprement tout modal ouvert ──────────────────────────────────────
async function fermerToutModal(page) {
  try {
    const btnAnnuler = page.locator('.ant-modal-footer button:has-text("Annuler")').first();
    if (await btnAnnuler.isVisible({ timeout: 500 }).catch(() => false)) {
      await btnAnnuler.click(); await page.waitForTimeout(500); return;
    }
    const closeBtn = page.locator('.ant-modal-close').first();
    if (await closeBtn.isVisible({ timeout: 500 }).catch(() => false)) {
      await closeBtn.click(); await page.waitForTimeout(500); return;
    }
    await page.keyboard.press('Escape');
    await page.waitForTimeout(500);
  } catch (_) {}
}

// ── Programme principal ──────────────────────────────────────────────────────
(async () => {
  const browser = await chromium.launch({ headless: false, args: ['--start-maximized'] });
  const context = await browser.newContext({ viewport: null });
  const page    = await context.newPage();

  browser.on('disconnected', () => { console.log('\n⚠️  Navigateur fermé.'); process.exit(0); });

  await page.goto('https://boseter.diotali.com/login', { waitUntil: 'domcontentloaded', timeout: 30000 });

  if (!await attendreConnexion(page)) {
    console.log('\n❌ Timeout connexion.'); await browser.close(); process.exit(1);
  }

  await page.goto('https://boseter.diotali.com/bo/users', { waitUntil: 'networkidle', timeout: 20000 });
  await page.waitForTimeout(2000);

  if (page.url().includes('/login')) {
    console.log('❌ Redirigé vers login.'); await browser.close(); process.exit(1);
  }

  await page.waitForSelector('button:has-text("Ajouter un utilisateur")', { timeout: 15000 });
  console.log('✅ Page prête. Démarrage...\n');

  let success = 0, dejaFait = 0, errors = 0;
  const erreurs = [];

  for (const user of rows) {
    if (!user.matricule) {
      console.warn(`⚠️  Ligne ignorée (pas de matricule) :`, user); continue;
    }

    console.log(`\n👤 [${user.matricule}] ${user.nom}`);

    try {
      if (!page.url().includes('/bo/users')) {
        await page.goto('https://boseter.diotali.com/bo/users', { waitUntil: 'networkidle' });
        await page.waitForTimeout(2000);
      }

      // S'assurer qu'aucun modal n'est ouvert
      await fermerToutModal(page);
      await page.waitForTimeout(300);

      // Reset filtre
      const btnReset = page.locator('button.ant-btn-circle').first();
      if (await btnReset.isVisible({ timeout: 800 }).catch(() => false)) {
        await btnReset.click(); await page.waitForTimeout(800);
      }

      // Recherche par matricule
      const champMatricule = page.locator('input[placeholder="Matricule"]').first();
      await champMatricule.waitFor({ state: 'visible', timeout: 8000 });
      await champMatricule.click({ clickCount: 3 });
      await champMatricule.fill(user.matricule);
      await page.waitForTimeout(300);
      await page.locator('button:has-text("Rechercher")').first().click();
      await page.waitForTimeout(2500);

      // Vérifier qu'on a un résultat
      const lignes = page.locator('nz-table tbody tr, table tbody tr').filter({
        hasNot: page.locator('.ant-table-placeholder, .ant-empty')
      });
      if (await lignes.count() === 0) throw new Error(`Matricule ${user.matricule} non trouvé`);

      const premiereLigne = lignes.first();

      // Cliquer sur le bouton Affectations (icône apartment, title="Affectations")
      const btnAffectation = premiereLigne.locator('button[nztooltiptitle="Affectations"]').first();
      const btnApartment   = premiereLigne.locator('button:has(.anticon-apartment)').first();

      const btn = await btnAffectation.isVisible({ timeout: 1000 }).catch(() => false)
        ? btnAffectation : btnApartment;

      await btn.scrollIntoViewIfNeeded();
      await btn.click();
      await page.waitForTimeout(1500);

      // Vérifier que le modal / la page d'affectation est ouverte
      await page.waitForSelector('.ant-modal-content, [class*="affectation"]', { state: 'visible', timeout: 8000 });

      // Chercher le bouton "Ajouter une affectation"
      const btnAjouter = page.locator('button:has-text("Ajouter une affectation")').first();
      const btnVisible = await btnAjouter.isVisible({ timeout: 3000 }).catch(() => false);

      if (!btnVisible) {
        // Le bouton n'apparaît pas → affectation déjà faite
        console.log(`   ℹ️  Affectation déjà effectuée — ignoré`);
        dejaFait++;
        await fermerToutModal(page);
        await page.waitForTimeout(500);
        continue;
      }

      // Cliquer sur "Ajouter une affectation"
      await btnAjouter.click();
      console.log(`   ✅ Affectation ajoutée !`);
      success++;

      // Attendre fermeture éventuelle d'un modal de confirmation
      await page.waitForTimeout(1500);
      const modalConfirm = page.locator('.ant-modal-confirm, .ant-modal-content');
      if (await modalConfirm.isVisible({ timeout: 2000 }).catch(() => false)) {
        const btnOK = page.locator('button:has-text("OK"), .ant-modal-content button.ant-btn-primary').first();
        if (await btnOK.isVisible({ timeout: 2000 }).catch(() => false)) {
          await btnOK.click();
          await page.waitForTimeout(1000);
        }
      }

      await fermerToutModal(page);
      await page.waitForTimeout(800);

    } catch (err) {
      const msg = err.message.split('\n')[0];
      console.error(`   ❌ ${msg}`);
      errors++;
      erreurs.push({ matricule: user.matricule, nom: user.nom, erreur: msg });
      await fermerToutModal(page).catch(() => {});
      await page.waitForTimeout(2000);
    }
  }

  // ── Résumé ──────────────────────────────────────────────────────────────────
  console.log(`\n${'═'.repeat(40)}`);
  console.log(`✅ Affectations ajoutées : ${success}`);
  console.log(`ℹ️  Déjà effectuées      : ${dejaFait}`);
  console.log(`❌ Erreurs               : ${errors}`);
  console.log(`   Total traité          : ${success + dejaFait + errors} / ${rows.length}`);
  console.log(`${'═'.repeat(40)}`);

  if (erreurs.length > 0) {
    erreurs.forEach(e => console.log(`   [${e.matricule}] ${e.nom} → ${e.erreur}`));
    const wbErr = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wbErr, XLSX.utils.json_to_sheet(erreurs), 'Erreurs');
    XLSX.writeFile(wbErr, 'erreurs_affectations.xlsx');
    console.log('💾 Exporté dans erreurs_affectations.xlsx');
  }

  console.log('\n🏁 Terminé.');
  await browser.close();
})();
