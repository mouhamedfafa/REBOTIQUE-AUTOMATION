const { chromium } = require('playwright');
const XLSX = require('xlsx');

// ── Lecture Excel ────────────────────────────────────────────────────────────
const workbook = XLSX.readFile('encadrants.xlsx');
const sheet    = workbook.Sheets[workbook.SheetNames[0]];
const rows     = XLSX.utils.sheet_to_json(sheet).map(row => ({
  matricule : String(row['ID BILLETTIQUE'] ?? '').trim(),
  encadrant : String(row['ENCADRANTS']     ?? '').trim(),
  nom       : String(row['PRENOMS ET NOM'] ?? '').trim(),
}));

console.log(`📋 ${rows.length} lignes chargées`);

const normalise = s => s
  .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
  .toLowerCase().replace(/\s+/g, ' ').trim();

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
    // 1. Bouton Annuler si dispo
    const btnAnnuler = page.locator('.ant-modal-footer button:has-text("Annuler")').first();
    if (await btnAnnuler.isVisible({ timeout: 500 }).catch(() => false)) {
      await btnAnnuler.click(); await page.waitForTimeout(500); return;
    }
    // 2. Bouton X de fermeture
    const closeBtn = page.locator('.ant-modal-close').first();
    if (await closeBtn.isVisible({ timeout: 500 }).catch(() => false)) {
      await closeBtn.click(); await page.waitForTimeout(500); return;
    }
    // 3. Escape
    await page.keyboard.press('Escape');
    await page.waitForTimeout(500);
  } catch (_) {}
}

// ── Sélectionner encadrant — scroll complet de la liste virtuelle ─────────────
async function selectionnerEncadrant(page, nomEncadrant) {
  const cible    = normalise(nomEncadrant);
  const deuxMots = cible.split(' ').slice(0, 2).join(' ');

  // 1. Ouvrir le select
  const selectZone = page.locator('.ant-modal-content .ant-select-selector').first();
  await selectZone.waitFor({ state: 'visible', timeout: 6000 });
  await selectZone.click();
  await page.waitForTimeout(700);

  // 2. Attendre le dropdown
  const dropdown = page.locator('.ant-select-dropdown:not(.ant-select-dropdown-hidden)');
  await dropdown.waitFor({ state: 'visible', timeout: 6000 });
  await page.waitForTimeout(500);

  // 3. Lire toutes les options en scrollant la liste virtuelle
  //    On scrolle par petits pas et on collecte tous les textes rencontrés
  const texteVersElement = new Map(); // texte normalisé → index dans le DOM

  // Remonter en haut d'abord
  await page.evaluate(() => {
    const h = document.querySelector('.cdk-virtual-scrollable') || document.querySelector('.rc-virtual-list-holder');
    if (h) h.scrollTop = 0;
  });
  await page.waitForTimeout(300);

  let scrollPos   = 0;
  const STEP      = 200;
  const MAX_SCROLL = 8000;

  while (scrollPos <= MAX_SCROLL) {
    // Lire les options actuellement visibles dans le DOM
    const opts = dropdown.locator('nz-option-item, .ant-select-item-option');
    const count = await opts.count();

    for (let i = 0; i < count; i++) {
      const txt = await opts.nth(i).innerText().catch(() => '');
      const key = normalise(txt);
      if (key && !texteVersElement.has(key)) {
        texteVersElement.set(key, txt.trim());
      }
    }

    // Vérifier si on a trouvé notre cible
    if (texteVersElement.has(cible)) break;
    // Vérifier correspondance partielle
    const partiel = [...texteVersElement.keys()].find(k => k.includes(deuxMots));
    if (partiel) break;

    // Scroller
    const avant = scrollPos;
    scrollPos = await page.evaluate((step) => {
      const h = document.querySelector('.cdk-virtual-scrollable') || document.querySelector('.rc-virtual-list-holder');
      if (!h) return -1;
      h.scrollTop += step;
      return h.scrollTop;
    }, STEP);

    // Sélecteur introuvable ou fin de liste
    if (scrollPos < 0 || scrollPos <= avant) break;

    await page.waitForTimeout(150);
  }

  console.log(`   📋 ${texteVersElement.size} option(s) scannée(s)`);

  // 4. Trouver la meilleure correspondance
  let txtCible = null;

  // Exacte
  if (texteVersElement.has(cible)) {
    txtCible = texteVersElement.get(cible);
  }

  // Partielle 2 mots
  if (!txtCible) {
    for (const [k, v] of texteVersElement) {
      if (k.includes(deuxMots)) { txtCible = v; break; }
    }
  }

  if (!txtCible) {
    const liste = [...texteVersElement.values()].join(' | ');
    throw new Error(`"${nomEncadrant}" introuvable. Options : ${liste}`);
  }

  // 5. Scroller pour rendre l'option visible puis cliquer
  // Remonter en haut et rescroller jusqu'à trouver le texte exact dans le DOM
  await page.evaluate(() => {
    const h = document.querySelector('.cdk-virtual-scrollable') || document.querySelector('.rc-virtual-list-holder');
    if (h) h.scrollTop = 0;
  });
  await page.waitForTimeout(300);

  let trouve = false;
  scrollPos  = 0;

  while (!trouve && scrollPos <= MAX_SCROLL) {
    const opts  = dropdown.locator('nz-option-item, .ant-select-item-option');
    const count = await opts.count();

    for (let i = 0; i < count; i++) {
      const txt = (await opts.nth(i).innerText().catch(() => '')).trim();
      if (normalise(txt) === normalise(txtCible)) {
        await opts.nth(i).click();
        console.log(`   ✔️  Cliqué : "${txt}"`);
        trouve = true;
        break;
      }
    }

    if (!trouve) {
      const avant = scrollPos;
      scrollPos = await page.evaluate((step) => {
        const h = document.querySelector('.cdk-virtual-scrollable') || document.querySelector('.rc-virtual-list-holder');
        if (!h) return -1;
        h.scrollTop += step;
        return h.scrollTop;
      }, STEP);
      if (scrollPos < 0 || scrollPos <= avant) break;
      await page.waitForTimeout(150);
    }
  }

  if (!trouve) throw new Error(`Impossible de cliquer sur "${txtCible}"`);

  // 6. Fermer le dropdown en cliquant sur le titre du modal
  await page.locator('.ant-modal-header').click({ force: true }).catch(() => {});
  await page.waitForTimeout(400);
}

// ── Cliquer le bouton "Configurer encadrant" dans le modal ───────────────────
async function confirmerModal(page) {
  // D'après l'HTML fourni : class="ant-btn submit-btn ant-btn-primary"
  const selecteurs = [
    '.ant-modal-content button.submit-btn',
    '.ant-modal-content button.ant-btn-primary',
    'button:has-text("Configurer encadrant")',
    '.ant-modal-footer button:last-child',
  ];
  for (const sel of selecteurs) {
    const btn = page.locator(sel).last();
    if (await btn.isVisible({ timeout: 2000 }).catch(() => false)) {
      const txt = (await btn.innerText().catch(() => '')).trim();
      console.log(`   🎯 Clic confirmation : "${txt}"`);
      await btn.click();
      return;
    }
  }
  throw new Error('Bouton de confirmation introuvable');
}

// ── Cliquer OK sur le modal de succès ────────────────────────────────────────
async function clicOkSucces(page) {
  // Attendre qu'un nouveau modal apparaisse (le modal de succès)
  await page.waitForTimeout(1000);

  const modal = page.locator('.ant-modal-content');
  if (!await modal.isVisible({ timeout: 4000 }).catch(() => false)) return;

  const texte = (await modal.innerText().catch(() => '')).toUpperCase();
  if (!texte.includes('SUCCÈS') && !texte.includes('SUCCES') && !texte.includes('CONFIGURÉ')) return;

  console.log(`   🎉 Modal succès détecté → clic OK`);

  // D'après l'HTML : le bouton OK est un bouton primary standard
  const selecteurs = [
    'button:has-text("OK")',
    '.ant-modal-content button.ant-btn-primary',
    '.ant-modal-footer button.ant-btn-primary',
  ];

  for (const sel of selecteurs) {
    const btn = page.locator(sel).first();
    if (await btn.isVisible({ timeout: 2000 }).catch(() => false)) {
      await btn.click();
      console.log(`   ✔️  OK cliqué`);
      break;
    }
  }

  // Attendre fermeture
  await page.waitForSelector('.ant-modal-content', { state: 'hidden', timeout: 6000 }).catch(() => {});
  await page.waitForTimeout(500);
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

  let success = 0, errors = 0;
  const erreurs = [];

  for (const user of rows) {
    if (!user.matricule || !user.encadrant) {
      console.warn(`⚠️  Ligne ignorée :`, user); continue;
    }

    console.log(`\n👤 [${user.matricule}] ${user.nom}`);
    console.log(`   → Encadrant : "${user.encadrant}"`);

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

      const lignes = page.locator('nz-table tbody tr, table tbody tr').filter({
        hasNot: page.locator('.ant-table-placeholder, .ant-empty')
      });
      if (await lignes.count() === 0) throw new Error(`Matricule ${user.matricule} non trouvé`);

      const premiereLigne = lignes.first();

      // Clic bouton ⚙️
      const btnSetting  = premiereLigne.locator('button:has(.anticon-setting)').first();
      const tousLesBtns = premiereLigne.locator('button');
      const btnEncadrant = await btnSetting.isVisible({ timeout: 1000 }).catch(() => false)
        ? btnSetting : tousLesBtns.last();

      await btnEncadrant.scrollIntoViewIfNeeded();
      await btnEncadrant.click();
      await page.waitForTimeout(1000);

      // Vérifier modal "Configurer encadrant"
      await page.waitForSelector('.ant-modal-content', { state: 'visible', timeout: 8000 });
      const titre = (await page.locator('.ant-modal-title').innerText().catch(() => '')).trim();
      console.log(`   📦 Modal : "${titre}"`);
      if (!titre.toLowerCase().includes('encadrant')) {
        await fermerToutModal(page);
        throw new Error(`Mauvais modal : "${titre}"`);
      }

      // Sélectionner + confirmer + OK
      await selectionnerEncadrant(page, user.encadrant);
      await confirmerModal(page);
      await clicOkSucces(page);

      console.log(`   ✅ Encadrant affecté !`);
      success++;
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

  console.log(`\n${'═'.repeat(40)}`);
  console.log(`✅ Succès  : ${success} / ${success + errors}`);
  console.log(`❌ Erreurs : ${errors} / ${success + errors}`);
  console.log(`${'═'.repeat(40)}`);

  if (erreurs.length > 0) {
    erreurs.forEach(e => console.log(`   [${e.matricule}] ${e.nom} → ${e.erreur}`));
    const wbErr = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wbErr, XLSX.utils.json_to_sheet(erreurs), 'Erreurs');
    XLSX.writeFile(wbErr, 'erreurs_encadrants.xlsx');
    console.log('💾 Exporté dans erreurs_encadrants.xlsx');
  }

  console.log('\n🏁 Terminé.');
  await browser.close();
})();