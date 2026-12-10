/**
 * ============================================================================
 *  RACIKAN  ·  Maharani Pradani's Recipe & Cooking Book
 *  Google Apps Script backend for the "Maharani's Cookbook" Google Sheet
 * ============================================================================
 *
 *  WHAT THIS FILE DOES
 *  1. setupCookbook()  builds the sheet tabs (Settings, Recipes, Ingredients,
 *                      Method, Lists), their dropdowns, colours and one sample
 *                      recipe. Safe to run again: it never deletes your data.
 *  2. doGet()          the public "read" API. The GitHub page calls it to get
 *                      every recipe as JSON.
 *  3. doPost()         the "write" API. The book's editor saves / deletes
 *                      recipes and uploads photos to Google Drive. Every write
 *                      needs the Editor Passcode from the Settings tab.
 *
 *  HOW TO INSTALL (one time)
 *  1. In the Google Sheet: Extensions > Apps Script. Paste this whole file
 *     into Code.gs and press Save.
 *  2. Pick "setupCookbook" in the function list and press Run. Approve the
 *     permissions (Sheets + Drive) when Google asks.
 *  3. Deploy > New deployment > type "Web app"
 *        Execute as:      Me
 *        Who has access:  Anyone
 *     Copy the Web app URL (ends in /exec).
 *  4. Paste that URL into index.html (CONFIG.API_URL) and upload index.html
 *     to GitHub Pages.
 *  After you change this code later: Deploy > Manage deployments > Edit >
 *  Version: New version > Deploy (the /exec URL stays the same).
 * ============================================================================
 */

const RK = {
  SHEET: {
    SETTINGS: 'Settings',
    RECIPES: 'Recipes',
    ING: 'Ingredients',
    METHOD: 'Method',
    LISTS: 'Lists'
  },

  HEAD: {
    Settings: ['Key', 'Value', 'What it does'],
    Recipes: ['ID', 'Title', 'Local Name', 'Category', 'Layout', 'Serves', 'Prep (min)', 'Cook (min)',
              'Difficulty', 'Photo URL', 'Intro / Story', "Chef's Tip", 'Hide', 'Order', 'Updated'],
    Ingredients: ['Recipe ID', 'Section', 'Qty', 'Unit', 'Ingredient', 'Note'],
    Method: ['Recipe ID', 'Step', 'Action', 'Instruction', 'Minutes'],
    Lists: ['Units', 'Actions', 'Layouts', 'Categories', 'Difficulty']
  },

  // Commonly used units. Leave Unit blank for whole items ("4 eggs").
  UNITS: ['g', 'kg', 'mg', 'ml', 'L', 'tsp', 'tbsp', 'cup', 'oz', 'lb',
          'piece', 'clove', 'slice', 'stalk', 'sprig', 'leaf', 'bunch', 'head', 'block', 'knob',
          'stick', 'sheet', 'can', 'pack', 'sachet', 'pinch', 'dash', 'handful', 'drop', 'cm',
          'to taste', 'as needed'],

  // Cooking actions. Each one has its own icon in the book.
  ACTIONS: [
    // prep
    'Wash', 'Peel', 'Cut', 'Chop', 'Slice', 'Dice', 'Mince', 'Grate', 'Grind', 'Crush', 'Mash', 'Crack',
    'Soak', 'Marinate', 'Season', 'Measure', 'Add', 'Mix', 'Stir', 'Whisk', 'Beat', 'Knead', 'Fold',
    'Coat', 'Blend', 'Strain', 'Drain',
    // cook
    'Preheat', 'Heat', 'Boil', 'Simmer', 'Blanch', 'Steam', 'Fry', 'Deep-fry', 'Stir-fry', 'Sauté',
    'Grill', 'Roast', 'Bake', 'Toast', 'Braise', 'Poach', 'Reduce', 'Cook',
    // finish
    'Cool', 'Chill', 'Rest', 'Cover', 'Arrange', 'Garnish', 'Pour', 'Serve'
  ],

  LAYOUTS: ['Classic', 'Editorial', 'Story', 'Green Band', 'Full Bleed'],
  CATEGORIES: ['Breakfast', 'Soup', 'Salad', 'Main', 'Rice & Noodles', 'Side', 'Snack', 'Dessert',
               'Drink', 'Sauce & Sambal'],
  DIFFICULTY: ['Easy', 'Medium', 'Hard'],

  // [key, default value, explanation, isPrivate]
  SETTINGS: [
    ['Brand Name', 'Racikan', 'The big word on the cover.', false],
    ['Pronunciation', 'ra·ci·kan', 'Shown under the brand like a dictionary entry.', false],
    ['Word Meaning', 'noun. A blend made by hand, with care. From meracik: to mix and compose ingredients.',
      'The dictionary meaning printed on the title page and back cover.', false],
    ['Tagline', "Maharani Pradani's Recipe & Cooking Book", 'Line under the brand on the cover.', false],
    ['Author', 'Maharani Pradani', 'Printed on the title page and back cover.', false],
    ['Edition', 'Volume I · 2026', 'Small line at the bottom of the cover.', false],
    ['Motto', 'Masak dengan hati, sajikan dengan cinta.', 'Indonesian motto on the welcome page and back cover.', false],
    ['Motto (English)', 'Cook with heart, serve with love.', 'English line under the motto.', false],
    ['Welcome Note',
      'This book is my kitchen, written down. Every page holds a dish I have cooked again and again: ' +
      'for family dinners, for friends who stayed late, for quiet nights on my own. Some came from my ' +
      "mother's hands, some from street stalls, some from happy accidents. Cook them, change them, spill " +
      'on them. A good recipe should look loved.',
      'Letter on page 3 of the book. Write it in your own words.', false],
    ['Signature', 'Rani', 'Handwritten name under the welcome note.', false],
    ['Back Cover Blurb',
      "Recipes from Maharani Pradani's kitchen: everyday dishes, family favorites and the sauces that " +
      'tie them together, written the way she cooks them, one racikan at a time.',
      'Text on the back cover.', false],
    ['Credit', 'Book design · @tenrenti', 'Small credit on the last page. Clear it to hide.', false],
    ['Editor Passcode', '', 'Needed to save recipes from the book editor. Never sent to the website.', true],
    ['Photo Folder ID', '', 'Google Drive folder for uploaded photos (filled in automatically).', true]
  ],

  COLOR: { green: '#2f7a52', greenDark: '#1f4f36', mint: '#eef6ea', mint2: '#f6faf3', line: '#d7e6cf' },
  CACHE_KEY: 'racikan_book_v1'
};

/* ============================================================================
 *  MENU
 * ========================================================================== */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🌿 Racikan')
    .addItem('Set up / repair the cookbook sheet', 'setupCookbook')
    .addItem('Show the editor passcode', 'showPasscode')
    .addItem('Clear the website cache', 'clearCache')
    .addToUi();
}

// Simple trigger: any manual edit in the sheet refreshes the website data.
function onEdit() {
  try { CacheService.getScriptCache().remove(RK.CACHE_KEY); } catch (err) {}
}

function clearCache() {
  CacheService.getScriptCache().remove(RK.CACHE_KEY);
  SpreadsheetApp.getActive().toast('The website will show the latest recipes now.', 'Racikan', 5);
}

function showPasscode() {
  const pass = settingsMap_(false)['Editor Passcode'] || '(empty: run setupCookbook)';
  SpreadsheetApp.getUi().alert('Editor passcode', 'Use this passcode in the book editor:\n\n' + pass +
    '\n\nYou can change it in the Settings tab.', SpreadsheetApp.getUi().ButtonSet.OK);
}

/* ============================================================================
 *  SETUP  (run once; safe to run again)
 * ========================================================================== */
function setupCookbook() {
  const ss = SpreadsheetApp.getActive();

  const lists = ensureSheet_(ss, RK.SHEET.LISTS, RK.HEAD.Lists);
  writeLists_(lists);

  const settings = ensureSheet_(ss, RK.SHEET.SETTINGS, RK.HEAD.Settings);
  writeSettingsDefaults_(settings);

  const recipes = ensureSheet_(ss, RK.SHEET.RECIPES, RK.HEAD.Recipes);
  const ing = ensureSheet_(ss, RK.SHEET.ING, RK.HEAD.Ingredients);
  const method = ensureSheet_(ss, RK.SHEET.METHOD, RK.HEAD.Method);
  ing.getRange('C2:C').setNumberFormat('@');   // before any data, so 1/2 never turns into a date

  if (recipes.getLastRow() < 2) writeSample_(recipes, ing, method);

  styleSettings_(settings);
  styleRecipes_(recipes, lists);
  styleIngredients_(ing, lists, recipes);
  styleMethod_(method, lists, recipes);
  styleLists_(lists);

  // Tab order and colours
  [settings, recipes, ing, method, lists].forEach(function (sh, i) {
    ss.setActiveSheet(sh);
    ss.moveActiveSheet(i + 1);
  });
  settings.setTabColor('#8cc07a');
  recipes.setTabColor(RK.COLOR.green);
  ing.setTabColor('#5e9a5a');
  method.setTabColor('#5e9a5a');
  lists.setTabColor('#cfe3c3');

  // Remove the empty starter tab, if it is still empty
  const starter = ss.getSheetByName('Sheet1');
  if (starter && starter.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(starter);

  photoFolder_();             // creates the Drive folder for photos if needed
  clearCache();
  ss.setActiveSheet(recipes);
  ss.toast('Cookbook sheet is ready. Next: Deploy > New deployment > Web app.', 'Racikan', 8);
}

function ensureSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  const cur = sh.getRange(1, 1, 1, headers.length).getValues()[0];
  if (cur.join('') === '' || cur[0] !== headers[0]) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  }
  return sh;
}

function writeLists_(sh) {
  // Keeps anything you added yourself at the bottom of a column.
  const old = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues() : [];
  const cols = [RK.UNITS, RK.ACTIONS, RK.LAYOUTS, RK.CATEGORIES, RK.DIFFICULTY].map(function (def, c) {
    const extra = old.map(function (r) { return String(r[c]).trim(); })
      .filter(function (v) { return v && def.indexOf(v) < 0; });
    return def.concat(extra.filter(function (v, i) { return extra.indexOf(v) === i; }));
  });
  const max = Math.max.apply(null, cols.map(function (c) { return c.length; }));
  sh.getRange(2, 1, Math.max(sh.getMaxRows() - 1, 1), cols.length).clearContent();
  const rows = [];
  for (let r = 0; r < max; r++) rows.push(cols.map(function (c) { return c[r] === undefined ? '' : c[r]; }));
  sh.getRange(2, 1, rows.length, cols.length).setValues(rows);
}

function writeSettingsDefaults_(sh) {
  const have = {};
  const last = sh.getLastRow();
  if (last > 1) {
    sh.getRange(2, 1, last - 1, 2).getValues().forEach(function (r, i) { have[r[0]] = { row: i + 2, value: r[1] }; });
  }
  RK.SETTINGS.forEach(function (s) {
    let value = s[1];
    if (s[0] === 'Editor Passcode') value = 'racik-' + Math.floor(1000 + Math.random() * 9000);
    if (have[s[0]]) {
      sh.getRange(have[s[0]].row, 3).setValue(s[2]);          // refresh the explanation only
      if (have[s[0]].value === '' && value !== '') sh.getRange(have[s[0]].row, 2).setValue(value);
    } else {
      sh.appendRow([s[0], value, s[2]]);
    }
  });
}

function writeSample_(recipes, ing, method) {
  const id = 'gado-gado';
  recipes.getRange(2, 1, 1, RK.HEAD.Recipes.length).setValues([[
    id, 'Gado-Gado', 'Indonesian vegetables with peanut sauce', 'Salad', 'Classic', 4, 25, 20, 'Easy',
    'illustration:gado-gado',
    'Gado-gado is often translated as "mix-mix", and that is the whole idea: blanched vegetables, tofu, ' +
    'tempeh and egg brought together by a sweet, spicy peanut sauce that is ground by hand. It is the dish ' +
    'I make when the fridge is full of greens and everyone is hungry.',
    'Grind the sauce in a cobek (stone mortar). It comes out rougher and more fragrant than a blender sauce, ' +
    'and it clings to every vegetable.',
    false, 1, new Date()
  ]]);

  const I = [
    ['For the salad', '200', 'g', 'long beans', 'cut into 4 cm pieces'],
    ['For the salad', '150', 'g', 'bean sprouts', 'tails removed'],
    ['For the salad', '1/4', 'head', 'cabbage', 'roughly sliced'],
    ['For the salad', '1', 'bunch', 'water spinach (kangkung)', 'or spinach'],
    ['For the salad', '2', '', 'potatoes', 'medium'],
    ['For the salad', '4', '', 'eggs', ''],
    ['For the salad', '200', 'g', 'firm tofu', ''],
    ['For the salad', '150', 'g', 'tempeh', ''],
    ['For the salad', '1', '', 'cucumber', 'sliced'],
    ['For the salad', '', 'as needed', 'prawn crackers (kerupuk)', 'to serve'],
    ['For the peanut sauce', '150', 'g', 'roasted peanuts', ''],
    ['For the peanut sauce', '3', 'clove', 'garlic', ''],
    ['For the peanut sauce', '3', '', 'red chilies', 'more if you like it hot'],
    ['For the peanut sauce', '2', 'tbsp', 'palm sugar (gula merah)', 'shaved'],
    ['For the peanut sauce', '1', 'tbsp', 'sweet soy sauce (kecap manis)', ''],
    ['For the peanut sauce', '1', 'tsp', 'tamarind paste', ''],
    ['For the peanut sauce', '1', 'tsp', 'salt', ''],
    ['For the peanut sauce', '2', 'leaf', 'kaffir lime', 'torn'],
    ['For the peanut sauce', '250', 'ml', 'water', ''],
    ['For the peanut sauce', '1', 'tbsp', 'lime juice', ''],
    ['For the peanut sauce', '2', 'tbsp', 'fried shallots', 'to garnish']
  ];
  ing.getRange(2, 1, I.length, 6).setValues(I.map(function (r) { return [id].concat(r); }));

  const M = [
    [1, 'Boil', 'Boil the potatoes and eggs until cooked through. Peel the eggs and cut both into bite-size pieces.', 15],
    [2, 'Blanch', 'Blanch the long beans, cabbage, water spinach and bean sprouts in boiling water, one batch at a time, then cool them in cold water and drain.', 5],
    [3, 'Fry', 'Fry the tofu and tempeh in hot oil until golden on all sides. Drain and cut into cubes.', 8],
    [4, 'Grind', 'Grind the peanuts, garlic and chilies into a coarse paste in a cobek or blender.', 5],
    [5, 'Simmer', 'Simmer the paste with the water, palm sugar, kecap manis, tamarind, salt and lime leaves. Stir until thick and glossy.', 8],
    [6, 'Season', 'Season with lime juice. Taste and balance: sweet, salty, a little sour.', ''],
    [7, 'Arrange', 'Arrange the vegetables, potatoes, tofu, tempeh, egg and cucumber on a plate.', ''],
    [8, 'Serve', 'Pour the peanut sauce over everything, scatter the fried shallots and serve with prawn crackers.', '']
  ];
  method.getRange(2, 1, M.length, 5).setValues(M.map(function (r) { return [id].concat(r); }));
}

/* ----- styling helpers ----------------------------------------------------- */
function headerStyle_(sh, n) {
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, n)
    .setBackground(RK.COLOR.green).setFontColor('#ffffff').setFontWeight('bold')
    .setVerticalAlignment('middle').setFontFamily('Arial');
  sh.setRowHeight(1, 32);
  sh.getRange(2, 1, Math.max(sh.getMaxRows() - 1, 1), n).setFontFamily('Arial').setVerticalAlignment('top');
}

function band_(sh, n) {
  sh.getBandings().forEach(function (b) { b.remove(); });
  sh.getRange(1, 1, sh.getMaxRows(), n)
    .applyRowBanding(SpreadsheetApp.BandingTheme.GREEN, true, false)
    .setHeaderRowColor(RK.COLOR.green)
    .setFirstRowColor('#ffffff')
    .setSecondRowColor(RK.COLOR.mint);
}

// Dropdown from a range. showDropdown = false gives the "Plain text" display style.
function listRule_(range) {
  return SpreadsheetApp.newDataValidation().requireValueInRange(range, false).setAllowInvalid(false).build();
}

function styleSettings_(sh) {
  headerStyle_(sh, 3);
  sh.setColumnWidth(1, 170); sh.setColumnWidth(2, 520); sh.setColumnWidth(3, 380);
  sh.getRange('B:C').setWrap(true);
  sh.getRange('A2:A').setFontWeight('bold').setFontColor(RK.COLOR.greenDark);
  sh.getRange('C2:C').setFontColor('#6b7c6b').setFontStyle('italic');
  band_(sh, 3);
}

function styleRecipes_(sh, lists) {
  const n = RK.HEAD.Recipes.length;
  headerStyle_(sh, n);
  const widths = [120, 190, 230, 120, 110, 70, 80, 80, 90, 220, 360, 300, 60, 60, 140];
  widths.forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  sh.getRange('K2:L').setWrap(true);
  sh.getRange('B2:B').setFontWeight('bold');
  sh.getRange('D2:D').setDataValidation(listRule_(lists.getRange('D2:D')));
  sh.getRange('E2:E').setDataValidation(listRule_(lists.getRange('C2:C')));
  sh.getRange('I2:I').setDataValidation(listRule_(lists.getRange('E2:E')));
  sh.getRange('F2:H').setDataValidation(SpreadsheetApp.newDataValidation()
    .requireNumberGreaterThanOrEqualTo(0).setAllowInvalid(false).build()).setNumberFormat('0');
  sh.getRange('M2:M').setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());
  sh.getRange('O2:O').setNumberFormat('mmm d, yyyy h:mm');
  sh.getRange('A1').setNote('A short unique ID, e.g. gado-gado. Ingredients and Method rows use it to find their recipe.');
  sh.getRange('E1').setNote('Page design: Classic, Editorial, Story, Green Band or Full Bleed.');
  sh.getRange('J1').setNote('Paste a Google Drive share link or any image link. Photos uploaded from the book go here automatically.');
  sh.getRange('M1').setNote('Tick to hide a recipe from the book without deleting it.');
  sh.getRange('N1').setNote('Order in the book (1, 2, 3...). Blank = after the numbered ones.');
  band_(sh, n);
}

function idRule_(recipes) {
  return SpreadsheetApp.newDataValidation()
    .requireValueInRange(recipes.getRange('A2:A'), false).setAllowInvalid(false).build();
}

function styleIngredients_(sh, lists, recipes) {
  const n = RK.HEAD.Ingredients.length;
  headerStyle_(sh, n);
  [120, 170, 70, 100, 260, 220].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  sh.getRange('A2:A').setDataValidation(idRule_(recipes));
  sh.getRange('C2:C').setNumberFormat('@').setHorizontalAlignment('right');   // keeps 1/2 as text, not a date
  sh.getRange('D2:D').setDataValidation(listRule_(lists.getRange('A2:A')));
  sh.getRange('C1').setNote('A number like 2, 0.5, 1/2 or 1 1/2. Leave blank for "to taste".');
  sh.getRange('D1').setNote('Pick a unit. Leave blank for whole items, e.g. 4 eggs.');
  sh.getRange('B1').setNote('Optional group heading, e.g. "For the sauce".');
  band_(sh, n);
}

function styleMethod_(sh, lists, recipes) {
  const n = RK.HEAD.Method.length;
  headerStyle_(sh, n);
  [120, 60, 110, 520, 80].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  sh.getRange('D2:D').setWrap(true);
  sh.getRange('A2:A').setDataValidation(idRule_(recipes));
  sh.getRange('C2:C').setDataValidation(listRule_(lists.getRange('B2:B')));
  sh.getRange('B2:B').setNumberFormat('0').setHorizontalAlignment('center');
  sh.getRange('E2:E').setNumberFormat('0').setHorizontalAlignment('center');
  sh.getRange('C1').setNote('The cooking action. Each one gets its own icon in the book.');
  sh.getRange('E1').setNote('Optional time for this step, in minutes.');
  band_(sh, n);
}

function styleLists_(sh) {
  const n = RK.HEAD.Lists.length;
  headerStyle_(sh, n);
  [110, 110, 110, 140, 100].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  sh.getRange('A1').setNote('You can add more units or actions at the bottom of a column. New actions use a general cooking icon.');
  band_(sh, n);
}

/* ============================================================================
 *  READ API  (GET)
 *  ?action=book            -> the whole book (default)
 *  &callback=fn            -> JSONP, if ever needed
 * ========================================================================== */
function doGet(e) {
  const p = (e && e.parameter) || {};
  try {
    const action = p.action || 'book';
    if (action === 'ping') return out_({ ok: true, time: new Date().toISOString() }, p.callback);
    if (action === 'book') return out_(bookCached_(), p.callback);
    return out_({ ok: false, error: 'Unknown action' }, p.callback);
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) }, p.callback);
  }
}

function bookCached_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get(RK.CACHE_KEY);
  if (hit) return JSON.parse(hit);
  const book = readBook_();
  try { cache.put(RK.CACHE_KEY, JSON.stringify(book), 120); } catch (err) {}   // too big for cache = fine
  return book;
}

function readBook_() {
  const ss = SpreadsheetApp.getActive();
  const recipesSh = ss.getSheetByName(RK.SHEET.RECIPES);
  if (!recipesSh) throw new Error('Run setupCookbook first.');

  const ingByRecipe = {};
  rows_(ss.getSheetByName(RK.SHEET.ING), RK.HEAD.Ingredients.length).forEach(function (r) {
    const id = String(r[0]).trim();
    if (!id || (String(r[4]).trim() === '' && String(r[1]).trim() === '')) return;
    (ingByRecipe[id] = ingByRecipe[id] || []).push({
      group: String(r[1]).trim(), qty: qtyText_(r[2]), unit: String(r[3]).trim(),
      item: String(r[4]).trim(), note: String(r[5]).trim()
    });
  });

  const stepsByRecipe = {};
  rows_(ss.getSheetByName(RK.SHEET.METHOD), RK.HEAD.Method.length).forEach(function (r, i) {
    const id = String(r[0]).trim();
    if (!id || String(r[3]).trim() === '') return;
    (stepsByRecipe[id] = stepsByRecipe[id] || []).push({
      n: Number(r[1]) || (1000 + i), verb: String(r[2]).trim(), text: String(r[3]).trim(),
      minutes: r[4] === '' ? '' : Number(r[4]) || ''
    });
  });
  Object.keys(stepsByRecipe).forEach(function (k) {
    stepsByRecipe[k].sort(function (a, b) { return a.n - b.n; });
    stepsByRecipe[k].forEach(function (s) { delete s.n; });
  });

  const recipes = rows_(recipesSh, RK.HEAD.Recipes.length)
    .map(function (r, i) { return { r: r, i: i }; })
    .filter(function (x) { return String(x.r[0]).trim() && String(x.r[1]).trim() && x.r[12] !== true; })
    .sort(function (a, b) {
      const oa = Number(a.r[13]) || 9999, ob = Number(b.r[13]) || 9999;
      return oa - ob || a.i - b.i;
    })
    .map(function (x) {
      const r = x.r, id = String(r[0]).trim();
      return {
        id: id, title: String(r[1]).trim(), local: String(r[2]).trim(), category: String(r[3]).trim(),
        layout: String(r[4]).trim() || 'Classic', serves: Number(r[5]) || '', prep: Number(r[6]) || '',
        cook: Number(r[7]) || '', difficulty: String(r[8]).trim(), photo: photoUrl_(String(r[9]).trim()),
        intro: String(r[10]).trim(), tip: String(r[11]).trim(), order: Number(r[13]) || '',
        ingredients: ingByRecipe[id] || [], steps: stepsByRecipe[id] || []
      };
    });

  const lists = {};
  const lr = rows_(ss.getSheetByName(RK.SHEET.LISTS), RK.HEAD.Lists.length);
  ['units', 'actions', 'layouts', 'categories', 'difficulty'].forEach(function (k, c) {
    lists[k] = lr.map(function (r) { return String(r[c]).trim(); }).filter(String);
  });

  return { ok: true, settings: settingsMap_(true), recipes: recipes, lists: lists, updated: new Date().toISOString() };
}

/* ============================================================================
 *  WRITE API  (POST, body = JSON text)
 *  { action:'auth',   pass }
 *  { action:'save',   pass, recipe:{...}, photo:{ data:'data:image/jpeg;base64,...', name } }
 *  { action:'delete', pass, id }
 * ========================================================================== */
function doPost(e) {
  let body = {};
  try { body = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) {}
  try {
    if (!checkPass_(body.pass)) return out_({ ok: false, error: 'Wrong passcode' });
    if (body.action === 'auth') return out_({ ok: true });

    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      let id = '';
      if (body.action === 'save') id = saveRecipe_(body.recipe || {}, body.photo);
      else if (body.action === 'delete') deleteRecipe_(String(body.id || ''));
      else return out_({ ok: false, error: 'Unknown action' });
      SpreadsheetApp.flush();
      CacheService.getScriptCache().remove(RK.CACHE_KEY);
      const book = readBook_();
      book.savedId = id;
      return out_(book);
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) });
  }
}

function checkPass_(pass) {
  const real = String(settingsMap_(false)['Editor Passcode'] || '').trim();
  return real !== '' && String(pass || '').trim() === real;
}

function saveRecipe_(rec, photo) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(RK.SHEET.RECIPES);
  const title = clean_(rec.title, 120);
  if (!title) throw new Error('A recipe needs a title.');

  const all = rawRows_(sh, RK.HEAD.Recipes.length);
  const ids = all.map(function (r) { return String(r[0]).trim(); });
  let id = clean_(rec.id, 60);
  let rowIndex = id ? ids.indexOf(id) : -1;
  if (!id) id = uniqueId_(title, ids);

  let photoUrl = clean_(rec.photo, 2000);
  if (photo && photo.data) photoUrl = savePhoto_(photo, id);

  const existing = rowIndex >= 0 ? all[rowIndex] : null;
  const order = rec.order !== undefined && rec.order !== '' ? Number(rec.order) || ''
    : (existing ? existing[13] : maxOrder_(all) + 1);

  const row = [
    id, title, clean_(rec.local, 160), clean_(rec.category, 60), clean_(rec.layout, 30) || 'Classic',
    num_(rec.serves), num_(rec.prep), num_(rec.cook), clean_(rec.difficulty, 20), photoUrl,
    clean_(rec.intro, 2000), clean_(rec.tip, 1000), existing ? existing[12] === true : false, order, new Date()
  ];
  if (rowIndex >= 0) sh.getRange(rowIndex + 2, 1, 1, row.length).setValues([row]);
  else sh.getRange(sh.getLastRow() + 1, 1, 1, row.length).setValues([row]);

  const ing = (rec.ingredients || []).filter(function (x) { return clean_(x.item, 200) || clean_(x.group, 120); })
    .map(function (x) {
      return [id, clean_(x.group, 120), clean_(x.qty, 20), clean_(x.unit, 30), clean_(x.item, 200), clean_(x.note, 200)];
    });
  replaceRows_(ss.getSheetByName(RK.SHEET.ING), id, ing, RK.HEAD.Ingredients.length);

  const steps = (rec.steps || []).filter(function (x) { return clean_(x.text, 1000); })
    .map(function (x, i) { return [id, i + 1, clean_(x.verb, 30), clean_(x.text, 1000), num_(x.minutes)]; });
  replaceRows_(ss.getSheetByName(RK.SHEET.METHOD), id, steps, RK.HEAD.Method.length);
  return id;
}

function deleteRecipe_(id) {
  if (!id) throw new Error('Missing recipe ID');
  const ss = SpreadsheetApp.getActive();
  replaceRows_(ss.getSheetByName(RK.SHEET.RECIPES), id, [], RK.HEAD.Recipes.length);
  replaceRows_(ss.getSheetByName(RK.SHEET.ING), id, [], RK.HEAD.Ingredients.length);
  replaceRows_(ss.getSheetByName(RK.SHEET.METHOD), id, [], RK.HEAD.Method.length);
}

// Removes every row whose column A equals id, then appends newRows. Keeps other recipes untouched.
function replaceRows_(sh, id, newRows, width) {
  const data = rows_(sh, width);
  const keep = data.filter(function (r) { return String(r[0]).trim() !== id; });
  const merged = keep.concat(newRows);
  const last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, width).clearContent();
  if (merged.length) sh.getRange(2, 1, merged.length, width).setValues(merged);
}

function savePhoto_(photo, id) {
  const m = /^data:(image\/[\w.+-]+);base64,(.+)$/.exec(String(photo.data));
  if (!m) throw new Error('Photo must be an image.');
  const ext = m[1].split('/')[1].replace('jpeg', 'jpg');
  const blob = Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], id + '-' + Date.now() + '.' + ext);
  const file = photoFolder_().createFile(blob);
  try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (err) {}
  return 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w2000';
}

function photoFolder_() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(RK.SHEET.SETTINGS);
  const id = String(settingsMap_(false)['Photo Folder ID'] || '').trim();
  if (id) {
    try { return DriveApp.getFolderById(id); } catch (err) {}
  }
  const folder = DriveApp.createFolder('Racikan · Recipe Photos');
  try { folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (err) {}
  if (sh) {
    const keys = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(function (r) { return r[0]; });
    const row = keys.indexOf('Photo Folder ID');
    if (row >= 0) sh.getRange(row + 1, 2).setValue(folder.getId());
  }
  return folder;
}

/* ============================================================================
 *  HELPERS
 * ========================================================================== */
function out_(obj, callback) {
  const json = JSON.stringify(obj);
  if (callback && /^[\w.$]+$/.test(callback)) {
    return ContentService.createTextOutput(callback + '(' + json + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

function rows_(sh, width) {
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, width).getValues()
    .filter(function (r) { return r.join('') !== ''; });
}

// Every row from 2 to the last row, blanks included, so index + 2 = sheet row.
function rawRows_(sh, width) {
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, width).getValues();
}

function settingsMap_(publicOnly) {
  const sh = SpreadsheetApp.getActive().getSheetByName(RK.SHEET.SETTINGS);
  const priv = {};
  RK.SETTINGS.forEach(function (s) { if (s[3]) priv[s[0]] = true; });
  const map = {};
  if (!sh || sh.getLastRow() < 2) return map;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) {
    const k = String(r[0]).trim();
    if (!k || (publicOnly && priv[k])) return;
    map[k] = String(r[1]);
  });
  return map;
}

// Accepts Drive share links and turns them into image links the website can show.
function photoUrl_(u) {
  if (!u) return '';
  let m = /drive\.google\.com\/file\/d\/([\w-]{10,})/.exec(u) || /[?&]id=([\w-]{10,})/.exec(u);
  if (m && /google\.com/.test(u) && !/thumbnail\?id=/.test(u)) {
    return 'https://drive.google.com/thumbnail?id=' + m[1] + '&sz=w2000';
  }
  return u;
}

// Quantities stay text so "1/2" is never turned into a date.
function qtyText_(v) {
  if (v instanceof Date) return (v.getMonth() + 1) + '/' + v.getDate();   // repairs 1/2 that became Jan 2
  if (typeof v === 'number') return String(Math.round(v * 1000) / 1000);
  return String(v).trim();
}

function clean_(v, max) {
  return String(v === undefined || v === null ? '' : v).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
    .trim().slice(0, max || 500);
}

function num_(v) {
  if (v === '' || v === undefined || v === null) return '';
  const n = Number(v);
  return isFinite(n) && n >= 0 ? n : '';
}

function maxOrder_(rows) {
  return rows.reduce(function (m, r) { return Math.max(m, Number(r[13]) || 0); }, 0);
}

function uniqueId_(title, ids) {
  let base = title.toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '').slice(0, 40) || 'recipe';
  let id = base, n = 2;
  while (ids.indexOf(id) >= 0) id = base + '-' + (n++);
  return id;
}
