/**
 * Care for Humanity: projects on the Projects page ("What We Do")
 * ---------------------------------------------------------------
 *   "CFH: Add a project" form  -->  "Projects" tab  -->  Projects page
 *
 * One-time setup: run setupProjects() from the editor. It creates the form and the
 * "Projects" tab, copies the 7 projects already on the website into it, and adds
 * dropdowns and help notes. Then add the photo question to the form by hand
 * (see _setup/HOW-TO-SET-UP-EVENTS.txt).
 *
 * In the "Projects" tab
 *   order   number that sets the position on the page (1 = first)
 *   hidden  yes = take it off the website without deleting it
 *
 * Uses helpers from the main script file: addQuestion_, sameTitle_, sharePhoto_, isAllowed_, json_ (Notes.gs).
 */

const PROJECTS_FORM_TITLE = 'CFH: Add a project';
const PROJECT_PHOTO = 'Project photo';
const PROJECT_COLUMNS = ['order', 'name', 'tag', 'description', 'image', 'imageAlt', 'id', 'hidden', 'response'];

const PROJECT_QUESTIONS = [
  { key: 'name', title: 'Project name', type: 'text', required: true,
    help: 'e.g. "Project Warmth" or "Empowering Students".' },
  { key: 'tag', title: 'Short label', type: 'text', required: true,
    help: 'One or two words shown above the name, e.g. "Education" or "Winter relief".' },
  { key: 'description', title: 'Description', type: 'paragraph', required: true,
    help: 'What the project is and what the team does. Leave an empty line between paragraphs.' },
  { key: 'imageAlt', title: 'Describe the photo in a few words', type: 'text',
    help: 'For people who cannot see the photo, e.g. "Volunteers packing blankets".' },
  { key: 'order', title: 'Position on the page', type: 'text',
    help: 'Optional. 1 = first. Leave empty to add it at the end.' }
];

// The projects on the website before the sheet existed (copied from projects.html).
const STARTER_PROJECTS = [
  { id: "winter-warmth", name: "Winter Warmth & Project Warmth", tag: "Winter relief",
    image: "assets/img/photos/project-warmth.webp", imageAlt: "Blankets packed in red bags for Project Warmth",
    description: "Every year, as the cold months approach, our Annual Project Warmth raises donations and purchases blankets for those in need.\n\nEach blanket is carefully packed and delivered by hand by our volunteers, so that families and individuals facing harsh conditions are supported through winter. Alongside our blanket drives, we also provide essential clothing for people in need." },
  { id: "food-relief", name: "Project Necessity & Food Hampers", tag: "Hunger relief",
    image: "assets/img/photos/project-necessity.webp", imageAlt: "Team members and community elders with food parcels",
    description: "Project Necessity addresses food insecurity by distributing essential food parcels to the families who need them most. With the rising cost of living, many households struggle to put food on the table.\n\nEach parcel is carefully curated to provide balanced meals, offering both immediate relief and a sense of hope. Our team packed 80 food hampers for the people of Old Naledi, filled with essentials like maize meal, rice and oil, and personally gifted each one." },
  { id: "students", name: "Empowering Students", tag: "Education",
    image: "assets/img/gallery/student1.webp", imageAlt: "CFH members helping students with schoolwork",
    description: "Our Tuition Team helps children with their schoolwork and organizes fun, educational events for underprivileged students to inspire and empower them.\n\nThrough Swanakids, our Youth Education Mentor teaches and supports young learners. By connecting with students through shared experiences, we foster confidence and a sense of belonging. We are changing the world, one child at a time." },
  { id: "wildlife", name: "Wildlife Conservation", tag: "Environment",
    image: "assets/img/photos/wildlife-team.webp", imageAlt: "The Wildlife Team at Mokolodi Nature Reserve",
    description: "We are dedicated to preserving Botswana’s rich wildlife and ensuring a safe environment for animals.\n\nAt Mokolodi Nature Reserve, where we volunteered for World Wildlife Day, our Wildlife Team clears invasive plants so grass can grow for the animals, cleans enclosures, and fortifies park boundaries to prevent soil erosion. We also spend time cleaning up national parks." },
  { id: "communities", name: "Sustaining Communities", tag: "Water & community",
    image: "assets/img/photos/borehole-handover.webp", imageAlt: "Students and CFH members at the borehole handover",
    description: "Our team officially handed over the borehole we donated to Nthwalang Junior Secondary School in Digawana Village. It serves the school and the entire village, providing a much-needed resource. We were honored to be joined by the village Kgosi, ministers, MPs and respected elders.\n\nTogether with @itsalwaysazeem’s youth organization, we collected female hygiene products and created care packs for the ladies at Mahalapye District Hospital. We also clean the environment and care for animals in shelters." },
  { id: "health", name: "Health Awareness", tag: "Health & wellbeing",
    image: "assets/img/photos/fitness-team.webp", imageAlt: "CFH exercise session outdoors",
    description: "We promote health through blood donation drives, awareness about endometriosis and oral hygiene, and fitness initiatives for all. Our group exercise sessions are open to everyone." },
  { id: "events", name: "Events That Bring Us Together", tag: "Community",
    image: "assets/img/gallery/com2.webp", imageAlt: "Cupcakes and a CFH Bake Sale sign",
    description: "From CFH bake sales to henna sessions, our events bring people together around a shared purpose.\n\nEach year closes with our Gala Night, where we honor the remarkable efforts of our team members, celebrate achievements and look ahead to the new year." }
];

// One-time setup ------------------------------------------------------------------

function setupProjects() {
  const props = PropertiesService.getScriptProperties();
  const book = SpreadsheetApp.openById(props.getProperty('SHEET_ID'));

  if (!props.getProperty('PROJECTS_FORM_ID')) {
    const form = FormApp.create(PROJECTS_FORM_TITLE)
      .setDescription('Use this form to add a project to the "What We Do" section of the Projects page on the Care for Humanity website.')
      .setCollectEmail(true)
      .setAllowResponseEdits(true)
      .setConfirmationMessage('Thank you! The project is now on the Projects page (refresh the page to see it). ' +
        'To fix a mistake, use "Edit your response" or edit the row in the Projects tab of the sheet.');
    PROJECT_QUESTIONS.forEach(q => addQuestion_(form, q));
    try { if (typeof form.setPublished === 'function') form.setPublished(true); } catch (err) { /* publish by hand */ }
    form.setDestination(FormApp.DestinationType.SPREADSHEET, book.getId());
    ScriptApp.newTrigger('onProjectSubmit').forForm(form).onFormSubmit().create();
    props.setProperty('PROJECTS_FORM_ID', form.getId());
  }

  let sheet = book.getSheetByName('Projects');
  if (!sheet) {
    sheet = book.insertSheet('Projects', 1);
    sheet.getRange(1, 1, sheet.getMaxRows(), PROJECT_COLUMNS.length).setNumberFormat('@');
    sheet.getRange(1, 1, 1, PROJECT_COLUMNS.length).setValues([PROJECT_COLUMNS]);
    const rows = STARTER_PROJECTS.map((p, i) => PROJECT_COLUMNS.map(c =>
      c === 'order' ? String(i + 1) : c === 'hidden' || c === 'response' ? '' : String(p[c] || '')));
    sheet.getRange(2, 1, rows.length, PROJECT_COLUMNS.length).setValues(rows);
  }
  formatProjectsSheet_(sheet);
  showProjectLinks();
}

function showProjectLinks() {
  const form = FormApp.openById(PropertiesService.getScriptProperties().getProperty('PROJECTS_FORM_ID'));
  console.log('Project form for the team (share this):  ' + form.getPublishedUrl());
  console.log('Edit the project form questions:          ' + form.getEditUrl());
}

// Runs when the project form is submitted (or a response is edited) ------------------

function onProjectSubmit(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    processProject_(e.response);
  } finally {
    lock.releaseLock();
  }
}

function processProject_(response) {
  const book = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID'));
  const sheet = book.getSheetByName('Projects');
  const row = { response: response.getId() };
  const byTitle = {};
  PROJECT_QUESTIONS.forEach(q => { byTitle[q.title] = q; });

  response.getItemResponses().forEach(answer => {
    const title = answer.getItem().getTitle();
    const value = answer.getResponse();
    if (sameTitle_(title, PROJECT_PHOTO)) {
      const ids = [].concat(value || []);
      row.image = ids.length ? sharePhoto_(ids[0]) : '';
    } else if (byTitle[title]) {
      row[byTitle[title].key] = String(value == null ? '' : value).trim();
    }
  });

  const col = name => PROJECT_COLUMNS.indexOf(name) + 1;
  const last = sheet.getLastRow();
  let target = 0;
  let maxOrder = 0;
  if (last > 1) {
    sheet.getRange(2, 1, last - 1, PROJECT_COLUMNS.length).getValues().forEach((r, i) => {
      if (r[col('response') - 1] === row.response) target = i + 2;
      maxOrder = Math.max(maxOrder, Number(r[col('order') - 1]) || 0);
    });
  }
  if (target) {
    row.hidden = sheet.getRange(target, col('hidden')).getValue();
    if (!row.order) row.order = sheet.getRange(target, col('order')).getValue();
    row.id = sheet.getRange(target, col('id')).getValue();
    if (!row.image) row.image = sheet.getRange(target, col('image')).getValue();
  } else {
    target = last + 1;
  }
  if (!row.order) row.order = String(maxOrder + 1);
  if (!isAllowed_(book, response.getRespondentEmail())) row.hidden = 'yes';

  const values = PROJECT_COLUMNS.map(c => (row[c] == null ? '' : String(row[c])));
  sheet.getRange(target, 1, 1, values.length).setNumberFormat('@').setValues([values]);
}

// Website feed (called from doGet with ?projects=1) -------------------------------------

function projectsFeed_() {
  const sheet = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID'))
    .getSheetByName('Projects');
  if (!sheet) return json_({ projects: [] });
  const values = sheet.getDataRange().getDisplayValues();
  const head = values.shift().map(h => String(h).trim());
  const projects = values
    .map(r => { const o = {}; head.forEach((h, i) => { o[h] = String(r[i] || '').trim(); }); return o; })
    .filter(p => p.name && String(p.hidden || '').toLowerCase() !== 'yes')
    .sort((a, b) => (Number(a.order) || 999) - (Number(b.order) || 999))
    .map(p => ({ id: p.id, name: p.name, tag: p.tag, description: p.description, image: p.image, imageAlt: p.imageAlt }));
  return json_({ projects: projects });
}

// Look of the Projects tab: heading, help notes, dropdowns, grey hidden rows --------------

function formatProjectsSheet_(sheet) {
  const width = PROJECT_COLUMNS.length;
  const rows = sheet.getMaxRows() - 1;
  const col = name => PROJECT_COLUMNS.indexOf(name) + 1;
  const letter = n => String.fromCharCode(64 + n);   // the tab has fewer than 26 columns
  const help = {
    order: 'Position on the page: 1 = first, 2 = second, and so on.',
    name: 'Required. Project name, e.g. "Project Warmth".',
    tag: 'Short label shown above the name, e.g. "Education".',
    description: 'What the project is. Press Ctrl+Enter (Cmd+Enter on Mac) twice inside the cell to start a new paragraph.',
    image: 'Photo link. Filled in by the form. Can also be a link to a photo shared as "Anyone with the link".',
    imageAlt: 'A few words describing the photo, for people who cannot see it.',
    id: 'Used in links like projects#students. Leave empty for new projects.',
    hidden: 'Choose yes to take it off the website without deleting it. Clear it to show it again.',
    response: 'Used by the form. Please do not change or delete this column.'
  };
  sheet.setFrozenRows(1);
  sheet.getRange(1, 1, 1, width).setFontWeight('bold').setBackground('#EEF1E2');
  sheet.getRange(2, 1, rows, width).setVerticalAlignment('top').setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
  PROJECT_COLUMNS.forEach((h, i) => sheet.getRange(1, i + 1).setNote(help[h] || ''));
  const widths = { order: 60, name: 240, tag: 140, description: 420, image: 200, imageAlt: 220, id: 120, hidden: 70, response: 120 };
  Object.keys(widths).forEach(k => sheet.setColumnWidth(col(k), widths[k]));

  sheet.getRange(2, col('order'), rows, 1).setDataValidation(SpreadsheetApp.newDataValidation()
    .requireFormulaSatisfied('=REGEXMATCH(TO_TEXT(' + letter(col('order')) + '2),"^[0-9]{1,3}$")')
    .setAllowInvalid(false).setHelpText('Type a number: 1 = first.').build());
  sheet.getRange(2, col('hidden'), rows, 1).setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(['yes'], true).setAllowInvalid(false).setHelpText('Choose yes to hide it, or leave empty.').build());
  sheet.setConditionalFormatRules([SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$' + letter(col('hidden')) + '2="yes"')
    .setFontColor('#9E9E9E').setItalic(true).setRanges([sheet.getRange(2, 1, rows, width)]).build()]);

  // Warn before anyone changes the heading row or the response column.
  sheet.getProtections(SpreadsheetApp.ProtectionType.RANGE)
    .filter(p => p.getDescription().indexOf('CFH projects') === 0).forEach(p => p.remove());
  sheet.getRange(1, 1, 1, width).protect().setDescription('CFH projects: heading row').setWarningOnly(true);
  sheet.getRange(2, col('response'), rows, 1).protect().setDescription('CFH projects: response column').setWarningOnly(true);
}
