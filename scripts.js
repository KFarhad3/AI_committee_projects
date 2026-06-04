/**
 * Outlook Contact Directory — scripts.js
 *
 * Handles CSV parsing, filtering, sorting, and rendering of
 * Microsoft Outlook contacts by organisation name and phone number.
 */

/* ── State ──────────────────────────────────────────────────────── */
let allContacts = [];       // full parsed dataset
let viewMode = 'table';     // 'table' | 'cards'

/* ── Outlook CSV field aliases ──────────────────────────────────── */
// Outlook exports use these column names (may vary by locale/version).
// We normalise them into a consistent internal schema.
const FIELD_MAP = {
  // Display name
  'First Name':           'first',
  'Last Name':            'last',
  'Display Name':         'display',
  'Full Name':            'display',
  'Name':                 'display',

  // Organisation
  'Company':              'org',
  'Organization':         'org',
  'Department':           'dept',

  // Phone
  'Business Phone':       'phone',
  'Business Phone 2':     'phone2',
  'Mobile Phone':         'mobile',
  'Home Phone':           'homePhone',
  'Other Phone':          'otherPhone',
  'Phone':                'phone',

  // Email
  'E-mail Address':       'email',
  'Email Address':        'email',
  'E-mail 2 Address':     'email2',

  // Title / notes
  'Job Title':            'title',
  'Notes':                'notes',
};

/* ── Sample data ────────────────────────────────────────────────── */
const SAMPLE_CSV = `First Name,Last Name,Company,Department,Job Title,Business Phone,Mobile Phone,E-mail Address
Alice,Johnson,XC/ERE,Engineering,Senior Engineer,+1 (555) 201-1001,+1 (555) 801-1001,alice.johnson@example.com
Bob,Martinez,XC/ERE,Engineering,Systems Architect,+1 (555) 201-1002,+1 (555) 801-1002,bob.martinez@example.com
Carol,Smith,XC-AM/ENG,Mechanical,Lead Designer,+1 (555) 202-2001,,carol.smith@example.com
David,Lee,XC-AM/ENG,Mechanical,Technician II,+1 (555) 202-2002,+1 (555) 802-2002,david.lee@example.com
Elena,Nguyen,XC-AM/ENG,Software,Product Manager,+1 (555) 202-2003,,elena.nguyen@example.com
Frank,Davis,XC/OPS,Operations,Director,+1 (555) 203-3001,+1 (555) 803-3001,frank.davis@example.com
Grace,Wilson,XC/OPS,Operations,Analyst,+1 (555) 203-3002,,grace.wilson@example.com
Hank,Brown,XC-NE/RES,Research,Principal Scientist,+1 (555) 204-4001,+1 (555) 804-4001,hank.brown@example.com
Iris,Taylor,XC-NE/RES,Research,Research Fellow,+1 (555) 204-4002,,iris.taylor@example.com
James,Anderson,XC/ERE,Quality,QA Engineer,+1 (555) 201-1003,+1 (555) 801-1003,james.anderson@example.com
Karen,Thomas,XC-AM/ENG,Software,DevOps Engineer,+1 (555) 202-2004,+1 (555) 802-2004,karen.thomas@example.com
Liam,Jackson,XC/ERE,Engineering,Associate Engineer,,+1 (555) 801-1004,liam.jackson@example.com
Mia,White,XC-NE/RES,Research,Lab Technician,+1 (555) 204-4003,,mia.white@example.com
Nathan,Harris,XC/OPS,Finance,Financial Analyst,+1 (555) 203-3003,+1 (555) 803-3003,nathan.harris@example.com
Olivia,Martin,XC-AM/ENG,Mechanical,Senior Designer,+1 (555) 202-2005,,olivia.martin@example.com
`;

/* ═══════════════════════════════════════════════════════════════
   CSV Parser
   ═══════════════════════════════════════════════════════════════ */

/**
 * Parse a CSV string into an array of objects.
 * Handles quoted fields (including multi-line) and escaped quotes.
 * @param {string} csv
 * @returns {{ headers: string[], rows: Object[] }}
 */
function parseCSV(csv) {
  const lines = tokeniseCSV(csv.trim());
  if (lines.length < 2) {
    throw new Error('CSV must contain a header row and at least one data row.');
  }

  const headers = lines[0];
  const rows = [];

  for (let i = 1; i < lines.length; i++) {
    const fields = lines[i];
    // Skip completely empty rows
    if (fields.every(f => f === '')) continue;

    const obj = {};
    headers.forEach((h, idx) => {
      obj[h.trim()] = (fields[idx] || '').trim();
    });
    rows.push(obj);
  }

  return { headers, rows };
}

/**
 * Tokenise CSV text into a 2-D array of strings.
 * Properly handles RFC 4180 quoting.
 * @param {string} text
 * @returns {string[][]}
 */
function tokeniseCSV(text) {
  const result = [];
  let row = [];
  let field = '';
  let inQuotes = false;
  let i = 0;

  while (i < text.length) {
    const ch = text[i];

    if (inQuotes) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          // Escaped quote
          field += '"';
          i += 2;
        } else {
          inQuotes = false;
          i++;
        }
      } else {
        field += ch;
        i++;
      }
    } else {
      if (ch === '"') {
        inQuotes = true;
        i++;
      } else if (ch === ',') {
        row.push(field);
        field = '';
        i++;
      } else if (ch === '\r' && text[i + 1] === '\n') {
        row.push(field);
        result.push(row);
        row = [];
        field = '';
        i += 2;
      } else if (ch === '\n') {
        row.push(field);
        result.push(row);
        row = [];
        field = '';
        i++;
      } else {
        field += ch;
        i++;
      }
    }
  }

  // Push last field / row
  if (field !== '' || row.length > 0) {
    row.push(field);
    result.push(row);
  }

  return result;
}

/* ═══════════════════════════════════════════════════════════════
   Contact normalisation
   ═══════════════════════════════════════════════════════════════ */

/**
 * Map raw Outlook CSV row → normalised contact object.
 * @param {Object} raw
 * @returns {Object}
 */
function normaliseContact(raw) {
  const contact = {
    first: '', last: '', display: '',
    org: '', dept: '', title: '',
    phone: '', phone2: '', mobile: '', homePhone: '', otherPhone: '',
    email: '', email2: '',
    notes: '',
    _raw: raw,
  };

  for (const [csvField, key] of Object.entries(FIELD_MAP)) {
    if (raw[csvField]) {
      // For phone fields keep only the first non-empty value encountered
      if (['phone', 'phone2', 'mobile', 'homePhone', 'otherPhone'].includes(key)) {
        if (!contact[key]) contact[key] = raw[csvField];
      } else {
        contact[key] = raw[csvField];
      }
    }
  }

  // Build display name if missing
  if (!contact.display) {
    contact.display = [contact.first, contact.last].filter(Boolean).join(' ');
  }
  if (!contact.first && !contact.last && contact.display) {
    const parts = contact.display.split(' ');
    contact.first = parts[0] || '';
    contact.last = parts.slice(1).join(' ');
  }

  // Collect all phone numbers for searching
  contact._phones = [contact.phone, contact.phone2, contact.mobile, contact.homePhone, contact.otherPhone]
    .filter(Boolean);

  // Primary phone for display
  contact._primaryPhone = contact.phone || contact.mobile || contact.homePhone || contact._phones[0] || '';

  return contact;
}

/* ═══════════════════════════════════════════════════════════════
   Filtering & Sorting
   ═══════════════════════════════════════════════════════════════ */

function getFilterValues() {
  return {
    org:   document.getElementById('search-org').value.trim().toLowerCase(),
    phone: document.getElementById('search-phone').value.trim().replace(/\D/g, ''),
    name:  document.getElementById('search-name').value.trim().toLowerCase(),
    sort:  document.getElementById('sort-select').value,
  };
}

function filterContacts(contacts, { org, phone, name }) {
  return contacts.filter(c => {
    if (org && !c.org.toLowerCase().includes(org)) return false;

    if (phone) {
      const digits = c._phones.map(p => p.replace(/\D/g, ''));
      if (!digits.some(d => d.includes(phone))) return false;
    }

    if (name) {
      const full = `${c.first} ${c.last} ${c.display}`.toLowerCase();
      if (!full.includes(name)) return false;
    }

    return true;
  });
}

function sortContacts(contacts, sortKey) {
  return [...contacts].sort((a, b) => {
    switch (sortKey) {
      case 'org':   return cmp(a.org, b.org) || cmp(a.last, b.last);
      case 'last':  return cmp(a.last, b.last) || cmp(a.first, b.first);
      case 'first': return cmp(a.first, b.first) || cmp(a.last, b.last);
      default:      return 0;
    }
  });
}

function cmp(a, b) {
  return a.toLowerCase().localeCompare(b.toLowerCase());
}

/* ═══════════════════════════════════════════════════════════════
   Rendering
   ═══════════════════════════════════════════════════════════════ */

/** Palette for org tags — cycles through CSS custom properties */
const TAG_COLORS = ['var(--tag-0)', 'var(--tag-1)', 'var(--tag-2)', 'var(--tag-3)', 'var(--tag-4)', 'var(--tag-5)'];
const orgColorMap = new Map();
let colorIndex = 0;

function getOrgColor(org) {
  const key = org.toUpperCase();
  if (!orgColorMap.has(key)) {
    orgColorMap.set(key, TAG_COLORS[colorIndex % TAG_COLORS.length]);
    colorIndex++;
  }
  return orgColorMap.get(key);
}

/** Derive initials from contact */
function initials(c) {
  const f = c.first ? c.first[0] : '';
  const l = c.last  ? c.last[0]  : '';
  return (f + l).toUpperCase() || (c.display ? c.display[0].toUpperCase() : '?');
}

/** Wrap search term in <mark> for visual highlight */
function highlight(text, term) {
  if (!term || !text) return escHtml(text);
  const escaped = term.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const re = new RegExp(`(${escaped})`, 'gi');
  return escHtml(text).replace(re, '<mark>$1</mark>');
}

function escHtml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

/** Group contacts by org name */
function groupByOrg(contacts) {
  const map = new Map();
  for (const c of contacts) {
    const key = c.org || '(No Organization)';
    if (!map.has(key)) map.set(key, []);
    map.get(key).push(c);
  }
  return map;
}

/* ── Table rendering ─────────────────────────────────────────────── */
function renderTable(contacts, filters) {
  const grouped = groupByOrg(contacts);
  const fragment = document.createDocumentFragment();

  for (const [org, members] of grouped) {
    const section = document.createElement('section');
    section.className = 'org-group';
    section.setAttribute('aria-label', `Organization: ${org}`);

    const color = getOrgColor(org);
    section.innerHTML = `
      <header class="org-group-header">
        <span class="org-tag" style="background:${color}" aria-label="Organisation">${escHtml(org)}</span>
        <span class="org-count">${members.length} contact${members.length !== 1 ? 's' : ''}</span>
      </header>
    `;

    const wrapper = document.createElement('div');
    wrapper.className = 'contacts-table-wrapper';

    const table = document.createElement('table');
    table.className = 'contacts-table';
    table.setAttribute('aria-label', `Contacts in ${org}`);

    table.innerHTML = `
      <thead>
        <tr>
          <th scope="col">Name</th>
          <th scope="col">Title</th>
          <th scope="col">Department</th>
          <th scope="col" class="col-phone">Phone</th>
          <th scope="col" class="col-email">Email</th>
        </tr>
      </thead>
    `;

    const tbody = document.createElement('tbody');
    for (const c of members) {
      const tr = document.createElement('tr');
      const color2 = getOrgColor(c.org || c.display);

      const phoneDisplay = c._primaryPhone
        ? `<a href="tel:${escHtml(c._primaryPhone)}" aria-label="Call ${escHtml(c.display)}">${highlight(c._primaryPhone, filters.phone ? formatPhoneSearch(filters.phone) : '')}</a>`
        : '<span aria-label="No phone">—</span>';

      const emailDisplay = c.email
        ? `<a href="mailto:${escHtml(c.email)}">${highlight(c.email, filters.name)}</a>`
        : '<span aria-label="No email">—</span>';

      tr.innerHTML = `
        <td>
          <div class="avatar-cell">
            <span class="avatar" style="background:${color2}" aria-hidden="true">${escHtml(initials(c))}</span>
            <span>${highlight(c.display || `${c.first} ${c.last}`, filters.name)}</span>
          </div>
        </td>
        <td>${highlight(c.title, filters.name)}</td>
        <td>${highlight(c.dept, filters.org)}</td>
        <td class="col-phone">${phoneDisplay}</td>
        <td class="col-email">${emailDisplay}</td>
      `;
      tbody.appendChild(tr);
    }

    table.appendChild(tbody);
    wrapper.appendChild(table);
    section.appendChild(wrapper);
    fragment.appendChild(section);
  }

  return fragment;
}

/* ── Card rendering ──────────────────────────────────────────────── */
function renderCards(contacts, filters) {
  const grouped = groupByOrg(contacts);
  const fragment = document.createDocumentFragment();

  for (const [org, members] of grouped) {
    const section = document.createElement('section');
    section.className = 'org-group';
    section.setAttribute('aria-label', `Organization: ${org}`);

    const color = getOrgColor(org);
    section.innerHTML = `
      <header class="org-group-header">
        <span class="org-tag" style="background:${color}">${escHtml(org)}</span>
        <span class="org-count">${members.length} contact${members.length !== 1 ? 's' : ''}</span>
      </header>
    `;

    const grid = document.createElement('div');
    grid.className = 'cards-grid';

    for (const c of members) {
      const card = document.createElement('article');
      card.className = 'contact-card';
      card.setAttribute('aria-label', `Contact: ${c.display}`);

      const color2 = getOrgColor(c.org || c.display);

      const phoneLinks = c._phones.map(p =>
        `<div class="contact-card-detail">
          <svg aria-hidden="true" focusable="false" viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2">
            <path d="M22 16.92v3a2 2 0 0 1-2.18 2A19.79 19.79 0 0 1 3.08 4.18 2 2 0 0 1 5.09 2h3a2 2 0 0 1 2 1.72c.127.96.361 1.903.7 2.81a2 2 0 0 1-.45 2.11L9.09 9.91a16 16 0 0 0 6 6l1.27-1.27a2 2 0 0 1 2.11-.45c.907.339 1.85.573 2.81.7A2 2 0 0 1 22 16.92z"/>
          </svg>
          <a href="tel:${escHtml(p)}">${highlight(p, filters.phone ? formatPhoneSearch(filters.phone) : '')}</a>
        </div>`
      ).join('');

      const emailHtml = c.email
        ? `<div class="contact-card-detail">
            <svg aria-hidden="true" focusable="false" viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2">
              <path d="M4 4h16c1.1 0 2 .9 2 2v12c0 1.1-.9 2-2 2H4c-1.1 0-2-.9-2-2V6c0-1.1.9-2 2-2z"/><polyline points="22,6 12,13 2,6"/>
            </svg>
            <a href="mailto:${escHtml(c.email)}">${highlight(c.email, filters.name)}</a>
          </div>`
        : '';

      const titleHtml = c.title
        ? `<div class="contact-card-detail">
            <svg aria-hidden="true" focusable="false" viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2">
              <rect x="2" y="7" width="20" height="14" rx="2"/><path d="M16 7V5a2 2 0 0 0-4 0v2"/>
            </svg>
            <span>${highlight(c.title, filters.name)}</span>
          </div>`
        : '';

      card.innerHTML = `
        <div class="avatar-cell">
          <span class="avatar" style="background:${color2}" aria-hidden="true">${escHtml(initials(c))}</span>
          <div>
            <div class="contact-card-name">${highlight(c.display || `${c.first} ${c.last}`, filters.name)}</div>
            <span class="contact-card-org org-tag" style="background:${color};font-size:0.68rem;padding:0.15rem 0.5rem;">${escHtml(org)}</span>
          </div>
        </div>
        ${titleHtml}
        ${phoneLinks}
        ${emailHtml}
      `;

      grid.appendChild(card);
    }

    section.appendChild(grid);
    fragment.appendChild(section);
  }

  return fragment;
}

/* Helper: convert stripped digits back to a loose phone search string */
function formatPhoneSearch(digits) {
  return digits; // highlight by digits isn't ideal but avoids false-negative misses
}

/* ── Main render ─────────────────────────────────────────────────── */
function render() {
  const filters = getFilterValues();
  const filtered = filterContacts(allContacts, filters);
  const sorted   = sortContacts(filtered, filters.sort);

  const container = document.getElementById('results-container');
  const countEl   = document.getElementById('result-count');

  container.innerHTML = '';

  countEl.textContent = sorted.length
    ? `${sorted.length} of ${allContacts.length}`
    : '';

  if (sorted.length === 0) {
    const msg = document.createElement('p');
    msg.className = 'empty-state';
    msg.textContent = allContacts.length
      ? 'No contacts match the current filters.'
      : 'Import contacts above to get started.';
    container.appendChild(msg);
    return;
  }

  const fragment = viewMode === 'table'
    ? renderTable(sorted, filters)
    : renderCards(sorted, filters);

  container.appendChild(fragment);
}

/* ═══════════════════════════════════════════════════════════════
   Import handlers
   ═══════════════════════════════════════════════════════════════ */

function showStatus(type, message) {
  const el = document.getElementById('import-status');
  el.innerHTML = `<div class="alert alert-${type}" role="alert">${message}</div>`;
}

function loadCSVText(text, sourceName) {
  try {
    const { rows } = parseCSV(text);
    allContacts = rows.map(normaliseContact);
    orgColorMap.clear();
    colorIndex = 0;
    showStatus('success', `✓ Loaded <strong>${allContacts.length}</strong> contact${allContacts.length !== 1 ? 's' : ''} from ${escHtml(sourceName)}.`);
    render();
  } catch (err) {
    showStatus('error', `✗ Failed to parse CSV: ${escHtml(err.message)}`);
  }
}

/* ── File upload ─────────────────────────────────────────────────── */
document.getElementById('csv-file').addEventListener('change', function () {
  const file = this.files[0];
  if (!file) return;

  if (!file.name.toLowerCase().endsWith('.csv') && file.type !== 'text/csv') {
    showStatus('error', '✗ Please upload a .csv file.');
    return;
  }

  const reader = new FileReader();
  reader.onload = e => loadCSVText(e.target.result, file.name);
  reader.onerror = () => showStatus('error', '✗ Could not read the file.');
  reader.readAsText(file, 'utf-8');
});

/* ── Load button ─────────────────────────────────────────────────── */
document.getElementById('load-btn').addEventListener('click', () => {
  const text = document.getElementById('csv-paste').value.trim();
  if (!text) {
    showStatus('error', '✗ Please paste CSV data or upload a file first.');
    return;
  }
  loadCSVText(text, 'pasted data');
});

/* ── Sample data ─────────────────────────────────────────────────── */
document.getElementById('sample-btn').addEventListener('click', () => {
  document.getElementById('csv-paste').value = SAMPLE_CSV;
  loadCSVText(SAMPLE_CSV, 'sample data');
});

/* ── Clear ───────────────────────────────────────────────────────── */
document.getElementById('clear-btn').addEventListener('click', () => {
  allContacts = [];
  orgColorMap.clear();
  colorIndex = 0;
  document.getElementById('csv-paste').value = '';
  document.getElementById('csv-file').value = '';
  document.getElementById('import-status').innerHTML = '';
  ['search-org', 'search-phone', 'search-name'].forEach(id => {
    document.getElementById(id).value = '';
  });
  render();
});

/* ── Reset filters ───────────────────────────────────────────────── */
document.getElementById('reset-btn').addEventListener('click', () => {
  ['search-org', 'search-phone', 'search-name'].forEach(id => {
    document.getElementById(id).value = '';
  });
  document.getElementById('sort-select').value = 'org';
  render();
});

/* ── Live filter on input ─────────────────────────────────────────── */
['search-org', 'search-phone', 'search-name', 'sort-select'].forEach(id => {
  document.getElementById(id).addEventListener('input', render);
});

/* ── View toggle ─────────────────────────────────────────────────── */
document.getElementById('view-table').addEventListener('click', function () {
  viewMode = 'table';
  this.setAttribute('aria-pressed', 'true');
  this.classList.add('active');
  const cardsBtn = document.getElementById('view-cards');
  cardsBtn.setAttribute('aria-pressed', 'false');
  cardsBtn.classList.remove('active');
  render();
});

document.getElementById('view-cards').addEventListener('click', function () {
  viewMode = 'cards';
  this.setAttribute('aria-pressed', 'true');
  this.classList.add('active');
  const tableBtn = document.getElementById('view-table');
  tableBtn.setAttribute('aria-pressed', 'false');
  tableBtn.classList.remove('active');
  render();
});

/* ── Initial render ──────────────────────────────────────────────── */
render();
