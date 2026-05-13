/**
 * Google Sheets → Pipedrive two-way sync engine.
 *
 * Reads every row from the FSJ Contacts sheet, creates or updates a matching
 * Pipedrive person, applies the correct label/tag, and writes the Pipedrive
 * person ID back to the sheet so future runs can do fast updates.
 *
 * Tag mapping (Notes column → Pipedrive label):
 *   not interested       → Not Interested
 *   vm                   → VM (Voicemail)
 *   do not call          → Do Not Call
 *   not the right person → Not the Right Person
 *   warm leads           → Warm Leads
 */

import { google } from 'googleapis';
import { readFileSync } from 'fs';
import { dirname, join } from 'path';
import { fileURLToPath } from 'url';
import dotenv from 'dotenv';
import {
  ensureLabels,
  findPersonByEmail,
  createPerson,
  updatePerson,
  addNote,
  getPersonNotes,
  getPersonCallActivities,
} from './pipedrive.js';
import { Resend } from 'resend';

const __dirname = dirname(fileURLToPath(import.meta.url));
const BROCHURE_PATH = join(__dirname, 'assets', 'fsj-brochure.png');

dotenv.config();

// ── Configuration ───────────────────────────────────────

// Multiple sheet sources to sync from
const SHEET_SOURCES = [
  {
    id: process.env.GSHEET_CONTACTS_ID || '1KK51iAzUl-U_YN28DnwAGd6IeauDv7sfywVKH6o79mc',
    tab: process.env.GSHEET_CONTACTS_TAB || 'LEADS',
    name: 'Metro Area FSJ Contacts',
  },
  {
    id: process.env.GSHEET_CONTACTS_ID_2 || '1bMPyW6yEzFQkKtib5RQbCFx-6dqF9LgaBiFDPR1-UWo',
    tab: process.env.GSHEET_CONTACTS_TAB_2 || 'CALL BACKS',
    name: 'FSJ Call Backs',
  },
];



// The tags we need on Pipedrive
const REQUIRED_TAGS = [
  'Not Interested',
  'VM (Voicemail)',
  'Do Not Call',
  'Not the Right Person',
  'Warm Leads',
  'Send Email',
];

// Map sheet Notes values → Pipedrive label names (case-insensitive)
const TAG_MAP = {
  'not interested': 'Not Interested',
  'vm': 'VM (Voicemail)',
  'do not call': 'Do Not Call',
  'not the right person': 'Not the Right Person',
  'warm leads': 'Warm Leads',
  'warm lead': 'Warm Leads',
  'send email': 'Send Email',
};

// Notes values that trigger an automatic email
const EMAIL_TRIGGER_TAGS = ['send email'];

// Column letter → 0-based index helper
function colIndex(letter) {
  let idx = 0;
  for (const ch of letter.toUpperCase()) {
    idx = idx * 26 + (ch.charCodeAt(0) - 64);
  }
  return idx - 1;
}

// 0-based index → column letter helper
function colLetter(idx) {
  let letter = '';
  let n = idx + 1;
  while (n > 0) {
    n--;
    letter = String.fromCharCode(65 + (n % 26)) + letter;
    n = Math.floor(n / 26);
  }
  return letter;
}

// Fixed column positions for the primary LEADS sheet.
const COL = {
  FIRST_NAME: colIndex('A'),  // 0
  LAST_NAME: colIndex('B'),   // 1
  INDUSTRY: colIndex('I'),    // 8
  CITY: colIndex('K'),        // 10
  COMPANY: colIndex('M'),     // 12
  EMAIL: colIndex('N'),       // 13
  PHONE: colIndex('O'),       // 14
  CALLED: colIndex('R'),      // 17
  ANSWERED: colIndex('S'),    // 18
  VOICEMAIL: colIndex('T'),   // 19
  DATE: colIndex('U'),        // 20
  NOTES: colIndex('V'),       // 21
  SENT_EMAIL: colIndex('W'),  // 22
  PIPEDRIVE_ID: colIndex('X'),// 23
};

/**
 * Dynamically detect column positions from a header row.
 * Matches common variations of field names.
 */
function detectColumns(headerRow) {
  const map = {};
  const lowerHeaders = headerRow.map((h) => (h || '').toString().trim().toLowerCase());

  const matchers = {
    FIRST_NAME: ['first name', 'firstname'],
    LAST_NAME: ['last name', 'lastname'],
    INDUSTRY: ['industry'],
    CITY: ['city', 'person city'],
    COMPANY: ['company', 'company address'],
    EMAIL: ['email', 'email address', 'email addresses'],
    PHONE: ['phone', 'phone (mobile)', 'phone number', 'phone number '],
    CALLED: ['called'],
    ANSWERED: ['answered'],
    VOICEMAIL: ['left voicemail', 'voicemail'],
    DATE: ['date'],
    NOTES: ['notes', 'notes '],
    SENT_EMAIL: ['sent email'],
    EMAIL_STEP: ['email step'],
    FIRST_EMAIL_DATE: ['first email date'],
    PIPEDRIVE_ID: ['pipedrive id'],
    TITLE: ['title', 'title '],
    ADDRESS: ['address', 'company address'],
  };

  for (const [field, variants] of Object.entries(matchers)) {
    const idx = lowerHeaders.findIndex((h) => variants.includes(h));
    if (idx >= 0) map[field] = idx;
  }

  return map;
}

// ── Google Sheets auth ──────────────────────────────────

async function getSheetsClient() {
  const keyPath = process.env.GOOGLE_SERVICE_ACCOUNT_KEY_PATH;
  if (!keyPath) throw new Error('Missing GOOGLE_SERVICE_ACCOUNT_KEY_PATH');

  const auth = new google.auth.GoogleAuth({
    keyFile: keyPath,
    scopes: ['https://www.googleapis.com/auth/spreadsheets'],
  });
  return google.sheets({ version: 'v4', auth });
}

// ── Read helpers ────────────────────────────────────────

function cell(row, idx) {
  if (idx === undefined || idx === null) return '';
  return (row[idx] ?? '').toString().trim();
}

/**
 * Read contacts from a given sheet source.
 * Uses dynamic column detection via header row.
 */
async function readSheetSource(sheets, source) {
  const { id, tab, name } = source;
  const range = `'${tab}'!A1:Z500`;
  console.log(`📊 Fetching contacts from "${name}" (${tab})`);

  const res = await sheets.spreadsheets.values.get({
    spreadsheetId: id,
    range,
  });

  const rows = res.data.values;
  if (!rows || rows.length < 2) {
    console.warn(`  ⚠️  Sheet "${name}" returned 0 data rows.`);
    return { contacts: [], cols: null, headerRow: null };
  }

  // Detect columns from header row
  const headerRow = rows[0];
  const cols = detectColumns(headerRow);

  // Auto-assign missing tracking columns at end of header
  let nextCol = headerRow.length;
  if (cols.SENT_EMAIL === undefined) {
    cols.SENT_EMAIL = nextCol++;
  }
  if (cols.EMAIL_STEP === undefined) {
    cols.EMAIL_STEP = nextCol++;
  }
  if (cols.FIRST_EMAIL_DATE === undefined) {
    cols.FIRST_EMAIL_DATE = nextCol++;
  }
  if (cols.PIPEDRIVE_ID === undefined) {
    cols.PIPEDRIVE_ID = nextCol++;
  }

  const contacts = [];
  for (let i = 1; i < rows.length; i++) {
    const row = rows[i];
    const firstName = cell(row, cols.FIRST_NAME);
    const lastName = cell(row, cols.LAST_NAME);
    if (!firstName && !lastName) continue; // skip empty rows

    contacts.push({
      rowIndex: i + 1, // 1-based sheet row
      firstName,
      lastName,
      industry: cell(row, cols.INDUSTRY),
      city: cell(row, cols.CITY),
      company: cell(row, cols.COMPANY),
      email: cell(row, cols.EMAIL),
      phone: cell(row, cols.PHONE),
      called: cell(row, cols.CALLED),
      answered: cell(row, cols.ANSWERED),
      voicemail: cell(row, cols.VOICEMAIL),
      date: cell(row, cols.DATE),
      notes: cell(row, cols.NOTES),
      sentEmail: cell(row, cols.SENT_EMAIL),
      emailStep: cell(row, cols.EMAIL_STEP),
      firstEmailDate: cell(row, cols.FIRST_EMAIL_DATE),
      pipedriveId: cell(row, cols.PIPEDRIVE_ID),
      // Source metadata for write-back
      _sheetId: id,
      _sheetTab: tab,
      _cols: cols,
    });
  }

  console.log(`  ✅ Read ${contacts.length} contacts from "${name}"`);
  return { contacts, cols, headerRow };
}

// ── Write Pipedrive ID back to sheet ────────────────────

async function writePipedriveIds(sheets, updates) {
  if (updates.length === 0) return;

  // Group updates by sheet ID
  const grouped = {};
  for (const u of updates) {
    const key = u.sheetId;
    if (!grouped[key]) grouped[key] = [];
    grouped[key].push(u);
  }

  for (const [sheetId, items] of Object.entries(grouped)) {
    const data = items.map(({ sheetTab, colIdx, rowIndex, pipedriveId }) => ({
      range: `'${sheetTab}'!${colLetter(colIdx)}${rowIndex}`,
      values: [[String(pipedriveId)]],
    }));

    await sheets.spreadsheets.values.batchUpdate({
      spreadsheetId: sheetId,
      requestBody: { valueInputOption: 'RAW', data },
    });
    console.log(`  📝 Wrote ${items.length} Pipedrive IDs to sheet ${sheetId}`);
  }
}

// ── Build Pipedrive note body from sheet fields ─────────

function buildNoteHtml(contact) {
  const parts = [];
  if (contact.industry) parts.push(`Industry: ${contact.industry}`);
  if (contact.company) parts.push(`Company: ${contact.company}`);
  if (contact.city) parts.push(`City: ${contact.city}`);
  if (contact.called === 'TRUE') parts.push('Called: Yes');
  if (contact.answered && contact.answered !== 'Select')
    parts.push(`Answered: ${contact.answered}`);
  if (contact.voicemail && contact.voicemail !== 'Select')
    parts.push(`Left Voicemail: ${contact.voicemail}`);
  if (contact.date) parts.push(`Date: ${contact.date}`);
  if (contact.sentEmail && contact.sentEmail !== 'No')
    parts.push(`Sent Email: ${contact.sentEmail}`);
  // If the Notes value isn't one of our known tags, include it as free-text
  const noteTag = contact.notes.toLowerCase();
  if (contact.notes && !TAG_MAP[noteTag]) {
    parts.push(`Notes: ${contact.notes}`);
  }
  if (parts.length === 0) return null;
  return `<b>Sheet sync:</b><br>${parts.join('<br>')}`;
}

// ── Auto-email sender ───────────────────────────────────

const FSJ_FROM = process.env.FSJ_EMAIL_FROM || 'support.firstservice@expressjanitors.com';
const CALENDLY_LINK = 'https://calendly.com/ryan-firstservicejanitorial/30min';

async function sendAutoEmail(contact) {
  const apiKey = process.env.RESEND_API_KEY;

  if (!apiKey) {
    console.warn('  ⚠️  Skipping auto-email — missing RESEND_API_KEY');
    return false;
  }
  if (!contact.email) {
    console.warn(`  ⚠️  Skipping auto-email for ${contact.firstName} — no email address`);
    return false;
  }

  const resend = new Resend(apiKey);
  const name = contact.firstName || 'there';

  // Load brochure attachment
  let attachments = [];
  try {
    const brochureContent = readFileSync(BROCHURE_PATH);
    attachments = [{
      filename: 'First-Service-Janitorial-Services.png',
      content: brochureContent,
    }];
  } catch (err) {
    console.warn('  ⚠️  Brochure attachment not found, sending without it');
  }

  const subject = 'Quick next steps for your Janitorial Cleaning from First Service Janitorial';

  const html = `<p>Hi ${name},</p>

<p>I'd love to catch up and hear about your priorities for this year and see how we can collaborate to make them happen.</p>

<p>We offer a comprehensive range of janitorial services, including nightly, daily, weekly, monthly and specialized cleaning options such as window cleaning, carpet cleaning and upholstery cleaning, deep cleaning, hard surface floors, power washing, office cleaning, bathroom and kitchen cleaning, stripping and washing, etc.</p>

<p>We are confident that we have the right solution to keep your facility pristine. The complete set of services that we can offer is attached to this email for your detailed review.</p>

<p><strong>Next Step: Schedule Your Appointment</strong></p>

<p>To provide you with an accurate, transparent, and cost-effective proposal, our Expert Estimator is available in your area for a no-obligation facility assessment.<br>
Please use the Calendly link below to schedule your appointment, or reply with your availability.</p>

<p><a href="${CALENDLY_LINK}" style="display:inline-block;padding:12px 24px;background:#0066cc;color:#ffffff;text-decoration:none;border-radius:6px;font-weight:bold;">CLICK ME TO SET AN APPOINTMENT</a></p>

<p>Thank you and we look forward to serving you.</p>

<p>--<br><br>
Customer Service Team<br>
<strong>First Service Janitorial</strong><br><br>
<em>Speed. Service. Professionalism</em><br>
Tel: (614) 806-0233 | (408) 668-1353</p>`;

  const text = `Hi ${name},

I'd love to catch up and hear about your priorities for this year and see how we can collaborate to make them happen.

We offer a comprehensive range of janitorial services, including nightly, daily, weekly, monthly and specialized cleaning options such as window cleaning, carpet cleaning and upholstery cleaning, deep cleaning, hard surface floors, power washing, office cleaning, bathroom and kitchen cleaning, stripping and washing, etc.

We are confident that we have the right solution to keep your facility pristine. The complete set of services that we can offer is attached to this email for your detailed review.

Next Step: Schedule Your Appointment

To provide you with an accurate, transparent, and cost-effective proposal, our Expert Estimator is available in your area for a no-obligation facility assessment.
Please use the Calendly link below to schedule your appointment, or reply with your availability.

CLICK ME TO SET AN APPOINTMENT: ${CALENDLY_LINK}

Thank you and we look forward to serving you.

--

Customer Service Team
First Service Janitorial

Speed. Service. Professionalism
Tel: (614) 806-0233 | (408) 668-1353`;

  const { data, error } = await resend.emails.send({
    from: FSJ_FROM,
    to: [contact.email],
    subject,
    html,
    text,
    attachments,
  });

  if (error) {
    console.error(`  ❌ Auto-email failed for ${contact.email}: ${JSON.stringify(error)}`);
    return false;
  }
  console.log(`  📧 Auto-email sent to ${contact.email}`);
  return true;
}

// ── Follow-up email sequence ────────────────────────────

const FOLLOW_UP_SCHEDULE = [
  { step: 2, daysAfter: 7, label: '1-week follow-up' },
  { step: 3, daysAfter: 21, label: '3-week follow-up' },
  { step: 4, daysAfter: 30, label: '1-month follow-up' },
];

function getFollowUpTemplate(step, name) {
  const signature = `<p>--<br><br>
Customer Service Team<br>
<strong>First Service Janitorial</strong><br><br>
<em>Speed. Service. Professionalism</em><br>
Tel: (614) 806-0233 | (408) 668-1353</p>`;

  const textSignature = `--\n\nCustomer Service Team\nFirst Service Janitorial\n\nSpeed. Service. Professionalism\nTel: (614) 806-0233 | (408) 668-1353`;

  if (step === 2) {
    // 1-week follow-up — gentle check-in
    return {
      subject: 'Following up — First Service Janitorial',
      html: `<p>Hi ${name},</p>

<p>I wanted to follow up on my previous email. I understand things get busy, so I just wanted to make sure this didn't slip through the cracks.</p>

<p>We'd love the opportunity to show you how First Service Janitorial can keep your facility spotless while saving you time and money. Our clients consistently tell us they wish they'd made the switch sooner.</p>

<p><strong>Here's what makes us different:</strong></p>
<ul>
<li>Fully trained, insured, and background-checked teams</li>
<li>Customized cleaning programs built around YOUR schedule</li>
<li>Health-focused sanitization using industry best practices</li>
</ul>

<p>I'd love to set up a quick, no-obligation walkthrough of your facility to put together a custom proposal.</p>

<p><a href="${CALENDLY_LINK}" style="display:inline-block;padding:12px 24px;background:#0066cc;color:#ffffff;text-decoration:none;border-radius:6px;font-weight:bold;">SCHEDULE A FREE ASSESSMENT</a></p>

<p>Looking forward to hearing from you!</p>

${signature}`,
      text: `Hi ${name},

I wanted to follow up on my previous email. I understand things get busy, so I just wanted to make sure this didn't slip through the cracks.

We'd love the opportunity to show you how First Service Janitorial can keep your facility spotless while saving you time and money. Our clients consistently tell us they wish they'd made the switch sooner.

Here's what makes us different:
- Fully trained, insured, and background-checked teams
- Customized cleaning programs built around YOUR schedule
- Health-focused sanitization using industry best practices

I'd love to set up a quick, no-obligation walkthrough of your facility to put together a custom proposal.

SCHEDULE A FREE ASSESSMENT: ${CALENDLY_LINK}

Looking forward to hearing from you!

${textSignature}`,
    };
  }

  if (step === 3) {
    // 3-week follow-up — social proof / value angle
    return {
      subject: 'A cleaner facility is just one call away — First Service Janitorial',
      html: `<p>Hi ${name},</p>

<p>I hope you're doing well! I'm reaching out one more time because I truly believe we can make a difference for your facility.</p>

<p>We currently serve schools, medical offices, churches, gyms, restaurants, and office buildings across the area — and the feedback has been incredible. Our clients love that we handle everything so they can focus on what matters most: running their business.</p>

<p><strong>A few quick wins we deliver:</strong></p>
<ul>
<li>Nightly, daily, or weekly cleaning — whatever fits your needs</li>
<li>Specialized services: carpet cleaning, power washing, window cleaning, hard floor care</li>
<li>Transparent pricing with no hidden fees</li>
<li>Fast response times when you need us most</li>
</ul>

<p>Let's set up a 15-minute call or a quick walkthrough — totally free, no pressure.</p>

<p><a href="${CALENDLY_LINK}" style="display:inline-block;padding:12px 24px;background:#0066cc;color:#ffffff;text-decoration:none;border-radius:6px;font-weight:bold;">BOOK YOUR FREE WALKTHROUGH</a></p>

<p>Thank you for your time — I hope to connect soon!</p>

${signature}`,
      text: `Hi ${name},

I hope you're doing well! I'm reaching out one more time because I truly believe we can make a difference for your facility.

We currently serve schools, medical offices, churches, gyms, restaurants, and office buildings across the area — and the feedback has been incredible. Our clients love that we handle everything so they can focus on what matters most: running their business.

A few quick wins we deliver:
- Nightly, daily, or weekly cleaning — whatever fits your needs
- Specialized services: carpet cleaning, power washing, window cleaning, hard floor care
- Transparent pricing with no hidden fees
- Fast response times when you need us most

Let's set up a 15-minute call or a quick walkthrough — totally free, no pressure.

BOOK YOUR FREE WALKTHROUGH: ${CALENDLY_LINK}

Thank you for your time — I hope to connect soon!

${textSignature}`,
    };
  }

  if (step === 4) {
    // 1-month follow-up — final touch / urgency
    return {
      subject: 'Last follow-up — let us earn your business | First Service Janitorial',
      html: `<p>Hi ${name},</p>

<p>I don't want to be a bother, so this will be my last follow-up for now.</p>

<p>If janitorial services aren't a priority right now, I completely understand. But if the timing is ever right, we'll be here — ready to deliver the same reliable, professional cleaning that dozens of businesses in your area already count on.</p>

<p><strong>Quick reminder of what we offer:</strong></p>
<ul>
<li>Full-spectrum janitorial: offices, restrooms, kitchens, common areas</li>
<li>Deep cleaning & specialty services: carpets, tile & grout, windows, power washing</li>
<li>Flexible scheduling: nightly, daily, weekly, or monthly</li>
<li>One-time cleans available too (move-in/out, post-construction, seasonal deep clean)</li>
</ul>

<p>If you'd like a free, no-obligation quote — just reply to this email or click below. We'll have an estimate to you within 24 hours of the walkthrough.</p>

<p><a href="${CALENDLY_LINK}" style="display:inline-block;padding:12px 24px;background:#0066cc;color:#ffffff;text-decoration:none;border-radius:6px;font-weight:bold;">GET YOUR FREE QUOTE</a></p>

<p>Wishing you all the best — and a sparkling clean facility when you're ready!</p>

${signature}`,
      text: `Hi ${name},

I don't want to be a bother, so this will be my last follow-up for now.

If janitorial services aren't a priority right now, I completely understand. But if the timing is ever right, we'll be here — ready to deliver the same reliable, professional cleaning that dozens of businesses in your area already count on.

Quick reminder of what we offer:
- Full-spectrum janitorial: offices, restrooms, kitchens, common areas
- Deep cleaning & specialty services: carpets, tile & grout, windows, power washing
- Flexible scheduling: nightly, daily, weekly, or monthly
- One-time cleans available too (move-in/out, post-construction, seasonal deep clean)

If you'd like a free, no-obligation quote — just reply to this email or click below. We'll have an estimate to you within 24 hours of the walkthrough.

GET YOUR FREE QUOTE: ${CALENDLY_LINK}

Wishing you all the best — and a sparkling clean facility when you're ready!

${textSignature}`,
    };
  }

  return null;
}

/**
 * Send a follow-up email for the given step.
 */
async function sendFollowUpEmail(contact, step) {
  const apiKey = process.env.RESEND_API_KEY;
  if (!apiKey || !contact.email) return false;

  const resend = new Resend(apiKey);
  const name = contact.firstName || 'there';
  const template = getFollowUpTemplate(step, name);
  if (!template) return false;

  // Attach brochure on step 3 (3-week follow-up)
  let attachments = [];
  if (step === 3) {
    try {
      const brochureContent = readFileSync(BROCHURE_PATH);
      attachments = [{
        filename: 'First-Service-Janitorial-Services.png',
        content: brochureContent,
      }];
    } catch (err) {
      // send without attachment
    }
  }

  const { data, error } = await resend.emails.send({
    from: FSJ_FROM,
    to: [contact.email],
    subject: template.subject,
    html: template.html,
    text: template.text,
    attachments,
  });

  if (error) {
    console.error(`  ❌ Follow-up step ${step} failed for ${contact.email}: ${JSON.stringify(error)}`);
    return false;
  }
  console.log(`  📧 Follow-up #${step - 1} sent to ${contact.email}`);
  return true;
}

/**
 * Process follow-up emails for contacts who already received the initial email.
 * Checks days elapsed since first email date and sends the next step if due.
 */
async function processFollowUps(sheets, allContacts) {
  console.log('\n📬 Processing follow-up email sequence...');
  const now = new Date();
  let followUpsSent = 0;
  const sheetUpdates = []; // { sheetId, range, values }

  for (const contact of allContacts) {
    // Only process contacts who have received at least the first email
    if (contact.sentEmail !== 'Yes') continue;
    if (!contact.firstEmailDate) continue;
    if (!contact.email) continue;

    const firstDate = new Date(contact.firstEmailDate);
    if (isNaN(firstDate.getTime())) continue;

    const daysSinceFirst = Math.floor((now - firstDate) / (1000 * 60 * 60 * 24));
    const currentStep = parseInt(contact.emailStep, 10) || 1;

    // Find the next step that's due
    for (const { step, daysAfter, label } of FOLLOW_UP_SCHEDULE) {
      if (currentStep >= step) continue; // already sent this step
      if (daysSinceFirst < daysAfter) break; // not time yet

      const sent = await sendFollowUpEmail(contact, step);
      if (sent) {
        followUpsSent++;
        const cols = contact._cols;
        const sheetId = contact._sheetId;
        const sheetTab = contact._sheetTab;

        sheetUpdates.push({
          sheetId,
          range: `'${sheetTab}'!${colLetter(cols.EMAIL_STEP)}${contact.rowIndex}`,
          values: [[String(step)]],
        });

        console.log(`    → ${contact.firstName} ${contact.lastName}: ${label} (day ${daysSinceFirst})`);
      }
      break; // only send one step per sync run
    }

    await new Promise((r) => setTimeout(r, 200));
  }

  // Batch write step updates
  if (sheetUpdates.length > 0) {
    const grouped = {};
    for (const u of sheetUpdates) {
      if (!grouped[u.sheetId]) grouped[u.sheetId] = [];
      grouped[u.sheetId].push({ range: u.range, values: u.values });
    }
    for (const [sheetId, data] of Object.entries(grouped)) {
      await sheets.spreadsheets.values.batchUpdate({
        spreadsheetId: sheetId,
        requestBody: { valueInputOption: 'RAW', data },
      });
    }
  }

  if (followUpsSent > 0) {
    console.log(`  ✅ Sent ${followUpsSent} follow-up emails`);
  } else {
    console.log('  ℹ️  No follow-ups due right now');
  }

  return followUpsSent;
}

// ── Call timestamp sync (Pipedrive → Sheet) ─────────────

async function syncCallTimestamps(sheets, contacts) {
  console.log('\n📞 Syncing call timestamps from Pipedrive → Sheet...');

  // Group by sheet for batch updates
  const updatesBySheet = {};
  let totalUpdated = 0;

  for (const contact of contacts) {
    const pdId = contact.pipedriveId ? parseInt(contact.pipedriveId, 10) : null;
    if (!pdId) continue;

    const cols = contact._cols;
    const sheetId = contact._sheetId;
    const sheetTab = contact._sheetTab;
    if (!cols || cols.DATE === undefined) continue;

    try {
      const calls = await getPersonCallActivities(pdId);
      if (calls.length === 0) continue;

      // Get the most recent call
      const latestCall = calls.sort(
        (a, b) => new Date(b.done_time || b.add_time) - new Date(a.done_time || a.add_time)
      )[0];

      const callTime = latestCall.done_time || latestCall.add_time || latestCall.due_date;
      if (!callTime) continue;

      // Format timestamp for the sheet
      const ts = new Date(callTime);
      const formatted = ts.toLocaleString('en-US', {
        month: 'short',
        day: 'numeric',
        year: 'numeric',
        hour: 'numeric',
        minute: '2-digit',
        hour12: true,
      });

      // Only update if the sheet doesn't already have this timestamp
      if (contact.date !== formatted) {
        if (!updatesBySheet[sheetId]) updatesBySheet[sheetId] = [];

        // Update Date column
        updatesBySheet[sheetId].push({
          range: `'${sheetTab}'!${colLetter(cols.DATE)}${contact.rowIndex}`,
          values: [[formatted]],
        });

        // Update Called column if it exists
        if (cols.CALLED !== undefined) {
          updatesBySheet[sheetId].push({
            range: `'${sheetTab}'!${colLetter(cols.CALLED)}${contact.rowIndex}`,
            values: [['TRUE']],
          });
        }

        totalUpdated++;
        console.log(`  📞 ${contact.firstName} ${contact.lastName}: call at ${formatted}`);
      }
    } catch (err) {
      // Skip silently — some persons may not have activities access
    }

    // Rate-limit
    await new Promise((r) => setTimeout(r, 200));
  }

  for (const [sheetId, data] of Object.entries(updatesBySheet)) {
    await sheets.spreadsheets.values.batchUpdate({
      spreadsheetId: sheetId,
      requestBody: { valueInputOption: 'RAW', data },
    });
  }

  if (totalUpdated > 0) {
    console.log(`  ✅ Updated ${totalUpdated} call timestamps`);
  } else {
    console.log('  ℹ️  No new call timestamps to sync');
  }

  return totalUpdated;
}

// ── Core sync ───────────────────────────────────────────

export async function syncSheetToPipedrive() {
  console.log('🔄 Starting Google Sheets → Pipedrive sync\n');

  const sheets = await getSheetsClient();

  // 1. Ensure labels (shared across all sheets)
  const labelMap = await ensureLabels(REQUIRED_TAGS);
  console.log(
    `🏷️  Labels ready: ${[...labelMap.entries()].map(([k, v]) => `${k}=${v}`).join(', ')}\n`
  );

  let created = 0;
  let updated = 0;
  let skipped = 0;
  let emailsSent = 0;
  const idUpdates = [];
  const emailSentUpdates = []; // grouped by sheetId
  const allContacts = [];

  // 2. Process each sheet source
  for (const source of SHEET_SOURCES) {
    console.log(`\n── Sheet: ${source.name} ──────────────────────`);

    const { contacts, cols } = await readSheetSource(sheets, source);
    if (contacts.length === 0) continue;

    // Ensure "Pipedrive ID" header exists
    const pdIdCol = colLetter(cols.PIPEDRIVE_ID);
    try {
      const hdrRes = await sheets.spreadsheets.values.get({
        spreadsheetId: source.id,
        range: `'${source.tab}'!${pdIdCol}1`,
      });
      if ((hdrRes.data.values?.[0]?.[0] || '') !== 'Pipedrive ID') {
        await sheets.spreadsheets.values.update({
          spreadsheetId: source.id,
          range: `'${source.tab}'!${pdIdCol}1`,
          valueInputOption: 'RAW',
          requestBody: { values: [['Pipedrive ID']] },
        });
      }
    } catch (err) {
      // If header check fails, still try to sync
    }

    // Ensure tracking headers exist
    const trackingHeaders = [
      { col: cols.SENT_EMAIL, label: 'Sent Email' },
      { col: cols.EMAIL_STEP, label: 'Email Step' },
      { col: cols.FIRST_EMAIL_DATE, label: 'First Email Date' },
    ];
    for (const { col, label } of trackingHeaders) {
      if (col === undefined) continue;
      const letter = colLetter(col);
      try {
        const hdrRes = await sheets.spreadsheets.values.get({
          spreadsheetId: source.id,
          range: `'${source.tab}'!${letter}1`,
        });
        if ((hdrRes.data.values?.[0]?.[0] || '') !== label) {
          await sheets.spreadsheets.values.update({
            spreadsheetId: source.id,
            range: `'${source.tab}'!${letter}1`,
            valueInputOption: 'RAW',
            requestBody: { values: [[label]] },
          });
        }
      } catch (err) {
        // non-critical
      }
    }

    for (const contact of contacts) {
      const name = `${contact.firstName} ${contact.lastName}`.trim();
      if (!name) {
        skipped++;
        continue;
      }

      // Resolve label
      const noteTag = contact.notes.toLowerCase().trim();
      const pipedriveLabelName = TAG_MAP[noteTag];
      const labelId = pipedriveLabelName
        ? labelMap.get(pipedriveLabelName.toLowerCase())
        : undefined;

      // Person payload
      const personData = { name };
      if (contact.email) {
        personData.email = [{ value: contact.email, label: 'work', primary: true }];
      }
      if (contact.phone) {
        personData.phone = [{ value: contact.phone, label: 'work', primary: true }];
      }
      if (labelId !== undefined) personData.label = labelId;

      const noteHtml = buildNoteHtml(contact);

      try {
        const existingPdId = contact.pipedriveId
          ? parseInt(contact.pipedriveId, 10)
          : null;

        if (existingPdId) {
          // ── Update existing ──
          await updatePerson(existingPdId, personData);

          if (noteHtml) {
            const existingNotes = await getPersonNotes(existingPdId);
            const alreadyPosted = existingNotes.some(
              (n) => n.content && n.content.includes(noteHtml)
            );
            if (!alreadyPosted) {
              await addNote(existingPdId, noteHtml);
            }
          }
          updated++;
          process.stdout.write(`  ✏️  Updated: ${name}\n`);
        } else {
          // ── Create or match by email ──
          let person = contact.email
            ? await findPersonByEmail(contact.email)
            : null;

          if (person) {
            await updatePerson(person.id, personData);
            idUpdates.push({
              rowIndex: contact.rowIndex,
              pipedriveId: person.id,
              sheetId: source.id,
              sheetTab: source.tab,
              colIdx: cols.PIPEDRIVE_ID,
            });
            if (noteHtml) await addNote(person.id, noteHtml);
            updated++;
            process.stdout.write(
              `  ✏️  Matched & updated: ${name} (${contact.email})\n`
            );
          } else {
            person = await createPerson(personData);
            idUpdates.push({
              rowIndex: contact.rowIndex,
              pipedriveId: person.id,
              sheetId: source.id,
              sheetTab: source.tab,
              colIdx: cols.PIPEDRIVE_ID,
            });
            if (noteHtml) await addNote(person.id, noteHtml);
            created++;
            process.stdout.write(`  ✅ Created: ${name}\n`);
          }
        }

        // ── Auto-email: send if Notes = "send email" and not already sent ──
        if (EMAIL_TRIGGER_TAGS.includes(noteTag) && contact.sentEmail !== 'Yes') {
          const sent = await sendAutoEmail(contact);
          if (sent) {
            emailsSent++;
            const today = new Date().toISOString().split('T')[0]; // YYYY-MM-DD
            emailSentUpdates.push(
              {
                sheetId: source.id,
                range: `'${source.tab}'!${colLetter(cols.SENT_EMAIL)}${contact.rowIndex}`,
                values: [['Yes']],
              },
              {
                sheetId: source.id,
                range: `'${source.tab}'!${colLetter(cols.EMAIL_STEP)}${contact.rowIndex}`,
                values: [['1']],
              },
              {
                sheetId: source.id,
                range: `'${source.tab}'!${colLetter(cols.FIRST_EMAIL_DATE)}${contact.rowIndex}`,
                values: [[today]],
              }
            );
          }
        }
      } catch (err) {
        console.error(`  ❌ Error syncing ${name}: ${err.message}`);
      }

      // Rate-limit: ~5 req per contact, Pipedrive allows 100 req / 10 s
      await new Promise((r) => setTimeout(r, 250));
    }

    allContacts.push(...contacts);
  }

  // 3. Write Pipedrive IDs back to sheets
  await writePipedriveIds(sheets, idUpdates);

  // 4. Mark auto-emails as sent
  if (emailSentUpdates.length > 0) {
    const grouped = {};
    for (const u of emailSentUpdates) {
      if (!grouped[u.sheetId]) grouped[u.sheetId] = [];
      grouped[u.sheetId].push({ range: u.range, values: u.values });
    }
    for (const [sheetId, data] of Object.entries(grouped)) {
      await sheets.spreadsheets.values.batchUpdate({
        spreadsheetId: sheetId,
        requestBody: { valueInputOption: 'RAW', data },
      });
    }
    console.log(`📧 Marked ${emailSentUpdates.length} contacts as "Sent Email: Yes"`);
  }

  // 5. Process follow-up email sequence
  const followUpsSent = await processFollowUps(sheets, allContacts);

  // 6. Sync call timestamps from Pipedrive → Sheet
  const callsUpdated = await syncCallTimestamps(sheets, allContacts);

  console.log(`\n🎉 Sync complete — created: ${created}, updated: ${updated}, skipped: ${skipped}, emails sent: ${emailsSent}, follow-ups: ${followUpsSent}, call timestamps: ${callsUpdated}`);
  return { created, updated, skipped, emailsSent, followUpsSent, callsUpdated };
}
