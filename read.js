#!/usr/bin/env node
/**
 * read.js — Retrieve the FULL text of a message by its conversation id.
 *
 * The id is the `id` field from `node inbox.js --json` (the row's
 * data-convid) — NOT the ordinal shown in the plain listing, which is
 * ephemeral. The script opens the folder (default: Inbox), scrolls the
 * virtualized list until the row appears, clicks it, and extracts the
 * expanded message(s) from the reading pane.
 *
 * ⚠️  Side effect: clicking a row marks the conversation as read — exactly
 * like opening it in Outlook yourself.
 *
 * Usage:
 *   node read.js <id> [--folder 'Sent Items'] [--json] [--headless]
 */

'use strict';

const lib = require('./lib');

// Find the row by data-convid, scroll it into view, click it.
const findAndClick = (id) => String.raw`() => {
  const row = document.querySelector('div[role=option][data-convid=${JSON.stringify(id)}]');
  if (!row) return JSON.stringify(false);
  row.scrollIntoView({ block: 'center' });
  row.click();
  return JSON.stringify(true);
}`;

// Extract every EXPANDED message from the reading pane.
// Anatomy (probed 2026-07-26): each message is div[aria-label="Email message"];
// the expanded one contains div[role=document][aria-label="Message body"].
// Sender leaf looks like "Example Sender<sender@example.com>";
// the date leaf matches "Mon 1/1/2024 9:00 AM". The conversation subject is
// the reading pane's heading.
const EXTRACT_FN = String.raw`() => {
  const msgs = [...document.querySelectorAll('div[aria-label="Email message"]')];
  const expanded = msgs.filter(m => m.querySelector('[role=document]'));
  const rp = document.querySelector('[role=main][aria-label="Reading Pane"]')
          || document.querySelector('[role=main]');
  const heading = rp ? rp.querySelector('h1, [role=heading]') : null;

  const splitFrom = (s) => {
    const m = s.match(/^(.*?)<([^>]+@[^>]+)>\s*$/);
    return m ? { name: m[1].trim(), email: m[2].trim() } : { name: s.trim(), email: '' };
  };

  return JSON.stringify({
    subject: heading ? heading.textContent.trim() : '',
    messages: expanded.map(m => {
      const body = m.querySelector('[role=document]');
      const leaves = [...m.querySelectorAll('span, div')]
        .filter(e => e.children.length === 0
                  && !(body && body.contains(e))
                  && !e.closest('button'));
      const fromEl = leaves.find(e => /<[^>]+@[^>]+>/.test(e.textContent));
      const dateEl = leaves.find(e => /\d{1,2}\/\d{1,2}\/\d{4}/.test(e.textContent)
                                   && /(AM|PM)/.test(e.textContent));
      const from = fromEl ? splitFrom(fromEl.textContent) : { name: '', email: '' };
      return {
        from: from.name,
        email: from.email,
        date: dateEl ? dateEl.textContent.trim() : '',
        body: body ? body.innerText.trim() : '',
      };
    }),
  });
}`;

function parseArgs(argv) {
  const opts = { id: null, folder: 'Inbox', json: false, headed: false };
  for (let i = 0; i < argv.length; i++) {
    if (argv[i] === '--folder') opts.folder = argv[++i];
    else if (argv[i] === '--json') opts.json = true;
    else if (argv[i] === '--headed') opts.headed = true;
    else if (argv[i] === '-h' || argv[i] === '--help') {
      console.log("Usage: node read.js <id> [--folder 'Sent Items'] [--json] [--headed]\n" +
        '       --headed  drive your real Chrome instead of the default headless browser\n' +
        '       Get the <id> from: node inbox.js --json  (the "id" field)');
      process.exit(0);
    } else if (!opts.id) opts.id = argv[i];
  }
  if (!opts.id) {
    console.error('Usage: node read.js <id> [--folder F] [--json] [--headed]');
    process.exit(2);
  }
  return opts;
}

function main() {
  lib.loadEnv();
  const { id, folder, json, headed } = parseArgs(process.argv.slice(2));

  if (headed) {
    console.error('🔗 Attaching to Chrome browser...');
    lib.attach();
  } else {
    console.error('🕶️  Launching headless browser with saved auth state...');
    lib.launchHeadless();
  }
  console.error('📧 Opening Outlook...');
  lib.openOutlook(!headed);

  console.error(`📂 Opening ${folder}...`);
  // Non-exact name match: treeitem names include counts ("Inbox 3 unread").
  lib.step(`open ${folder}`, 'click',
    `getByRole('treeitem', { name: '${folder}' }).first()`);
  lib.sleep(4000);

  // The list is virtualized — scroll until the row appears (or give up).
  console.error('🔎 Locating the message...');
  let clicked = false;
  for (let round = 0; round < 20 && !clicked; round++) {
    clicked = lib.evalJs(findAndClick(id)) === true;
    if (!clicked) {
      lib.evalJs(lib.SCROLL_LIST_FN);
      lib.sleep(1200);
    }
  }
  if (!clicked) {
    console.error(`❌ FAILED: no row with that id found in ${folder}.`);
    console.error('   The id comes from `node inbox.js --json` of the SAME folder.');
    console.error('   If the message lives elsewhere, pass --folder.');
    process.exit(1);
  }
  lib.sleep(3000); // let the reading pane load

  const data = lib.evalJs(EXTRACT_FN);
  if (!data.messages.length) {
    console.error('❌ FAILED: no expanded message found in the reading pane.');
    process.exit(1);
  }

  if (json) {
    console.log(JSON.stringify({ id, folder, ...data }, null, 2));
    return;
  }

  console.log(`\nSubject: ${data.subject}`);
  data.messages.forEach((m, i) => {
    if (data.messages.length > 1) console.log(`\n── message ${i + 1} ──`);
    console.log(`From: ${m.from}${m.email ? ` <${m.email}>` : ''}`);
    console.log(`Date: ${m.date}`);
    console.log('');
    console.log(m.body);
  });
}

main();
