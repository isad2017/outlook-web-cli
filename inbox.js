#!/usr/bin/env node
/**
 * inbox.js — Read the last N conversations from the Outlook Inbox.
 *
 * For each row prints: from (name + address), date, subject, preview
 * (first lines), attachments, unread flag.
 *
 * The message list is virtualized (only ~6-10 rows in the DOM), so for
 * larger N the script scrolls the list and accumulates rows by their
 * data-convid until N are collected or the list is exhausted.
 *
 * Usage:
 *   node inbox.js [N]            # default 10
 *   node inbox.js --n 20
 *   node inbox.js 5 --json       # machine-readable output
 */

'use strict';

const lib = require('./lib');

// ---------------------------------------------------------------------------
// In-page extractors (run via playwright-cli eval)
// ---------------------------------------------------------------------------

// Row extraction is shared with search.js (same row anatomy for the inbox
// list and search results).
const COLLECT_FN = lib.MESSAGE_COLLECT_FN;

// Scroll the message list down one page (shared with read.js via lib).
const SCROLL_FN = lib.SCROLL_LIST_FN;

// ---------------------------------------------------------------------------
// Main
// ---------------------------------------------------------------------------

function parseArgs(argv) {
  const opts = { n: 10, json: false, headed: false, ids: false };
  for (let i = 0; i < argv.length; i++) {
    if (argv[i] === '--n') opts.n = parseInt(argv[++i], 10);
    else if (argv[i] === '--json') opts.json = true;
    else if (argv[i] === '--ids') opts.ids = true;
    else if (argv[i] === '--headed') opts.headed = true;
    else if (argv[i] === '-h' || argv[i] === '--help') {
      console.log('Usage: node inbox.js [N] [--n N] [--json] [--ids] [--headed]\n' +
        '       --ids     also print each conversation id (for read.js)\n' +
        '       --headed  drive your real Chrome instead of the default headless browser');
      process.exit(0);
    } else if (/^\d+$/.test(argv[i])) opts.n = parseInt(argv[i], 10);
  }
  if (!Number.isFinite(opts.n) || opts.n < 1) opts.n = 10;
  return opts;
}

function main() {
  lib.loadEnv();
  const { n, json, headed, ids: optsIds } = parseArgs(process.argv.slice(2));

  if (headed) {
    console.error('🔗 Attaching to Chrome browser...');
    lib.attach();
  } else {
    console.error('🕶️  Launching headless browser with saved auth state...');
    lib.launchHeadless();
  }
  console.error('📧 Opening Outlook...');
  lib.openOutlook(!headed);

  console.error('📥 Opening Inbox...');
  lib.step('open Inbox', 'click', "getByRole('treeitem', { name: 'Inbox' }).first()");
  lib.sleep(4000);

  const found = new Map();
  let staleRounds = 0;
  while (found.size < n && staleRounds < 3) {
    let rows;
    try {
      rows = lib.evalJs(COLLECT_FN);
    } catch (e) {
      console.error('❌ FAILED: could not read message rows — ' + e.message);
      process.exit(1);
    }
    const before = found.size;
    for (const row of rows) if (row.id && !found.has(row.id)) found.set(row.id, row);
    if (found.size >= n) break;
    staleRounds = found.size === before ? staleRounds + 1 : 0;
    if (staleRounds >= 3) break;
    lib.evalJs(SCROLL_FN);
    lib.sleep(1500);
  }

  const messages = [...found.values()].slice(0, n);

  if (json) {
    console.log(JSON.stringify(messages, null, 2));
    return;
  }

  if (messages.length === 0) {
    console.log('(no messages found)');
    return;
  }
  messages.forEach((m, i) => {
    const unread = m.unread ? ' 🔵' : '';
    console.log(`\n[${i + 1}] ${m.date}${unread}`);
    console.log(`    From:    ${m.from}${m.email ? ` <${m.email}>` : ''}`);
    console.log(`    Subject: ${m.subject}`);
    if (m.preview) console.log(`    Preview: ${m.preview.replace(/\s+/g, ' ').slice(0, 160)}`);
    if (m.attachments.length) console.log(`    📎 ${m.attachments.join(', ')}`);
    if (optsIds) console.log(`    Id:      ${m.id}`);
  });
  console.error(`\n✅ Listed ${messages.length} message(s)`);
}

main();
