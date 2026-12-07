#!/usr/bin/env node
/**
 * search.js — Search Outlook messages via the main search box.
 *
 * Types the query into the "Search for email, meetings, files and more."
 * combobox, submits it, and reads the result list — same row anatomy as the
 * inbox list, plus a folder tag (.fui-InteractionTag) per result.
 *
 * Usage:
 *   node search.js <query> [--n 10] [--json] [--ids] [--headed]
 *
 * Examples:
 *   node search.js agenda
 *   node search.js "from:sender@example.com subject:agenda" --n 20 --json
 */

'use strict';

const lib = require('./lib');

const SEARCH_BOX = "getByRole('combobox', { name: 'Search for email, meetings, files and more.' })";

function parseArgs(argv) {
  const opts = { query: null, n: 10, json: false, ids: false, headed: false };
  for (let i = 0; i < argv.length; i++) {
    if (argv[i] === '--n') opts.n = parseInt(argv[++i], 10);
    else if (argv[i] === '--json') opts.json = true;
    else if (argv[i] === '--ids') opts.ids = true;
    else if (argv[i] === '--headed') opts.headed = true;
    else if (argv[i] === '-h' || argv[i] === '--help') {
      console.log('Usage: node search.js <query> [--n 10] [--json] [--ids] [--headed]');
      process.exit(0);
    } else if (opts.query == null) opts.query = argv[i];
    else opts.query += ' ' + argv[i];
  }
  if (!opts.query) {
    console.error('Usage: node search.js <query> [--n N] [--json] [--ids] [--headed]');
    process.exit(2);
  }
  if (!Number.isFinite(opts.n) || opts.n < 1) opts.n = 10;
  return opts;
}

function main() {
  lib.loadEnv();
  const { query, n, json, ids, headed } = parseArgs(process.argv.slice(2));

  if (headed) {
    console.error('🔗 Attaching to Chrome browser...');
    lib.attach();
  } else {
    console.error('🕶️  Launching headless browser with saved auth state...');
    lib.launchHeadless();
  }
  console.error('📧 Opening Outlook...');
  lib.openOutlook(!headed);

  console.error(`🔎 Searching for: ${query}`);
  lib.step('focus search box', 'click', SEARCH_BOX);
  lib.sleep(800);
  lib.step('type query', 'type', query);
  lib.sleep(500);
  lib.step('submit search', 'press', 'Enter');
  lib.sleep(6000);

  // Result list is virtualized — same collect+scroll loop as inbox.js.
  const found = new Map();
  let staleRounds = 0;
  while (found.size < n && staleRounds < 3) {
    let rows;
    try {
      rows = lib.evalJs(lib.MESSAGE_COLLECT_FN);
    } catch (e) {
      console.error('❌ FAILED: could not read result rows — ' + e.message);
      process.exit(1);
    }
    const before = found.size;
    for (const row of rows) if (row.id && !found.has(row.id)) found.set(row.id, row);
    if (found.size >= n) break;
    staleRounds = found.size === before ? staleRounds + 1 : 0;
    if (staleRounds >= 3) break;
    lib.evalJs(lib.SCROLL_LIST_FN);
    lib.sleep(1500);
  }

  const messages = [...found.values()].slice(0, n);

  if (json) {
    console.log(JSON.stringify(messages, null, 2));
    return;
  }

  if (messages.length === 0) {
    console.log('(no results)');
    return;
  }
  messages.forEach((m, i) => {
    const unread = m.unread ? ' 🔵' : '';
    const folder = m.folder ? ` [${m.folder}]` : '';
    console.log(`\n[${i + 1}] ${m.date}${unread}${folder}`);
    console.log(`    From:    ${m.from}${m.email ? ` <${m.email}>` : ''}`);
    console.log(`    Subject: ${m.subject}`);
    if (m.preview) console.log(`    Preview: ${m.preview.replace(/\s+/g, ' ').slice(0, 160)}`);
    if (m.attachments.length) console.log(`    📎 ${m.attachments.join(', ')}`);
    if (ids) console.log(`    Id:      ${m.id}`);
  });
  console.error(`\n✅ ${messages.length} result(s)`);
}

main();
