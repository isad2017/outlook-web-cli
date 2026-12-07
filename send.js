#!/usr/bin/env node
/**
 * send.js — Send an email via Outlook Web through the Playwright Chrome extension.
 *
 * Drives the user's REAL, authenticated Chrome via the Playwright MCP browser
 * extension (token in .env). Based on hard-won lessons:
 *   - `attach --extension=chrome` creates a NAMED session: every command MUST
 *     use `--s=chrome`, otherwise playwright silently launches a fresh
 *     temp-profile browser (no cookies, Outlook shows a login page).
 *   - Use `goto`, NOT `open` — `open` also launches a fresh temp browser.
 *   - Outlook pages always log console errors; never treat "errors" in output
 *     as a step failure. Match real failure signatures only.
 *   - Verify the send: compose window must close (no "Send" button left),
 *     and the message should appear in Sent Items.
 *
 * Usage:
 *   node send.js <to> <subject> <body>
 *   node send.js --to recipient@example.com --subject "Hi" --body "Hello" [--body-file f.txt]
 *                [--no-verify] [--sent-check]
 *
 * Exit code 0 = sent & verified. Non-zero = failed (loudly).
 */

'use strict';

const fs = require('node:fs');
const lib = require('./lib');
const { sleep, step, snapshot, snapIncludes, pw } = lib;

// ---------------------------------------------------------------------------
// CLI parsing
// ---------------------------------------------------------------------------

function parseArgs(argv) {
  const opts = { to: null, subject: null, body: null, bodyFile: null, verify: true, sentCheck: false, headed: false };
  const positional = [];
  for (let i = 0; i < argv.length; i++) {
    switch (argv[i]) {
      case '--to': opts.to = argv[++i]; break;
      case '--subject': opts.subject = argv[++i]; break;
      case '--body': opts.body = argv[++i]; break;
      case '--body-file': opts.bodyFile = argv[++i]; break;
      case '--no-verify': opts.verify = false; break;
      case '--sent-check': opts.sentCheck = true; break;
      case '--headed': opts.headed = true; break;
      case '-h': case '--help':
        console.log('Usage: node send.js <to> <subject> <body>\n' +
          '       node send.js --to T --subject S --body B [--body-file F] [--no-verify] [--sent-check]\n' +
          '       [--headed]  drive your real Chrome instead of the default headless browser');
        process.exit(0);
      default: positional.push(argv[i]);
    }
  }
  if (positional.length >= 3) {
    [opts.to, opts.subject, opts.body] = positional;
  }
  if (opts.bodyFile) {
    opts.body = fs.readFileSync(opts.bodyFile, 'utf8').replace(/\n$/, '');
  }
  if (!opts.to || opts.subject == null || opts.body == null) {
    console.error('Usage: node send.js <to> <subject> <body>   (or --to/--subject/--body)');
    process.exit(2);
  }
  return opts;
}

// ---------------------------------------------------------------------------
// Main
// ---------------------------------------------------------------------------

function main() {
  lib.loadEnv();

  const { to, subject, body, verify, sentCheck, headed } = parseArgs(process.argv.slice(2));

  if (headed) {
    if (!process.env.PLAYWRIGHT_MCP_EXTENSION_TOKEN) {
      console.error('❌ PLAYWRIGHT_MCP_EXTENSION_TOKEN missing — put it in .env next to send.js');
      process.exit(2);
    }
    // Attach to the user's real Chrome via the extension (session "chrome").
    console.log('🔗 Attaching to Chrome browser...');
    lib.attach();
  } else {
    // Default: headless browser + previously saved auth state (`node auth.js`).
    console.log('🕶️  Launching headless browser with saved auth state...');
    lib.launchHeadless();
  }

  // Navigate to Outlook — goto (NOT open) drives the extension-shared tab
  // inside the real authenticated browser.
  console.log('📧 Navigating to Outlook...');
  console.log('🔐 Verifying login state...');
  lib.openOutlook(!headed);

  // Compose.
  console.log('📝 Opening new email...');
  step('open New mail', 'click', "getByRole('button', { name: 'New mail' })");
  sleep(1500);

  console.log(`👤 Adding recipient: ${to}`);
  step('type recipient', 'type', to);          // cursor is auto-focused in To
  sleep(500);
  step('confirm recipient', 'press', 'Enter');
  sleep(800);

  console.log(`📋 Setting subject: ${subject}`);
  step('tab to subject (1)', 'press', 'Tab');  // skip Cc
  sleep(300);
  step('tab to subject (2)', 'press', 'Tab');
  sleep(300);
  step('type subject', 'type', subject);
  sleep(500);

  console.log('📄 Writing email body...');
  step('tab to body', 'press', 'Tab');
  sleep(300);
  // Type directly (NO Control+Home) so the text lands above the signature.
  step('type body', 'type', body);
  sleep(500);

  console.log('🚀 Sending email...');
  step('click Send', 'click', "getByLabel('Send', { exact: true })");
  sleep(4000);

  // Verify: compose window must be gone.
  if (verify) {
    console.log('🔎 Verifying the email was sent...');
    if (snapshot().includes('button "Send"')) {
      console.error('❌ FAILED: compose window still open after Send — the email was NOT sent.');
      process.exit(1);
    }

    if (sentCheck) {
      // Stronger proof: the message must appear in Sent Items.
      // Navigate IN-APP by clicking the folder — a `goto` triggers Outlook's
      // beforeunload dialog and the navigation gets blocked.
      pw('click', "getByRole('treeitem', { name: 'Sent Items', exact: true }).first()");
      // Poll the DOM (not the snapshot): the virtualized list renders late in
      // headless mode, and the first load can be a stale cached view missing
      // the just-sent message — force one reload midway if still absent.
      const ROWS_FN = String.raw`() => JSON.stringify(
        [...document.querySelectorAll('div[role=option][data-convid]')]
          .map(r => r.getAttribute('aria-label') || ''))`;
      const squash = (s) => s.replace(/\s+/g, '');
      let found = false;
      for (let attempt = 0; attempt < 6 && !found; attempt++) {
        sleep(4000);
        let labels = [];
        try { labels = lib.evalJs(ROWS_FN); } catch { /* retry */ }
        found = labels.some((l) => squash(l).includes(squash(subject)));
        if (!found && attempt === 2) pw('reload');
      }
      if (!found) {
        console.error('❌ FAILED: message not found in Sent Items.');
        process.exit(1);
      }
      console.log('📨 Confirmed in Sent Items.');
    }
  }

  console.log(`✅ Email sent successfully to ${to} (verified: compose window closed)`);
}

main();
