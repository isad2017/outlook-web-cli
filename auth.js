#!/usr/bin/env node
/**
 * auth.js — Capture the Outlook auth state from your REAL Chrome so the
 * headless mode can reuse it.
 *
 * Prerequisite: be logged in to Outlook in the Chrome where the Playwright
 * extension is installed. This script attaches to that browser, opens
 * Outlook, verifies the session, and saves cookies + localStorage to
 * .auth-state.json (gitignored — it contains live session credentials).
 *
 * Re-run whenever headless runs start failing with "not logged in"
 * (Microsoft session cookies expire — days to weeks, depending on policy).
 *
 * Usage: node auth.js
 */

'use strict';

const lib = require('./lib');

function main() {
  lib.loadEnv();

  console.log('🔗 Attaching to your real Chrome...');
  lib.attach();

  console.log('📧 Verifying Outlook session...');
  lib.openOutlook();

  const file = lib.saveAuthState();
  console.log(`✅ Auth state saved to ${file}`);
  console.log('   Headless usage: node send.js --headless ... | node inbox.js --headless');
  console.log('   Re-run this script when the saved session expires.');
}

main();
