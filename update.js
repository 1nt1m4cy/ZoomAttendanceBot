'use strict';

const {spawnSync} = require('node:child_process');

function run(command, args, capture = false) {
  const result = spawnSync(command, args, {cwd: __dirname, encoding: 'utf8',
    stdio: capture ? 'pipe' : 'inherit', shell: process.platform === 'win32' && command === 'npm'});
  if (result.error) throw result.error;
  if (result.status !== 0) throw new Error(`${command} ${args.join(' ')} failed${result.stderr ? `: ${result.stderr.trim()}` : ''}`);
  return capture ? result.stdout.trim() : '';
}

try {
  console.log('\n=== Attendance Companion - Update ===\n');
  if (run('git', ['status', '--porcelain', '--untracked-files=normal'], true)) {
    throw new Error('You have local changes. Commit, stash, or move them before updating.');
  }
  const branch = run('git', ['branch', '--show-current'], true);
  if (branch !== 'main') throw new Error('Switch to the main branch before updating.');
  console.log('[1/3] Pulling the latest changes...');
  run('git', ['pull', '--ff-only', 'origin', 'main']);
  console.log('\n[2/3] Installing dependencies...');
  run('npm', ['ci', '--no-audit', '--no-fund']);
  console.log('\n[3/3] Installing Chromium...');
  run(process.execPath, ['node_modules/playwright/cli.js', 'install', 'chromium']);
  console.log("\n=== Update complete. Run 'npm start' to open the dashboard. ===\n");
} catch (error) {
  console.error(`\nUpdate failed: ${error.message}`);
  process.exitCode = 1;
}
