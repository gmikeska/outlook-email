#!/usr/bin/env node
// Convenience entry: `node scripts/setup.mjs [--reset] [--json]`.
// Delegates to the main CLI's `setup` subcommand so both paths share behaviour.

import { main } from '../bin/outlook-email.mjs';

process.argv = [process.argv[0], process.argv[1], 'setup', ...process.argv.slice(2)];
await main();
