#!/usr/bin/env node
// Convenience entry: `node scripts/doctor.mjs [--json]`.
// Delegates to the main CLI's `doctor` subcommand.

import { main } from '../bin/outlook-email.mjs';

process.argv = [process.argv[0], process.argv[1], 'doctor', ...process.argv.slice(2)];
await main();
