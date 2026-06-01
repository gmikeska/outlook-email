# Troubleshooting

The first stop for any failure is:

```bash
outlook-email doctor --verbose
```

It prints the resolved config, lists cached accounts, and probes Graph `/me`.

## AADSTS error codes

These come back from `login.microsoftonline.com` during `outlook-email setup`
(or whenever the cached refresh token expires).

| Code              | Meaning + fix |
|-------------------|---------------|
| `AADSTS7000218`   | Public-client flows are not enabled on the App Registration. Portal → Authentication → Advanced settings → **Allow public client flows: Yes**. |
| `AADSTS50059`     | The chosen authority does not allow the account type you signed in with. For a personal `@outlook.com` mailbox use `OUTLOOK_TENANT=consumers` (or `common`); for an Entra tenant use the tenant GUID or domain. |
| `AADSTS65001`     | The user (or admin) has not consented to the requested scopes. Re-run `outlook-email setup` and complete the consent prompt; if blocked by tenant policy, an admin must grant the delegated permissions. |
| `AADSTS700016`    | The application (`OUTLOOK_CLIENT_ID`) was not found in the directory. Double-check the GUID; if the App Registration lives in a different tenant, set `OUTLOOK_TENANT` to that tenant's GUID. |
| `AADSTS500011`    | The Graph resource principal is missing in the tenant (rare; admins fix by adding the Microsoft Graph service principal). |
| `AADSTS50020`     | User account from a different identity provider; usually means signing in with a personal account against a work-only authority (or vice versa). |
| `AADSTS70019`     | Device code expired — restart `outlook-email setup`; codes are valid ~15 minutes. |

## Graph error codes

These surface as `Graph error (<status> <code>): <message>` from the CLI and as
`{ "error": { ... } }` JSON.

| Code                       | Meaning + fix |
|----------------------------|---------------|
| `InvalidAuthenticationToken` | Cached access token is bad/expired and silent refresh also failed. Run `outlook-email setup` to re-auth. |
| `ErrorAccessDenied` / 403  | The account lacks the scope/role to do this operation. Confirm delegated permissions in step 2 of `azure-setup.md`. For personal MSAs, also confirm POP/IMAP/Graph access is enabled at <https://account.live.com/SignInPreferences/Manage> when sending fails. |
| `ErrorItemNotFound` / 404  | The `--id` does not exist (or you switched mailboxes). |
| `MailboxNotEnabledForRESTAPI` | Personal account that has never been opened in the web client, or a tenant where the mailbox lives on Exchange on-prem. Sign in at <https://outlook.live.com> once, then retry. |
| `ErrorMessageSizeExceeded` | Total payload (body + inline attachments) exceeded Graph's per-message limit (~4 MB). Use smaller attachments; chunked upload sessions are not yet implemented. |
| `BadRequest` on `$search`  | The KQL string is malformed. Wrap multi-word phrases in double quotes; the skill already double-quotes the whole query, so `--query 'from:foo subject:bar'` works without further quoting. |
| 429 / `TooManyRequests`    | Graph throttled the request. Wait the seconds shown in `Retry-After` and try again; `outlook-email doctor` will still confirm the rest of the path is healthy. |

## "send" succeeds but no email arrives

1. Confirm the recipient address is correct (`outlook-email send` validates only
   syntactically).
2. Check Sent Items in the Outlook web client; if it is there, the mail server
   sent it but the recipient's MTA rejected/binned it.
3. Personal accounts: if you recently changed your sign-in alias, Outlook may
   stamp the message with the *primary* alias rather than the one you expect.
   Set it in `outlook.live.com → Settings → Mail → Sync email → Default From
   address`.

## Token cache problems

The cache lives at `${OUTLOOK_CACHE_FILE:-$XDG_CONFIG_HOME/openclaw-outlook-email/token-cache.bin}`.

- **`token cache ... is encrypted but OUTLOOK_CACHE_PASSPHRASE is not set`** —
  export the passphrase you used at setup, or wipe the cache and re-auth:
  `outlook-email setup --reset`.
- **`decryption failed: wrong passphrase or corrupt file`** — the passphrase
  doesn't match the one used to write the cache. If you've genuinely lost it,
  `outlook-email setup --reset` removes the cache and forces a fresh login.
- **Rotate the passphrase** without re-authenticating:

  ```bash
  OLD=... NEW=...
  CACHE="$XDG_CONFIG_HOME/openclaw-outlook-email/token-cache.bin"
  node -e '
    import("./lib/crypto.mjs").then(async ({ decryptString, encryptString }) => {
      const { readFile, writeFile } = await import("node:fs/promises");
      const buf = await readFile(process.argv[1]);
      const plain = decryptString(buf, process.env.OLD);
      const reEnc = encryptString(plain, process.env.NEW);
      await writeFile(process.argv[1], reEnc, { mode: 0o600 });
    });
  ' "$CACHE"
  export OUTLOOK_CACHE_PASSPHRASE="$NEW"
  ```

- **Make the cache plaintext** (not recommended): unset
  `OUTLOOK_CACHE_PASSPHRASE`, then run `outlook-email setup --reset`.

## Secrets file rejected for "too-open permissions"

```bash
chmod 600 ~/.config/openclaw-outlook-email/secrets.json
```

Or encrypt it (see `azure-setup.md` "Option B").

## CLI exits 64 with "unknown command"

You hit the usage parser. `outlook-email --help` lists every subcommand;
`outlook-email help <cmd>` shows the per-command flags.

## Verbose mode

```bash
outlook-email <cmd> --verbose
```

…prints the full error stack on stderr and bumps MSAL's logger to `Info`.
Equivalent: `OUTLOOK_VERBOSE=1 outlook-email <cmd>`.

## Still stuck?

`outlook-email doctor --json` produces a self-contained snapshot you can paste
into an issue (it does not leak tokens; it only includes the client id, cache
path, and account usernames).
