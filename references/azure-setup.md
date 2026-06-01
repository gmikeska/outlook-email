# Azure App Registration + first-time setup

This walks through the one-time work needed before `outlook-email setup` will
succeed. It assumes you want to talk to a **personal** Microsoft Account
(`@outlook.com`, `@hotmail.com`, `@live.com`). Work/school tenants follow the
same steps; only the "Supported account types" choice differs.

---

## 1. Create the App Registration

1. Sign in to <https://portal.azure.com> as the user who will own the registration
   (this does **not** have to be the mailbox owner).
2. **Microsoft Entra ID** → **App registrations** → **+ New registration**.
3. Fill in:
   - **Name**: `openclaw-outlook-email` (or anything descriptive).
   - **Supported account types**:
     - For a personal `@outlook.com` mailbox, pick
       **"Personal Microsoft accounts only"** *or*
       **"Accounts in any organizational directory and personal Microsoft accounts"**.
   - **Redirect URI**: leave blank for now (we'll add a public-client redirect in step 3).
4. **Register**. Copy the **Application (client) ID** that appears on the Overview blade — this is your `OUTLOOK_CLIENT_ID`.

## 2. Add the delegated Graph permissions

1. **API permissions** → **+ Add a permission** → **Microsoft Graph** → **Delegated permissions**.
2. Add all of:
   - `Mail.ReadWrite`
   - `Mail.Send`
   - `User.Read`
   - `offline_access`
3. Click **Add permissions**. For personal MSAs you do **not** need (and cannot
   use) the "Grant admin consent" button — consent is collected the first time
   you sign in interactively.

## 3. Enable public-client (device-code) flows

1. **Authentication** → **+ Add a platform** → **Mobile and desktop applications**.
2. Tick the suggested redirect URI
   `https://login.microsoftonline.com/common/oauth2/nativeclient`
   and **Configure**.
3. Scroll to **Advanced settings** → set **"Allow public client flows"** to
   **Yes**. Save.

> **Why this matters.** The device-code flow is a *public-client* OAuth2 flow;
> without "Allow public client flows" enabled the token endpoint will return
> `AADSTS7000218`. The client secret you may have created is **not used** for
> this flow — keep it around only if you later add an Entra-tenant
> application-permissions code path.

## 4. Wire credentials into the skill

Pick one of the three precedence-ordered options below.

### Option A: environment variables (quickest)

```bash
export OUTLOOK_CLIENT_ID="<application-client-id>"
# Optional: pin a tenant if not using a personal MSA
# export OUTLOOK_TENANT="common"
# Optional but recommended: enable encrypted token cache
export OUTLOOK_CACHE_PASSPHRASE="$(openssl rand -hex 32)"
```

Persist `OUTLOOK_CACHE_PASSPHRASE` somewhere safe (e.g. your password manager
or `~/.config/openclaw-outlook-email/.passphrase` with `chmod 600`); losing it
means re-running `outlook-email setup` to regenerate the cache.

### Option B: secrets file (recommended for shared/CI machines)

```bash
mkdir -p ~/.config/openclaw-outlook-email
cat > ~/.config/openclaw-outlook-email/secrets.json <<'JSON'
{
  "clientId": "<application-client-id>",
  "tenant": "consumers",
  "username": "maggiebot.mikeska@outlook.com"
}
JSON
chmod 600 ~/.config/openclaw-outlook-email/secrets.json
```

The skill refuses to read a plaintext secrets file with group/other-readable
permissions. Encrypt it instead with:

```bash
export OUTLOOK_CACHE_PASSPHRASE="$(openssl rand -hex 32)"
node -e '
  import("./lib/crypto.mjs").then(async ({ encryptString }) => {
    const { readFile, writeFile } = await import("node:fs/promises");
    const text = await readFile(process.argv[1], "utf8");
    const blob = encryptString(text, process.env.OUTLOOK_CACHE_PASSPHRASE);
    await writeFile(process.argv[1] + ".enc", blob, { mode: 0o600 });
  });
' ~/.config/openclaw-outlook-email/secrets.json
rm ~/.config/openclaw-outlook-email/secrets.json
```

The skill auto-discovers `secrets.json.enc` ahead of `secrets.json`.

### Option C: custom path

```bash
export OUTLOOK_SECRETS_FILE=/path/to/your/secrets.json[.enc]
```

## 5. Run the device-code login

```bash
outlook-email setup
```

You will see something like:

```
To sign in, use a web browser to open the page
https://microsoft.com/devicelogin and enter the code A1B2C3D4 to authenticate.
```

Open the URL in any browser (it does **not** have to be on the machine running
the skill), paste the code, sign in as `maggiebot.mikeska@outlook.com`, and
consent to the requested Graph permissions. The CLI returns when the token has
been written to the cache.

## 6. Verify

```bash
outlook-email doctor
outlook-email inbox --limit 5
```

`doctor` confirms config resolution, cache presence, and Graph reachability via
a `/me` probe.

---

## Install the skill into OpenClaw

If you developed inside `/home/greg/Projects/outlook-email/` and want OpenClaw
to discover the skill at its bundled location, symlink it into place:

```bash
sudo mkdir -p /usr/local/lib/node_modules/openclaw/skills
sudo ln -s /home/greg/Projects/outlook-email \
  /usr/local/lib/node_modules/openclaw/skills/outlook-email
```

OpenClaw watches symlinked roots when `skills.load.allowSymlinkTargets` is
enabled (the default).

For per-user installation instead:

```bash
mkdir -p ~/.openclaw/skills
ln -s /home/greg/Projects/outlook-email ~/.openclaw/skills/outlook-email
```

## Future: application permissions (work/school tenants only)

When/if the mailbox is migrated to an Entra-tenant work/school account, you can
extend this skill to use the client-credentials flow:

1. Add the **application** versions of `Mail.Read`, `Mail.ReadWrite`, `Mail.Send`
   under **API permissions** and click **Grant admin consent**.
2. Create a **client secret** under **Certificates & secrets** and set it via
   `OUTLOOK_CLIENT_SECRET`.
3. `loadConfig()` already surfaces `clientSecret`; a new `ConfidentialClientApplication`
   branch in `lib/auth.mjs` would handle the app-only token acquisition. The
   public API in `lib/index.mjs` does not change.
