# GA1 Portal — Supabase edition

This edition keeps the existing Express/EJS portal and uses Supabase for machine records, email/password authentication, and private certificate storage. It does not read or write `database.db` or the local `uploads/` folder.

## Required Supabase setup

The project is expected to already have:

- A `public.machines` table with `id`, `machine_id`, `type`, `location`, `operator`, `expiry_date`, `certificate_path`, and `order_index` columns.
- A `public.app_users` table with `user_id` (UUID, unique), `email`, and `role` columns. Roles must be `Admin`, `Editor`, or `Viewer`. The initial Admin row must point to an existing Supabase Auth user.
- A private Storage bucket named `ga1-certificates`. Existing objects in it should use `uploads/...` paths that match `machines.certificate_path`.

The app's Supabase secret key is used only by the Express server. Never put it in a `public/` file or a `SUPABASE_*` variable prefixed with `VITE_` or `NEXT_PUBLIC_`. The server enforces the three roles on every route; keep the project’s RLS policies enabled as an additional protection.

## Run locally

1. Install Node.js LTS.
2. Copy `.env.example` to `.env` and fill in the values from the Supabase project. For `DATABASE_URL`, use the Supabase **session pooler** connection string and URL-encode special characters in the database password. `SUPABASE_SECRET_KEY` is the project secret/service-role key shown in Supabase API keys; it must remain private.
3. Generate a long `SESSION_SECRET` (for example with `node -e "console.log(require('crypto').randomBytes(48).toString('hex'))"`).
4. If this folder still has the old SQLite-era `package-lock.json`, delete it once. Run `npm install` to create a fresh lockfile, then run `npm start`.
5. Open `http://localhost:3000` and log in using the Supabase Auth account that has the Admin row in `app_users`.

`setupDB.js` is intentionally inert. Do not run a SQLite setup script for this edition.

## Deploy and share

Push the source to a private GitHub repository and connect that repository to a Node.js host (for example Render or Railway). GitHub Pages cannot run this Express server. Set every variable from `.env.example` in the host's environment settings. Do not commit `.env`, the SQLite database, machine exports, uploaded certificates, or any secret key.

Set the deployed site's `/login?accept=1` URL in Supabase **Authentication → URL Configuration → Redirect URLs**, and set that same address as `AUTH_REDIRECT_URL`. Configure Supabase Auth email delivery/SMTP so Admin invitations can be delivered. Admins can invite users from **Manage users** and choose their role. The invite link opens a password setup screen; Supabase Auth and the `app_users` table must both contain the account, and the invitation endpoint creates both records.

Use the Supabase Postgres session pooler connection string in the host. The server creates a `user_sessions` table for persistent sessions. Use HTTPS in production; secure cookies are enabled when `NODE_ENV=production`.

## Roles

- **Admin:** view and maintain records; invite accounts, change roles, and remove accounts.
- **Editor:** view, add, edit, delete, reorder, and export records.
- **Viewer:** view records and certificate links only; data exports and record changes are blocked.

Private certificate URLs are short-lived signed links generated when the dashboard is loaded. Replacing a certificate uploads a new object and updates its database path; the old Storage object is left in place so a replacement cannot accidentally erase a prior certificate.
