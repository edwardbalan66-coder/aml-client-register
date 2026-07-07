# AML Client Register — standalone version

Same app you had running as a Claude artifact, now backed by a real database
(Supabase) instead of Claude's 20MB artifact storage. No size ceiling to worry
about, real backups, and no "unpublish deletes everything" risk.

## What you need (all free to start)

1. A **Supabase** account — supabase.com
2. A **GitHub** account — github.com
3. A **Vercel** account — vercel.com (sign up using your GitHub login)

## Step 1 — Create the Supabase project

1. supabase.com → sign in → **New Project**
2. Name it (e.g. `aml-register`), set a database password (save it somewhere safe), pick a region near Ireland (EU West), create.
3. Wait ~2 minutes while it provisions.

## Step 2 — Create the database tables

1. In your Supabase project, click **SQL Editor** in the left sidebar → **New query**.
2. Open `schema.sql` (included in this folder), copy all of it, paste it into the editor, click **Run**.
3. You should see "Success. No rows returned." That's it — three tables (`clients`, `documents`, `settings`) now exist.

## Step 3 — Create the file storage bucket

1. In Supabase, click **Storage** in the left sidebar → **New bucket**.
2. Name it exactly `client-documents` (must match exactly — the code refers to this name).
3. Toggle **Public bucket** on, then **Create bucket**.
   - "Public" here means: anyone who has a specific document's link can view that file — same trust model as the shared Claude artifact link you had before. See "Locking it down further" below if you want tighter control later.

## Step 4 — Get your API keys

1. In Supabase, click the gear icon → **API** (or **Project Settings → API**).
2. You need two values from this page:
   - **Project URL** (looks like `https://abcdefgh.supabase.co`)
   - **anon public** key (a long string under "Project API keys")
3. Keep this tab open — you'll paste these in two places below.

## Step 5 — Put the code on GitHub

1. Create a new empty repository on GitHub (e.g. `aml-client-register`) — don't initialize it with a README, you already have one.
2. On your own computer (or via GitHub's web upload if you don't have git installed), upload every file in this folder to that repository. If you have git installed, from inside this folder:
   ```
   git init
   git add .
   git commit -m "Initial version"
   git branch -M main
   git remote add origin https://github.com/YOUR-USERNAME/aml-client-register.git
   git push -u origin main
   ```

## Step 6 — Deploy to Vercel

1. vercel.com → **Add New → Project** → choose your `aml-client-register` GitHub repo → **Import**.
2. Before clicking Deploy, expand **Environment Variables** and add both:
   - `VITE_SUPABASE_URL` → paste your Project URL from Step 4
   - `VITE_SUPABASE_ANON_KEY` → paste your anon public key from Step 4
3. Click **Deploy**. Wait about a minute.
4. You'll get a real URL like `aml-client-register.vercel.app` — this is now your permanent link. Share this with your boss and staff instead of the old Claude artifact link.

## Step 7 — Test it

- Open the Vercel URL, add a test client, refresh the page — it should still be there (that's the real database working).
- Try the "Import spreadsheet" button with your actual client list.
- Upload a real document to a client and download it back.
- Open the same link from a different device/browser — you should see the same data (that's the "shared" part working, same as before).

## Making future changes

Whenever you want to change or add a feature: come back to me (or any Claude
conversation), describe the change, I'll edit the code in this same project.
You then push the updated files to the same GitHub repo — Vercel automatically
redeploys within about a minute, no manual redeployment step needed. Your data
in Supabase is completely untouched by this; code and data are now separate,
which is the whole point of this move.

## Locking it down further (optional, later)

Right now anyone with the link can view and edit everything — same as your
Claude artifact was. If you eventually want actual logins (so only specific
staff can access it, or so edits are attributed to a named person), Supabase
has built-in authentication you can add — that's a separate, smaller project
we can tackle whenever you're ready. Two lower-effort steps in the meantime:

- Make the storage bucket **private** instead of public, and switch document
  downloads to use signed, expiring URLs instead of permanent public ones —
  ask me and I'll make this change.
- Restrict who even reaches the Vercel URL by adding Vercel's password
  protection (available on paid Vercel plans) or restricting it to your
  office's IP address.

## Costs going forward

Both Supabase and Vercel are free at this scale (hundreds of clients, a few
GB of documents). If you eventually store a lot more — thousands of large
scanned PDFs — Supabase's next tier is about €25/month for 8GB of storage
and a much larger database allowance. You'll get an email from Supabase
before you'd ever hit a limit that costs you money.
