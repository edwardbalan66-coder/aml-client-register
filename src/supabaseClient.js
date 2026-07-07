import { createClient } from "@supabase/supabase-js";

const url = import.meta.env.VITE_SUPABASE_URL;
const anonKey = import.meta.env.VITE_SUPABASE_ANON_KEY;

if (!url || !anonKey) {
  // This shows up clearly in the browser console rather than failing silently,
  // so a missing/misnamed environment variable is easy to diagnose.
  console.error(
    "Missing Supabase config. Make sure VITE_SUPABASE_URL and VITE_SUPABASE_ANON_KEY " +
    "are set (in .env.local for local dev, or in Vercel's Environment Variables for deployment)."
  );
}

export const supabase = createClient(url, anonKey);
export const DOCS_BUCKET = "client-documents";
