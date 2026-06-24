import { createClient } from "@supabase/supabase-js";

const url = process.env.NEXT_PUBLIC_SUPABASE_URL;
const key = process.env.NEXT_PUBLIC_SUPABASE_ANON_KEY;

// Se as chaves do Supabase não estiverem configuradas, o app roda em modo
// "só navegador" (localStorage). Quando você configurar, ativa login + nuvem.
export const cloudEnabled = Boolean(url && key);
export const supabase = cloudEnabled ? createClient(url, key) : null;
