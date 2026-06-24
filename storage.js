// Camada de armazenamento "plugável": por padrão usa o navegador (localStorage);
// quando o usuário faz login, o AppShell troca o backend por Supabase.
let backend = {
  async get(k) {
    if (typeof window === "undefined") return null;
    const v = window.localStorage.getItem(k);
    return v == null ? null : { value: v };
  },
  async set(k, v) {
    if (typeof window !== "undefined") window.localStorage.setItem(k, v);
    return { value: v };
  },
};

export const storage = {
  get: (k) => backend.get(k),
  set: (k, v) => backend.set(k, v),
};

export function setStorageBackend(b) {
  backend = b;
}
