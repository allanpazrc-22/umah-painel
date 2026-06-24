"use client";
import { useEffect, useState } from "react";
import { supabase, cloudEnabled } from "../lib/supabase";
import { setStorageBackend } from "../lib/storage";
import CfoVirtual from "./CfoVirtual.jsx";
import Auth from "./Auth.jsx";

// Backend de armazenamento na nuvem: cada chave do painel vira uma coluna
// da tabela "lojas", isolada por usuário (RLS no Supabase).
function makeBackend(user) {
  const colFor = (k) =>
    k === "cfo:historico" ? "historico" : k === "cfo:lancamentos" ? "lancamentos" : "dados";
  return {
    async get(k) {
      const { data, error } = await supabase
        .from("lojas")
        .select("dados,historico,lancamentos")
        .eq("user_id", user.id)
        .maybeSingle();
      if (error || !data) return null;
      const col = data[colFor(k)];
      if (col == null) return null;
      return { value: typeof col === "string" ? col : JSON.stringify(col) };
    },
    async set(k, v) {
      let parsed;
      try { parsed = JSON.parse(v); } catch (e) { parsed = v; }
      const { error } = await supabase
        .from("lojas")
        .upsert({ user_id: user.id, [colFor(k)]: parsed, updated_at: new Date().toISOString() },
                { onConflict: "user_id" });
      if (error) throw error;
      return { value: v };
    },
  };
}

export default function AppShell() {
  const [ready, setReady] = useState(!cloudEnabled);
  const [user, setUser] = useState(null);

  useEffect(() => {
    if (!cloudEnabled) return;
    let active = true;
    supabase.auth.getSession().then(({ data }) => {
      if (!active) return;
      setUser(data.session?.user || null);
      setReady(true);
    });
    const { data: sub } = supabase.auth.onAuthStateChange((_e, session) => {
      setUser(session?.user || null);
    });
    return () => { active = false; sub.subscription.unsubscribe(); };
  }, []);

  if (cloudEnabled && !ready) {
    return (
      <div style={{ minHeight: "100vh", display: "flex", alignItems: "center",
        justifyContent: "center", fontFamily: "Inter,system-ui,sans-serif",
        color: "#6E6457", background: "#FCF8EE" }}>
        Carregando…
      </div>
    );
  }

  if (cloudEnabled && !user) return <Auth />;

  // Define o backend ANTES de renderizar o painel (para os efeitos lerem da nuvem).
  if (cloudEnabled && user) setStorageBackend(makeBackend(user));

  return (
    <CfoVirtual
      key={user ? user.id : "local"}
      onLogout={cloudEnabled ? () => supabase.auth.signOut() : null}
      userEmail={user?.email}
    />
  );
}
