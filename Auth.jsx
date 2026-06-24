"use client";
import { useState } from "react";
import { supabase } from "../lib/supabase";

function traduz(m) {
  if (/invalid login/i.test(m)) return "E-mail ou senha incorretos.";
  if (/already registered/i.test(m)) return "Esse e-mail já tem conta. Faça login.";
  if (/at least 6/i.test(m)) return "A senha precisa ter pelo menos 6 caracteres.";
  return m;
}

export default function Auth() {
  const [mode, setMode] = useState("login");
  const [email, setEmail] = useState("");
  const [pass, setPass] = useState("");
  const [msg, setMsg] = useState("");
  const [busy, setBusy] = useState(false);

  const submit = async () => {
    if (!email || !pass) { setMsg("Preencha e-mail e senha."); return; }
    setBusy(true); setMsg("");
    try {
      if (mode === "login") {
        const { error } = await supabase.auth.signInWithPassword({ email, password: pass });
        if (error) setMsg(traduz(error.message));
      } else {
        const { error } = await supabase.auth.signUp({ email, password: pass });
        if (error) setMsg(traduz(error.message));
        else setMsg("Conta criada! Se pedirem confirmação por e-mail, confirme e depois entre.");
      }
    } catch (e) {
      setMsg(String(e?.message || e));
    } finally {
      setBusy(false);
    }
  };

  return (
    <div className="auth">
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Zilla+Slab:wght@500;600;700&family=Inter:wght@400;500;600;700&display=swap');
        .auth{min-height:100vh;display:flex;align-items:center;justify-content:center;background:#FBED4F;
          font-family:'Inter',system-ui,sans-serif;padding:20px}
        .auth .box{background:#fff;border-radius:20px;padding:32px 28px;width:100%;max-width:380px;
          box-shadow:0 12px 40px rgba(28,24,20,.16)}
        .auth .logo{width:96px;height:96px;border-radius:16px;object-fit:cover;display:block;margin:0 auto 18px;
          box-shadow:0 3px 10px rgba(28,24,20,.12)}
        .auth h1{font-family:'Zilla Slab',Georgia,serif;font-size:26px;font-weight:700;color:#1C1814;margin:0 0 4px;text-align:center}
        .auth p.sub{font-size:13px;color:#6E6457;margin:0 0 20px;text-align:center}
        .auth label{display:block;font-size:11px;text-transform:uppercase;letter-spacing:.06em;color:#6E6457;margin:14px 0 6px}
        .auth input{width:100%;border:1px solid #EFE7D6;border-radius:10px;padding:12px;font-size:15px;font-family:inherit}
        .auth input:focus{outline:2px solid #F2A015;outline-offset:-1px;border-color:transparent}
        .auth button.go{width:100%;margin-top:22px;background:#1C1814;color:#fff;border:none;border-radius:12px;
          padding:13px;font-size:15px;font-weight:700;cursor:pointer}
        .auth button.go:disabled{opacity:.6}
        .auth .toggle{margin-top:16px;font-size:13px;color:#6E6457;text-align:center}
        .auth .toggle b{color:#B0590F;cursor:pointer}
        .auth .msg{margin-top:14px;font-size:13px;color:#8A1F22;background:#F6E2DD;border-radius:10px;padding:10px 12px}
      `}</style>
      <div className="box">
        <img src="/umah-logo.jpg" alt="umah" className="logo" />
        <h1>umah</h1>
        <p className="sub">{mode === "login" ? "Entre para ver a sua loja." : "Crie sua conta para começar."}</p>
        <label>E-mail</label>
        <input type="email" value={email} onChange={(e) => setEmail(e.target.value)} placeholder="voce@email.com" />
        <label>Senha</label>
        <input type="password" value={pass} onChange={(e) => setPass(e.target.value)} placeholder="mínimo 6 caracteres"
          onKeyDown={(e) => e.key === "Enter" && submit()} />
        <button className="go" disabled={busy} onClick={submit}>
          {busy ? "Aguarde…" : mode === "login" ? "Entrar" : "Criar conta"}
        </button>
        {msg && <div className="msg">{msg}</div>}
        <div className="toggle">
          {mode === "login"
            ? <>Não tem conta? <b onClick={() => { setMode("signup"); setMsg(""); }}>Criar conta</b></>
            : <>Já tem conta? <b onClick={() => { setMode("login"); setMsg(""); }}>Entrar</b></>}
        </div>
      </div>
    </div>
  );
}
