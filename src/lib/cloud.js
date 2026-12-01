import { createClient } from "@supabase/supabase-js";
import { SUPABASE_ANON_KEY, SUPABASE_URL } from "./cloudConfig.js";
import { mergeRecords } from "./ledger.js";

export const supabase = createClient(SUPABASE_URL, SUPABASE_ANON_KEY, {
  auth: {
    persistSession: true,
    autoRefreshToken: true,
    detectSessionInUrl: false,
  },
});

function loginMessage(error) {
  const code = error?.code || "";
  const text = error?.message || "";
  if (code === "invalid_credentials" || /invalid login/i.test(text)) return "邮箱或密码不对。";
  if (/email not confirmed/i.test(text)) return "这个邮箱还没有完成验证。";
  return "登录没有成功，请再试一次。";
}

export async function signIn(email, password) {
  const { data, error } = await supabase.auth.signInWithPassword({
    email: String(email || "").trim(),
    password: String(password || ""),
  });
  if (error) throw new Error(loginMessage(error));
  return data.session?.user?.email || "";
}

function signUpMessage(error) {
  const text = `${error?.message || ""} ${error?.code || ""}`;
  if (/already registered|already been registered|user_already_exists/i.test(text)) return "这个邮箱已经注册过，直接登录即可。";
  if (/password/i.test(text) && /6|least|short|weak/i.test(text)) return "密码至少要 6 位。";
  if (/invalid.*email|unable to validate email/i.test(text)) return "这个邮箱格式不对。";
  if (/rate limit|over_email_send_rate_limit/i.test(text)) return "发送太频繁，请过几分钟再注册。";
  return "注册没有成功，请再试一次。";
}

export async function canRegister(email) {
  const { data, error } = await supabase.rpc("can_register", { target: String(email || "").trim() });
  if (error) throw new Error("注册校验没有连上，请稍后再试。");
  return Boolean(data);
}

export async function signUp(email, password) {
  const { data, error } = await supabase.auth.signUp({
    email: String(email || "").trim(),
    password: String(password || ""),
  });
  if (error) throw new Error(signUpMessage(error));
  return {
    email: data.user?.email || String(email || "").trim(),
    session: Boolean(data.session),
  };
}

export async function sendPasswordReset(email) {
  const target = String(email || "").trim();
  const { error } = await supabase.auth.resetPasswordForEmail(target, {
    redirectTo: `${location.origin}${location.pathname}`,
  });
  if (error) {
    const text = `${error.message || ""} ${error.code || ""}`;
    if (/rate limit|over_email_send_rate_limit/i.test(text)) throw new Error("发送太频繁，请过几分钟再试。");
    throw new Error("重置邮件没有发出，请再试一次。");
  }
}

export async function adoptRecoveryHash() {
  const raw = location.hash.startsWith("#") ? location.hash.slice(1) : location.hash;
  const params = new URLSearchParams(raw);
  if (params.get("type") !== "recovery" || !params.get("access_token")) return false;
  const { error } = await supabase.auth.setSession({
    access_token: params.get("access_token"),
    refresh_token: params.get("refresh_token") || "",
  });
  if (error) throw new Error("这个重置链接已经失效，请重新发送。");
  return true;
}

export async function updatePassword(password) {
  const { error } = await supabase.auth.updateUser({ password: String(password || "") });
  if (error) throw new Error("新密码没有保存，请再试一次。");
}

export async function signOut() {
  const { error } = await supabase.auth.signOut();
  if (error) throw new Error("退出没有成功，请再试一次。");
}

export async function currentEmail() {
  const { data } = await supabase.auth.getSession();
  return data.session?.user?.email || "";
}

async function pullMap() {
  const { data, error } = await supabase.from("office_store").select("id,payload,updated_at");
  if (error) throw error;
  const map = {};
  (data || []).forEach((row) => {
    map[row.id] = row.payload;
  });
  return map;
}

async function upsert(id, payload) {
  const { error } = await supabase.from("office_store").upsert({
    id,
    payload,
    updated_at: new Date().toISOString(),
  });
  if (error) throw error;
}

export async function pullDocs() {
  const map = await pullMap();
  return {
    ledger: Array.isArray(map.ledger) ? map.ledger : null,
    roster: Array.isArray(map.roster) ? map.roster : null,
    org: map.org && typeof map.org === "object" ? map.org : null,
    draft: Array.isArray(map.draft) ? map.draft : null,
  };
}

export async function pushLedger(records, { replace = false } = {}) {
  let payload = records;
  if (!replace) {
    const remote = (await pullMap()).ledger;
    payload = mergeRecords(Array.isArray(remote) ? remote : [], records).records;
  }
  await upsert("ledger", payload);
  return payload;
}

export async function pushRoster(people, { replace = false } = {}) {
  let payload = people.map((person) => ({ name: person.name, volunteerId: person.volunteerId }));
  if (!replace) {
    const remote = (await pullMap()).roster;
    const byId = new Map();
    (Array.isArray(remote) ? remote : []).forEach((person) => byId.set(person.volunteerId, person));
    payload.forEach((person) => byId.set(person.volunteerId, person));
    payload = [...byId.values()];
  }
  await upsert("roster", payload);
  return payload;
}

export async function pushOrg(org) {
  await upsert("org", org);
}

export async function pushDraft(rows) {
  await upsert("draft", rows);
}

function memberMessage(error) {
  const text = `${error?.message || ""} ${error?.code || ""}`;
  if (/23505|duplicate/i.test(text)) return "这个邮箱已经是管理员。";
  if (/permission|42501|row-level/i.test(text)) return "现在这个账号不能改管理员。请先登录一个已经在名单里的账号。";
  return "这次没有保存成功，请再试一次。";
}

export async function listMembers() {
  const { data, error } = await supabase.from("office_members").select("email").order("email");
  if (error) throw new Error(memberMessage(error));
  return (data || []).map((row) => row.email);
}

export async function addMember(email) {
  const value = String(email || "").trim().toLowerCase();
  const { error } = await supabase.from("office_members").insert({ email: value });
  if (error) throw new Error(memberMessage(error));
}

export async function removeMember(email) {
  const value = String(email || "").trim().toLowerCase();
  const { error } = await supabase.from("office_members").delete().eq("email", value);
  if (error) throw new Error(memberMessage(error));
}
