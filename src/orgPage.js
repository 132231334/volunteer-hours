import { addMember, listMembers, removeMember } from "./lib/cloud.js";
import { looksLikeNationalId } from "./lib/roster.js";
import { parseRoster } from "./lib/parseSheet.js";

export function bindOrg({ cloudOn, currentEmail, getRoster, saveRoster, clearRoster }) {
  const $ = (id) => document.getElementById(id);

  function paintStudents() {
    const people = getRoster();
    const query = $("studentQuery").value.trim();
    const matched = people.filter((person) => !query || person.name.includes(query) || person.volunteerId.includes(query));
    const shown = matched.slice(0, 20);
    const list = $("studentList");
    list.replaceChildren();
    shown.forEach((person) => {
      const li = document.createElement("li");
      const name = document.createElement("span");
      name.textContent = person.name;
      const id = document.createElement("span");
      id.className = "id";
      id.textContent = person.volunteerId;
      const button = document.createElement("button");
      button.type = "button";
      button.className = "ghost";
      button.textContent = "移除";
      button.addEventListener("click", () => {
        saveRoster(people.filter((item) => item.volunteerId !== person.volunteerId));
        $("studentStatus").textContent = `已移除 ${person.name}。`;
        paintStudents();
      });
      li.append(name, id, button);
      list.append(li);
    });
    const extra = matched.length - shown.length;
    $("orgRosterCount").textContent = people.length ? `共 ${people.length} 人` : "还没有名单";
    if (query && !matched.length) $("studentStatus").textContent = "没有找到这个人。";
    else if (extra > 0) $("studentStatus").textContent = `显示出 ${shown.length} 人，还有 ${extra} 人。继续输入姓名或编号缩小范围。`;
  }

  async function paintMembers() {
    const form = $("memberForm");
    const lead = $("memberLead");
    const list = $("memberList");
    list.replaceChildren();
    if (!cloudOn()) {
      form.hidden = true;
      lead.textContent = "先登录。只有已经在管理员里的人，才能添加其他管理员。游客可以先维护这台浏览器里的学生名单。";
      $("memberStatus").textContent = "";
      return;
    }
    form.hidden = false;
    lead.textContent = "添加同事的邮箱之后，对方才能用这个邮箱注册。没有添加的邮箱注册不了，也看不到云端里的学生数据。";
    $("memberStatus").textContent = "正在读取管理员…";
    try {
      const emails = await listMembers();
      const mine = currentEmail();
      list.replaceChildren();
      emails.forEach((email) => {
        const li = document.createElement("li");
        const text = document.createElement("span");
        text.textContent = email === mine ? `${email}（当前账号）` : email;
        li.append(text);
        if (email !== mine) {
          const button = document.createElement("button");
          button.type = "button";
          button.className = "ghost";
          button.textContent = "移除";
          button.addEventListener("click", async () => {
            button.disabled = true;
            try {
              await removeMember(email);
              $("memberStatus").textContent = `已移除 ${email}。对方再登录也看不到云端数据。`;
              await paintMembers();
            } catch (error) {
              $("memberStatus").textContent = error.message;
              button.disabled = false;
            }
          });
          li.append(button);
        }
        list.append(li);
      });
      $("memberStatus").textContent = emails.length ? `共 ${emails.length} 个管理员。` : "还没有管理员。";
    } catch (error) {
      $("memberStatus").textContent = error.message;
    }
  }

  function render() {
    paintStudents();
    paintMembers();
  }

  $("memberForm").addEventListener("submit", async (event) => {
    event.preventDefault();
    const email = $("memberEmail").value.trim().toLowerCase();
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
      $("memberStatus").textContent = "请填写完整邮箱。";
      return;
    }
    try {
      await addMember(email);
      $("memberEmail").value = "";
      $("memberStatus").textContent = `已添加 ${email}。对方可以用这个邮箱注册。`;
      await paintMembers();
    } catch (error) {
      $("memberStatus").textContent = error.message;
    }
  });

  $("studentForm").addEventListener("submit", (event) => {
    event.preventDefault();
    const name = $("studentName").value.trim();
    const volunteerId = $("studentId").value.replace(/\s+/g, "");
    if (!name) {
      $("studentStatus").textContent = "请填写姓名。";
      return;
    }
    if (!/^\d{18}$/.test(volunteerId)) {
      $("studentStatus").textContent = "志愿者编号要是 18 位数字。";
      return;
    }
    if (looksLikeNationalId(volunteerId)) {
      $("studentStatus").textContent = "这看起来是身份证号，不是志愿汇的志愿者编号。";
      return;
    }
    const people = getRoster().filter((person) => person.volunteerId !== volunteerId);
    people.push({ name, volunteerId });
    people.sort((left, right) => left.volunteerId.localeCompare(right.volunteerId));
    saveRoster(people);
    $("studentName").value = "";
    $("studentId").value = "";
    $("studentQuery").value = "";
    $("studentStatus").textContent = `已加入 ${name}。`;
    paintStudents();
  });

  $("studentQuery").addEventListener("input", paintStudents);

  $("orgRosterFile").addEventListener("change", async (event) => {
    const file = event.target.files?.[0];
    event.target.value = "";
    if (!file) return;
    const parsed = parseRoster(await file.arrayBuffer());
    if (!parsed.people.length) {
      $("studentStatus").textContent = parsed.error || "没有读出姓名和志愿者编号。";
      return;
    }
    const byId = new Map(getRoster().map((person) => [person.volunteerId, person]));
    parsed.people.forEach((person) => byId.set(person.volunteerId, person));
    const people = [...byId.values()].sort((left, right) => left.volunteerId.localeCompare(right.volunteerId));
    saveRoster(people);
    $("studentStatus").textContent = parsed.error
      ? `已并入 ${parsed.people.length} 人。${parsed.error}`
      : `已并入 ${parsed.people.length} 人。`;
    paintStudents();
  });

  $("orgClearRoster").addEventListener("click", () => {
    clearRoster();
    $("studentStatus").textContent = "名单已清空。";
    paintStudents();
  });

  return { render };
}
