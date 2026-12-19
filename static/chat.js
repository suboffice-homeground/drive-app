// AI 업무 도우미(팀원이 만든 시험판의 챗봇을 옮겼다). 웹 화면 오른쪽 아래 버튼으로 연다
document.body.insertAdjacentHTML("beforeend", `
<button type="button" class="btn primary chat-open" id="chatOpen" aria-controls="chat">AI 도우미</button>
<section class="chat" id="chat" aria-label="AI 업무 도우미" hidden>
  <div class="head"><h2>AI 업무 도우미</h2><button type="button" class="btn secondary" id="chatClose">닫기</button></div>
  <div class="chat-log" id="chatLog" role="log" tabindex="0">
    <div class="row" id="chatAsk">${["승인 대기 예약은 몇 건이야?", "정비는 언제 해야 해?", "개인차량 경비는 어떻게 계산해?"].map(q => `<button type="button" class="btn secondary">${q}</button>`).join("")}</div></div>
  <form id="chatForm"><input name="q" maxlength="500" required autocomplete="off" aria-label="질문" placeholder="예약, 운행, 경비, 정비를 물어보세요"><button class="btn primary">보내기</button></form>
  <p class="note">이름 같은 개인정보는 적지 마세요</p>
</section>`);
const chatOpen = on => { $("chat").hidden = !on; $("chatOpen").hidden = on; (on ? $("chatForm").q : $("chatOpen")).focus(); };
const chatSay = (who, text) => {
  const p = document.createElement("p");
  p.className = who; p.textContent = text;
  $("chatLog").append(p); p.scrollIntoView({ block: "nearest" });
  return p;
};
$("chatOpen").onclick = () => chatOpen(true);
$("chatClose").onclick = () => chatOpen(false);
$("chat").addEventListener("keydown", e => { if (e.key === "Escape") chatOpen(false); });
$("chatAsk").onclick = e => { if (e.target.tagName === "BUTTON" && !$("chatForm").lastElementChild.disabled) { $("chatForm").q.value = e.target.textContent; $("chatForm").requestSubmit(); } };
$("chatForm").onsubmit = async e => {
  e.preventDefault();
  const form = e.target, question = form.q.value.trim(), send = form.lastElementChild;
  if (!question) return;
  form.q.value = ""; send.disabled = true;
  chatSay("ask", question);
  const p = chatSay("answer", "답을 찾는 중입니다");
  try {
    const r = await postJSON("/api/chat", { question });
    p.textContent = r.answer;
    p.append(Object.assign(document.createElement("small"), { textContent: r.source }));
  } catch (err) { p.textContent = err.message; p.classList.add("err"); }
  send.disabled = false; p.scrollIntoView({ block: "nearest" }); form.q.focus();
};
