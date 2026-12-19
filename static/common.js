// 여러 화면이 같이 쓰는 것만 둔다
const $ = id => document.getElementById(id);
const esc = s => String(s ?? "").replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const num = n => Number(n || 0).toLocaleString("ko-KR");
const LABEL = {
  user: "사용자", vehicle_id: "차량", start_at: "출발 일시", end_at: "도착 일시", origin: "출발지", via: "경유지",
  destination: "목적지", project: "프로젝트", start_img: "출발 계기판 사진", end_img: "도착 계기판 사진",
  start_km: "출발 거리", end_km: "도착 거리", doc_no: "업무 문서번호", account: "계정과목", trip_type: "외근/출장",
  client: "업체명", memo: "적요", toll: "통행요금", parking: "주차요금", daily: "일비", holiday: "휴일 근무", etc: "기타",
  plate: "차량 번호", model: "차종", start: "시작 시각", end: "종료 시각", day: "날짜",
  liters: "주유량", amount: "주유금액", card: "결제 카드", rate: "유류비 단가", road_gap: "이상 주행 기준",
  reason: "사유", place: "경유지", km: "누적 거리", at: "일시", maint_warn: "주의 기준", maint_due: "정비 필요 기준", cost: "예상 통행료", car: "내 차량", login: "아이디(영문·숫자 3자 이상)", password: "비밀번호(4자 이상)", name: "이름(2자 이상)", dept: "부서",
};
// 개인차량 정산서에 직접 적는 금액 칸과 글자 칸
const COSTS = ["toll", "parking", "daily", "holiday", "etc"];
const PERSONAL = ["doc_no", "account", "trip_type", "client", "memo"];

// 앱(/m)과 앱 로그인 화면에서 보내는 요청에는 표시를 붙인다. 서버가 웹 로그인과 앱 로그인을 따로 다룬다
const IN_APP = location.pathname === "/m" || new URLSearchParams(location.search).get("next") === "/m";
async function api(url, opts = {}) {
  const r = await fetch(url, IN_APP ? { ...opts, headers: { ...opts.headers, "X-App": "1" } } : opts);
  const body = await r.json().catch(() => ({}));
  if (r.ok) return body;
  // 로그인이 풀렸으면 로그인 화면으로 보낸다
  if (r.status === 401 && location.pathname !== "/login") { location.href = "/login?next=" + location.pathname; return new Promise(() => {}); }
  const d = body.detail;
  // 입력 검증 오류(422)는 어느 칸인지 한글 이름으로 바꿔 보여준다
  throw new Error(Array.isArray(d)
    ? "다시 확인할 항목: " + [...new Set(d.map(e => LABEL[e.loc.at(-1)] || e.loc.at(-1)))].join(", ")
    : d || `요청 실패 (${r.status})`);
}
const postJSON = (url, data, method = "POST") => api(url, { method, headers: { "Content-Type": "application/json" }, body: JSON.stringify(data) });
// value를 따로 적는 까닭: 양식의 '외    근'처럼 띄어쓰기가 여러 칸인 보기도 그대로 저장하려고
const options = (list, selected) => list.map(v => `<option value="${esc(v)}"${v === selected ? " selected" : ""}>${esc(v)}</option>`).join("");

// 프로젝트 칸: 두 글자부터 ERP에서 찾아 보기로 띄운다. ERP가 안 되면 적은 그대로 저장된다
function findProjects(input, basic) {
  const list = document.createElement("datalist");
  list.id = "projectList"; input.after(list); input.setAttribute("list", list.id);
  const fill = names => { list.innerHTML = [...new Set(names)].map(n => `<option value="${esc(n)}"></option>`).join(""); };
  let timer;
  fill(basic);
  input.addEventListener("input", () => {
    clearTimeout(timer);
    const q = input.value.trim();
    if (q.length < 2 || q.length > 50) return fill(basic);
    timer = setTimeout(() => api("/api/erp/projects?q=" + encodeURIComponent(q)).then(r => { if (input.value.trim() === q) fill([...r, ...basic]); }, () => {}), 300);
  });
}

// 앞서 다른 사람으로 쓰던 이름이 남아 있으면 지운다. 일반 사원은 자기 이름만 고를 수 있다
const fixUser = meta => { if (!meta.employees.some(e => e.name === localStorage.user)) localStorage.user = meta.employees[0].name; };
const logout = () => postJSON("/api/logout", {}).then(() => { location.href = IN_APP ? "/login?next=/m" : "/login"; });

// 날짜와 시각. 저장 값은 "2026-12-19T13:00" 꼴이다
const pad = n => String(n).padStart(2, "0");
const local = d => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}T${pad(d.getHours())}:${pad(d.getMinutes())}`;
const today = () => local(new Date()).slice(0, 10);
const when = s => `${Number(s.slice(5, 7))}/${Number(s.slice(8, 10))} ${s.slice(11, 16)}`;
const span = r => `${when(r.start)}~${r.start.slice(0, 10) === r.end.slice(0, 10) ? r.end.slice(11, 16) : when(r.end)}`;
// 사진 촬영 시각. 사진에 시각이 없으면 '미확인'이라 적고 업로드 시각과 구분한다
const shotTime = (taken, uploaded) => taken ? `촬영 ${when(taken)}` : uploaded ? `촬영 시각 미확인 · 업로드 ${when(uploaded)}` : "";
// 지우기·취소 버튼은 두 번 눌러야 실행한다
const armed = (b, text) => b.dataset.armed ? true : (b.dataset.armed = "1", b.textContent = text, false);
