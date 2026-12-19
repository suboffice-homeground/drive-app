// 차량 이용 신청 화면: 법인차량 예약, 개인차량 이용 계획, 예약 현황, 신청 기록. 모바일·일반 사원 웹·관리자가 같이 쓴다
const RV_STATE = { "승인": "ok", "승인 대기": "warn", "반려": "danger", "운행 중": "info", "운행 완료": "neutral" };

function mountReserve(root, getUser, { admin = false, onChange = () => {} } = {}) {
  const OPEN = 7, CLOSE = 22;  // 시간표에 보이는 시간. 그 밖의 시간이나 며칠짜리는 시작·종료에 직접 적는다
  const PLACE = { rvOrigin: "출발지", rvVia: "경유지", rvDest: "도착지" };
  const first = new Date();
  first.setHours(first.getHours() + 1, 0, 0, 0);
  let kind = "법인", days = 7, from = today(), carId = "", cars = [], all = [], mine = [], trips = [], editing = null,
    drag = null, block = null, estimate = "", map = null, pin = "rvDest";

  root.innerHTML = `
    <section class="panel">
      <div class="head"><h2 id="rvTitle">차량 이용 신청</h2><div class="row"><span id="rvMode"></span>
        <button type="button" class="btn primary" data-act="send" id="rvSend">신청</button></div></div>
      <div class="tabs" id="rvKind"><button type="button" data-rk="법인">법인차량 예약</button><button type="button" data-rk="개인">개인차량 이용 계획</button></div>
      <p id="rvMsg" class="note" role="alert"></p>
      <div id="rvCars" class="cars"></div>
      <label id="rvCarRow">내 차량 (번호와 차종)<input id="rvCar" maxlength="40" list="rvMyCars" placeholder="예: 11마 1111 모닝"></label>
      <datalist id="rvMyCars"></datalist>
      <div class="head slothead"><strong id="rvWeek"></strong><div class="row">
        <div class="tabs" id="rvDays"><button type="button" data-days="3">3일</button><button type="button" data-days="7">7일</button></div>
        <button type="button" class="btn secondary" data-act="prev">이전</button><button type="button" class="btn secondary" data-act="next">다음</button>
        <button type="button" class="btn secondary" data-act="clear">시간 다시</button></div></div>
      <div id="rvSlots"></div>
      <p class="note"><span class="badge danger">연한 빨강</span> 칸은 이미 예약된 시간이라 고를 수 없습니다. 옆으로 끌면 출발과 도착 시각이 정해지고, 같은 날 떨어진 시간을 한 번 더 끌면 사이가 경유지에 머무는 시간이 됩니다</p>
      <div class="grid2">
        <label>출발 시각<input type="datetime-local" id="rvStart" value="${local(first)}"></label>
        <label>도착 시각<input type="datetime-local" id="rvEnd" value="${local(new Date(first.getTime() + 2 * 3600e3))}"></label>
        <label>출발지<input id="rvOrigin" maxlength="80" value="${esc(meta.home)}"></label>
        <label>도착지<input id="rvDest" maxlength="80" placeholder="예: 수원 고객사"></label>
        <label>경유지 (있을 때만)<input id="rvVia" maxlength="80"></label>
        <label>예상 통행료 등 (원)<input id="rvCost" type="number" inputmode="numeric" min="0" step="1"></label>
      </div>
      <div class="row slothead"><button type="button" class="btn secondary" data-act="map">지도에서 고르기</button><span id="rvEst" class="badge neutral">예상 거리·시간 -</span></div>
      <div id="rvMapBox" hidden><div class="tabs" id="rvPin">${Object.entries(PLACE).map(([k, n]) => `<button type="button" data-pin="${k}">${n}</button>`).join("")}</div>
        <div id="rvMap"></div></div>
    </section>
    <section class="panel"><div class="head"><h2>예약 현황</h2><span class="note">운행 중인 것과 예정된 것</span></div><div id="rvMine" class="cars"></div></section>
    <section class="panel"><div class="head"><h2>신청 기록</h2></div><div id="rvLog" class="cars"></div></section>`;

  const say = (text, cls = "") => { $("rvMsg").className = "note " + cls; $("rvMsg").textContent = text; };
  const on = (id, key, cur) => $(id).querySelectorAll("button").forEach(b => b.classList.toggle("on", b.dataset[key] === String(cur)));
  const plus = (day, n) => { const d = new Date(day + "T12:00"); d.setDate(d.getDate() + n); return local(d).slice(0, 10); };
  const hour = (day, h) => h === 24 ? plus(day, 1) + "T00:00" : `${day}T${pad(h)}:00`;
  // 고른 차량에서 이 시간과 겹치는 예약. 반려된 신청과 지금 고치는 예약은 자리를 막지 않는다
  const hits = (a, b) => kind === "법인" ? all.filter(r => r.vehicle_id === carId && r.status !== "반려" && r.id !== (editing && editing.id) && r.start < b && a < r.end) : [];

  function drawSlots() {
    const s = $("rvStart").value, e = $("rvEnd").value, now = local(new Date());
    const hours = Array.from({ length: CLOSE - OPEN }, (_, i) => OPEN + i), week = Array.from({ length: days }, (_, i) => plus(from, i));
    $("rvWeek").textContent = `${kind === "법인" ? (cars.find(c => c.id === carId) || {}).plate || "" : "내 일정"} ${when(week[0] + "T00:00").split(" ")[0]} ~ ${when(week.at(-1) + "T00:00").split(" ")[0]}`;
    on("rvDays", "days", days);
    $("rvSlots").innerHTML = `<table class="slots"><thead><tr><th></th>${hours.map(h => `<th>${h}</th>`).join("")}</tr></thead><tbody>${week.map(d =>
      `<tr><th>${when(d + "T00:00").split(" ")[0]} ${"일월화수목금토"[new Date(d + "T12:00").getDay()]}</th>${hours.map(h => {
        const a = hour(d, h), b = hour(d, h + 1), hit = hits(a, b)[0], gap = block && block.gap && block.gap[0] <= a && b <= block.gap[1];
        const cls = hit ? "busy" : b <= now ? "past" : gap ? "sel via" : a < e && s < b ? "sel" : "";
        return `<td data-day="${d}" data-h="${h}" class="${cls}" title="${hit ? esc(`${hit.user} ${span(hit)}`) : `${h}:00`}"></td>`;
      }).join("")}</tr>`).join("")}</tbody></table>`;
  }

  function pickTime(day, a, b) {
    let s = hour(day, a), e = hour(day, b + 1), note = "";
    if (block && block.day === day && !block.gap) {  // 같은 날 두 번째로 끌었다: 붙어 있으면 늘리고, 떨어져 있으면 사이를 경유지로 본다
      const gap = s > block.end ? [block.end, s] : e < block.start ? [e, block.start] : null;
      const all2 = [s < block.start ? s : block.start, e > block.end ? e : block.end];
      if (hits(...all2).length) note = "사이에 다른 예약이 있어 새로 고른 시간만 남겼습니다";
      else {
        [s, e] = all2;
        block = { day, start: s, end: e, gap };
        if (gap) note = `경유지에 머무는 시간: ${gap[0].slice(11)}~${gap[1].slice(11)}. 경유지를 적어 주세요`;
      }
    }
    if (!block || block.start !== s || block.end !== e) block = { day, start: s, end: e, gap: null };
    $("rvStart").value = s; $("rvEnd").value = e;
    say(note);
    refreshCars();
  }

  // 끌기는 옆으로만 한다. 모바일에서 위아래로 밀면 화면이 그대로 넘어간다(touch-action: pan-y)
  const cellAt = ev => { const c = document.elementFromPoint(ev.clientX, ev.clientY); return c && c.closest(".slots td"); };
  $("rvSlots").onpointerdown = ev => {
    const c = ev.target.closest("td");
    if (!c || c.matches(".busy, .past")) return;
    ev.preventDefault();
    drag = { day: c.dataset.day, a: Number(c.dataset.h), b: Number(c.dataset.h) };
    c.classList.add("sel");
    $("rvSlots").setPointerCapture(ev.pointerId);
  };
  $("rvSlots").onpointermove = ev => {
    const c = drag && cellAt(ev);
    if (!c || c.dataset.day !== drag.day) return;
    const row = [...c.parentElement.querySelectorAll("td")], h = Number(c.dataset.h), lo = Math.min(drag.a, h), hi = Math.max(drag.a, h);
    const inside = x => Number(x.dataset.h) >= lo && Number(x.dataset.h) <= hi;
    if (row.some(x => inside(x) && x.matches(".busy, .past"))) return;  // 예약된 칸은 넘어가지 못한다
    drag.b = h;
    row.forEach(x => !x.matches(".busy, .past") && x.classList.toggle("sel", inside(x)));
  };
  $("rvSlots").onpointerup = () => { if (drag) { const d = drag; drag = null; pickTime(d.day, Math.min(d.a, d.b), Math.max(d.a, d.b)); } };
  $("rvSlots").onpointercancel = () => { drag = null; drawSlots(); };

  // 차량마다 고른 시간에 비는지, 누가 잡았는지, 언제부터 되는지 보여 준다
  async function refreshCars() {
    on("rvKind", "rk", kind);
    $("rvCars").hidden = kind !== "법인"; $("rvCarRow").hidden = kind !== "개인";
    $("rvMode").innerHTML = editing ? `<span class="badge warn">변경 중</span> <button type="button" class="btn secondary" data-act="stop">변경 그만</button>` : "";
    $("rvSend").textContent = editing ? "변경 저장" : admin ? "예약 (바로 승인)" : "신청";
    const s = $("rvStart").value, e = $("rvEnd").value;
    let free = [];
    if (s && e && s < e) free = await api(`/api/availability?start=${encodeURIComponent(s)}&end=${encodeURIComponent(e)}${editing ? "&skip=" + editing.id : ""}`);
    else say("도착 시각이 출발 시각보다 늦어야 합니다", "err");
    $("rvCars").innerHTML = cars.map(c => {
      const f = free.find(x => x.id === c.id) || { free: true, conflicts: [] };
      return `<div class="car${c.id === carId ? " on" : ""}${f.free ? "" : " busy"}">
        <div><strong>${esc(c.plate)}</strong> ${esc(c.model)} <span class="badge ${f.free ? "ok" : "danger"}">${f.free ? "예약 가능" : "예약 겹침"}</span>${
          c.driver ? ` <span class="badge info">${esc(c.driver)} 운행 중</span>` : ""}
          ${c.id === carId ? `<p class="note">마지막 계기판 ${c.last_km == null ? "기록 없음" : num(c.last_km) + " km"}</p>` : ""}
          ${f.conflicts.map(r => `<p class="note err">${esc(r.user)} 님 예약 ${span(r)}</p>`).join("")}</div>
        <div class="row">${f.free ? "" : `<button type="button" class="btn secondary" data-act="shift" data-at="${f.next_free}" data-id="${c.id}">${when(f.next_free)}부터 가능</button>`}
          ${c.id === carId ? `<span class="badge info">선택됨</span>` : `<button type="button" class="btn secondary" data-act="car" data-id="${c.id}">선택</button>`}</div></div>`;
    }).join("") || `<p class="empty">등록된 법인차량이 없습니다</p>`;
    drawSlots();
  }

  const card = (r, act) => `<div class="car"><div><strong>${span(r)}</strong> <span class="badge ${RV_STATE[r.now]}">${r.now}</span> <span class="badge neutral">${r.kind}차량</span>
      <p class="note">${esc(r.plate)} ${esc(r.model)} · ${[r.origin, r.via, r.destination].filter(Boolean).map(esc).join(" → ") || "행선지 미입력"}${r.estimate ? ` · ${esc(r.estimate)}` : ""}${r.cost ? ` · 통행료 등 ${num(r.cost)}원` : ""}</p>
      ${r.reason ? `<p class="note err">반려 사유: ${esc(r.reason)}</p>` : ""}</div>
    ${act && !r.now.startsWith("운행") ? `<div class="row"><button type="button" class="btn secondary" data-act="edit" data-id="${r.id}">${r.now === "반려" ? "고쳐서 다시 신청" : "변경"}</button>
      <button type="button" class="btn secondary" data-act="cancel" data-id="${r.id}">취소</button></div>` : ""}</div>`;

  async function refresh() {
    const who = encodeURIComponent(getUser());
    let vs;
    [all, vs, trips] = await Promise.all([api("/api/reservations"), api("/api/vehicles?owner=" + who), api("/api/trips?user=" + who)]);
    cars = vs.filter(c => c.kind === "법인");
    if (!cars.some(c => c.id === carId)) carId = cars.length ? cars[0].id : "";
    const own = vs.filter(c => c.kind === "개인").map(c => `${c.plate} ${c.model}`);
    $("rvMyCars").innerHTML = own.map(c => `<option value="${esc(c)}">`).join("");
    if (!$("rvCar").value && own.length) $("rvCar").value = own[0];
    const now = local(new Date());
    mine = all.filter(r => r.user === getUser()).map(r => {
      const t = trips.find(x => x.reservation_id === r.id);
      return { ...r, now: !t ? r.status : t.end_at ? "운행 완료" : "운행 중" };
    });
    $("rvMine").innerHTML = mine.filter(r => r.now === "운행 중" || (r.end >= now && ["승인", "승인 대기"].includes(r.now))).map(r => card(r, true)).join("")
      || `<p class="empty">운행 중이거나 예정된 신청이 없습니다</p>`;
    $("rvLog").innerHTML = [...mine].reverse().map(r => card(r, r.now === "반려" && r.end >= now)).join("") || `<p class="empty">신청한 기록이 없습니다</p>`;
    await refreshCars();
  }

  // 구간을 적으면 지도 경로로 예상 편도 거리, 시간, 유류비를 보여 준다
  async function guess() {
    estimate = "";
    const q = { origin: $("rvOrigin").value.trim(), via: $("rvVia").value.trim(), destination: $("rvDest").value.trim() };
    const show = (cls, text) => { $("rvEst").className = "badge " + cls; $("rvEst").textContent = text; };
    if (!q.origin || !q.destination) return show("neutral", "예상 거리·시간 -");
    show("neutral", "예상 거리 찾는 중");
    try {
      const r = await api("/api/estimate?" + new URLSearchParams(q));
      if (r.km == null) return show("warn", r.missing.length ? `지도에서 못 찾음: ${r.missing.join(", ")}` : "경로를 찾지 못했습니다");
      estimate = `편도 ${num(r.km)} km · 약 ${r.minutes >= 60 ? Math.floor(r.minutes / 60) + "시간 " : ""}${r.minutes % 60}분 · 유류비 ${num(r.fuel)}원`;
      show("info", estimate);
    } catch (e) { show("warn", e.message); }
  }

  function openMap() {
    $("rvMapBox").hidden = !$("rvMapBox").hidden;
    if ($("rvMapBox").hidden) return;
    if (typeof L === "undefined") { $("rvMap").textContent = "지도를 불러오지 못했습니다. 주소를 직접 적어 주세요"; return; }
    on("rvPin", "pin", pin);
    if (!map) {
      map = L.map("rvMap").setView([meta.settings.home_lat, meta.settings.home_lon], 10);
      L.tileLayer("https://tile.openstreetmap.org/{z}/{x}/{y}.png", { maxZoom: 18, attribution: "&copy; OpenStreetMap contributors" }).addTo(map);
      const marks = {};
      map.on("click", async ev => {
        const field = pin, p = ev.latlng.wrap();
        marks[field] = (marks[field] || L.circleMarker(p, { radius: 8, weight: 3, color: "#003B90", fillColor: "#FFFFFF", fillOpacity: 1 }).addTo(map)).setLatLng(p).bindTooltip(PLACE[field], { permanent: true });
        say("주소 찾는 중");
        try {
          $(field).value = (await api(`/api/place?lat=${p.lat}&lon=${p.lng}`)).name;
          say(`${PLACE[field]}: ${$(field).value}`, "ok");
          guess();
        } catch (e) { say(e.message, "err"); }
      });
    }
    map.invalidateSize();
  }

  // 예약 하나를 신청서로 불러와 고친다. 사원이 고치면 다시 승인을 받는다
  function edit(r) {
    editing = r; kind = r.kind; block = null;
    if (r.vehicle_id) carId = r.vehicle_id; else $("rvCar").value = r.plate;
    from = r.start.slice(0, 10) > today() ? r.start.slice(0, 10) : today();
    for (const [id, f] of [["rvStart", "start"], ["rvEnd", "end"], ["rvOrigin", "origin"], ["rvVia", "via"], ["rvDest", "destination"]]) $(id).value = r[f];
    $("rvCost").value = r.cost || "";
    guess(); refreshCars();
    say(admin ? "내용을 고친 뒤 '변경 저장'을 누르세요" : "내용을 고친 뒤 '변경 저장'을 누르세요. 다시 승인을 받습니다");
    root.scrollIntoView();
  }

  for (const id of ["rvStart", "rvEnd"]) $(id).onchange = () => {
    if (id === "rvStart" && $("rvEnd").value <= $("rvStart").value && $("rvStart").value) $("rvEnd").value = local(new Date(new Date($("rvStart").value).getTime() + 2 * 3600e3));
    block = null; say(""); refreshCars();
  };
  for (const id of Object.keys(PLACE)) $(id).onchange = guess;

  root.onclick = async e => {
    const d = e.target.dataset;
    if (d.rk) { kind = d.rk; block = null; return refreshCars(); }
    if (d.days) { days = Number(d.days); return drawSlots(); }
    if (d.pin) { pin = d.pin; return on("rvPin", "pin", pin); }
    const act = d.act;
    if (!act || (act === "cancel" && !armed(e.target, "한 번 더 누르면 취소"))) return;
    if (act === "map") return openMap();
    if (act === "prev" || act === "next") { from = plus(from, act === "next" ? days : -days); return drawSlots(); }
    if (act === "clear") { block = null; $("rvEnd").value = $("rvStart").value = ""; return drawSlots(); }
    if (act === "car") { carId = d.id; block = null; return refreshCars(); }
    if (act === "shift") {
      const length = new Date($("rvEnd").value) - new Date($("rvStart").value);
      carId = d.id; block = null;
      $("rvStart").value = d.at; $("rvEnd").value = local(new Date(new Date(d.at).getTime() + length));
      return refreshCars();
    }
    if (act === "edit") return edit(mine.find(r => r.id === d.id));
    try {
      let done = "";
      if (act === "send") {
        if (!$("rvStart").value || !$("rvEnd").value) throw new Error("시간표에서 시간을 끌어 고르거나 출발·도착 시각을 적어 주세요");
        if (!$("rvDest").value.trim()) throw new Error("도착지를 입력해 주세요");
        const body = { vehicle_id: kind === "법인" ? carId : "", car: $("rvCar").value.trim(), user: getUser(), start: $("rvStart").value, end: $("rvEnd").value,
          origin: $("rvOrigin").value.trim(), via: $("rvVia").value.trim(), destination: $("rvDest").value.trim(), estimate, cost: Math.trunc(Number($("rvCost").value || 0)) };
        const r = await postJSON(`/api/reservations${editing ? "/" + editing.id : ""}${admin ? "?admin=true" : ""}`, body, editing ? "PUT" : "POST");
        done = `${editing ? "변경했습니다" : admin ? "예약했습니다" : "신청했습니다"}: ${r.plate} ${span(r)} · ${r.status}`;
        editing = null; block = null;
      } else if (act === "stop") {
        editing = null;
      } else if (act === "cancel") {
        await api(`/api/reservations/${d.id}?user=${encodeURIComponent(getUser())}`, { method: "DELETE" });
        if (editing && editing.id === d.id) editing = null;
        done = "신청을 취소했습니다";
      }
      await refresh();
      await onChange();  // 관리자 화면의 승인 대기와 전체 현황을 같이 고친다
      say(done, "ok");
    } catch (err) {
      await refresh();
      say(err.message, "err");
    }
  };

  return { refresh: async () => { editing = null; say(""); await refresh(); }, edit };
}
