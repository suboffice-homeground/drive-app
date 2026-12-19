"""점검: ..\\starter\\.venv\\Scripts\\python test_app.py  (AI와 지도 서비스 호출 없이 코드 규칙만 본다)"""
import io
import itertools
import os
import tempfile
from datetime import date, datetime

os.environ["DATA_DIR"] = tempfile.mkdtemp()

from fastapi import HTTPException  # noqa: E402
from openpyxl import load_workbook  # noqa: E402

import app  # noqa: E402

app.LOOKUP = False  # 저장할 때 지도 서비스를 부르지 않는다
N = itertools.count(1)
REAL = app.geocode, app.route  # 아래에서 가짜로 바꿨다가 되돌린다


def fails(code, fn, *a, **k):
    try:
        fn(*a, **k)
    except HTTPException as e:
        assert e.status_code == code, (e.status_code, e.detail)
        return e.detail
    raise AssertionError(f"{code} 오류가 나와야 하는데 통과함")


def pic():
    return f"{next(N):032x}.jpg"  # 운행마다 다른 사진


def kinds(t):
    return [(c["field"], c["level"]) for c in t["checks"]]


def book_of(response):
    return load_workbook(io.BytesIO(response.body))


# ---------- 차량 ----------
# 법인차량은 처음부터 목록이 있고, 차량 번호가 겹치면 막는다
corp = app.list_vehicles()
assert len(corp) >= 3 and all(v["kind"] == "법인" for v in corp)
car, car2 = corp[0], corp[1]
fails(409, app.add_vehicle, app.VehicleIn(plate=car["plate"][:3] + " " + car["plate"][3:], model="중복"))  # 띄어쓰기만 다른 번호
new = app.add_vehicle(app.VehicleIn(plate="78라 1234", model="스타리아"))
assert app.edit_vehicle(new["id"], app.VehicleIn(plate="78라 1234", model="스타리아 9인승"))["model"] == "스타리아 9인승"
app.delete_vehicle(new["id"])
assert new["id"] not in [v["id"] for v in app.list_vehicles()]

# 개인차량은 등록한 사람에게만 보인다
fails(400, app.add_vehicle, app.VehicleIn(plate="11마 1111", model="모닝", kind="개인"))
mine = app.add_vehicle(app.VehicleIn(plate="11마 1111", model="모닝", kind="개인", owner="김민수"))
assert mine["id"] in [v["id"] for v in app.list_vehicles(owner="김민수")]
assert mine["id"] not in [v["id"] for v in app.list_vehicles(owner="이서연")]


# ---------- 운행 기록 ----------
def trip(**over):
    day = over.pop("day", "2026-12-18")
    base = dict(user="김민수", vehicle_id=car["id"], start_at=f"{day}T09:00", end_at=f"{day}T10:00", origin="본사",
                destination="수원 고객사", project="사내 공통", start_img=pic(), start_km=45210, end_img=pic(), end_km=45262)
    return app.TripIn(**{**base, **over})


a = app.create_trip(trip())
assert (a["distance"], a["status"], a["checks"], a["kind"], a["dept"]) == (52, "미확인", [], "법인", "재무팀")
fails(400, app.create_trip, trip(destination=""))
fails(400, app.create_trip, trip(destination="", end_img="", end_at=None, end_km=None))  # 목적지는 출발할 때 적는다

# 출발만 먼저 저장하고(운행 중), 도착하면 마저 채운다. 출발 때 적은 목적지는 그대로 남는다
b = app.create_trip(trip(day="2026-12-19", start_km=45262, end_img="", end_at=None, end_km=None))
assert (b["status"], b["distance"], b["end_at"]) == ("운행 중", None, "")
assert {v["id"]: v["driver"] for v in app.list_vehicles()} == {car["id"]: "김민수", car2["id"]: "", corp[2]["id"]: ""}  # 누가 타고 나갔는지
b = app.finish_trip(b["id"], app.FinishIn(end_img=pic(), end_km=45300, end_at="2026-12-19T10:00"))
assert (b["status"], b["distance"], b["checks"], b["destination"]) == ("미확인", 38, [], "수원 고객사")

# 직전 도착 45,300과 이번 출발 45,330 사이 30km가 사라졌다 -> 알리고, '미기록 운행'으로 채우면 숫자가 다시 이어진다
c = app.create_trip(trip(day="2026-12-20", start_km=45330, end_km=45400))
assert kinds(c) == [("start_km", "warn")] and c["gap_km"] == 30 and "30km" in c["checks"][0]["msg"]
g = app.fill_gap(c["id"])
assert (g["start_km"], g["end_km"], g["distance"], g["gap"], g["user"]) == (45300, 45330, 30, True, "미확인")
assert app.one_trip(c["id"])["checks"] == []
fails(400, app.fill_gap, c["id"])

# 개인차량: 유류환산 = 거리 x 190원, 여기에 통행요금·주차요금 등을 더한다. 이어짐 검사는 하지 않는다
p = app.create_trip(trip(vehicle_id=mine["id"], start_km=1000, end_km=1040, toll=3400, parking=2000,
                         account="여비교통비", trip_type="국내출장", via="오창", doc_no="DOC-1"))
assert (p["kind"], p["fuel"], p["expense"], p["checks"]) == ("개인", 7600, 13000, [])
p2 = app.create_trip(trip(vehicle_id=mine["id"], day="2026-12-19", start_km=2000, end_km=2010))
assert p2["checks"] == []
fails(403, app.create_trip, trip(user="이서연", vehicle_id=mine["id"]))  # 남의 개인차량
fails(400, app.create_trip, trip(vehicle_id=mine["id"], origin=""))  # 개인차량 증빙에는 출발지가 있어야 한다
e = app.create_trip(trip(day="2026-12-21", start_km=45400, end_km=45410, toll=5000))  # 법인차량에는 정산 금액을 받지 않는다
assert e["expense"] == 0

# AI가 처음 읽은 값과 최종 값이 다르면 그 칸만 잡는다. 관리자가 고쳐도 AI 값은 남는다
d = app.create_trip(trip(day="2026-12-22", start_km=45410, ai_start_km=45410, end_km=45470, ai_end_km=46010))
assert d["ai_diff"] == ["end"]
d = app.edit_trip(d["id"], app.EditIn(user="김민수", start_at="2026-12-22T09:00", end_at="2026-12-22T10:30",
                                      start_km=45410, end_km=45470, origin="본사", destination="수원시청"))
assert (d["ai_end_km"], d["ai_diff"], d["destination"], d["end_at"]) == (46010, ["end"], "수원시청", "2026-12-22T10:30")

# 한 번에 너무 멀리 간 기록은 숫자를 다시 보라고 한다
far = app.create_trip(trip(day="2026-12-23", start_km=45470, end_km=46200, end_at="2026-12-23T19:00"))
assert kinds(far) == [("end_km", "warn")]

# 조회: 사용자, 차량, 구분, 기간. 차량 목록은 마지막 도착 거리를 같이 준다
assert len(app.trips(user="김민수", kind="개인")) == 2
assert {t["id"] for t in app.trips(vehicle_id=car["id"], date_from="2026-12-19", date_to="2026-12-19")} == {b["id"], g["id"]}
assert {v["id"]: v for v in app.list_vehicles()}[car["id"]]["last_km"] == 46200


# ---------- 이상 기록: 막지 않고 표시한다 (둘째 차량) ----------
def odd(**over):
    return app.create_trip(trip(vehicle_id=car2["id"], **over))


inv = odd(day="2026-11-01", start_km=5000, end_km=4990)  # 거리 역전
assert inv["distance"] is None and kinds(inv) == [("end_km", "err")]
late = odd(day="2026-11-02", start_km=4990, end_km=5010, end_at="2026-11-02T08:00")  # 출발 전에 도착
assert kinds(late) == [("end_at", "err")]
same = pic()
zero = odd(day="2026-11-03", start_km=5010, end_km=5010, start_img=same, end_img=same)  # 같은 사진을 두 번 -> 0km
assert kinds(zero) == [("end_km", "warn")] * 2 and "0km" in zero["checks"][0]["msg"] and "같음" in zero["checks"][1]["msg"]
d1 = odd(day="2026-11-04", start_km=5010, end_km=5050)
d2 = odd(day="2026-11-05", start_km=5010, end_km=5050)  # 같은 운행을 또 등록
assert kinds(d2) == [("start_km", "warn"), ("start_km", "err")] and "중복" in d2["checks"][0]["msg"]
app.delete_trip(d2["id"])
fast = odd(day="2026-11-06", start_km=5050, end_km=5250)  # 1시간에 200km: 시간이나 거리가 틀렸다
assert kinds(fast) == [("distance", "warn")] and "시속 200km" in fast["checks"][0]["msg"]

# 지도 경로와 견주기: 편도 93km인 곳을 186km(왕복)로 다녀오면 정상, 140km면 어느 쪽과도 46km 차이라 이상 주행
app.geocode = lambda name: {"본사": [37.27, 127.11], "오창": [36.71, 127.43]}.get(name)
app.route = lambda points: {"path": points, "road_km": 93.0}
r = odd(day="2026-11-07", start_km=5250, end_km=5436, destination="오창", end_at="2026-11-07T15:00")
app.fill_road(r["id"])
r = app.one_trip(r["id"])
assert (r["road_km"], r["checks"]) == (93.0, [])
off = odd(day="2026-11-08", start_km=5436, end_km=5576, destination="오창", end_at="2026-11-08T15:00")
app.fill_road(off["id"])
off = app.one_trip(off["id"])
assert kinds(off) == [("distance", "warn")] and "46km 차이" in off["checks"][0]["msg"]
app.put_settings(app.SettingsIn(rate=190, road_gap=50))  # 관리자가 기준을 50km로 늘리면 잡지 않는다
assert app.one_trip(off["id"])["checks"] == []
app.put_settings(app.SettingsIn(rate=190, road_gap=30))

# 운행 지도: 같은 구간은 묶어 횟수와 평균 거리를 준다. 위치를 못 찾은 이름은 따로 알려 준다
m = app.trip_map(vehicle_id=car2["id"], date_from="2026-11-07")
leg = m["legs"][0]
assert (len(m["legs"]), m["missing"], leg["stops"], leg["count"], leg["distance"], leg["avg_km"], leg["road_km"], leg["note"]) == (
    1, [], ["본사", "오창"], 2, 326, 163.0, 93.0, "")
assert leg["points"] == [[37.27, 127.11], [36.71, 127.43]] and len(leg["trips"]) == 2
app.geocode = lambda name: None
assert app.trip_map(vehicle_id=car2["id"], date_from="2026-11-07") == {"legs": [], "missing": ["본사", "오창"]}

# 반납 위치: 반납할 때 받은 위치가 본사 주차장에서 멀면 표시한다. 위치를 못 받은 반납은 '미확인'으로만 남긴다
home = app.settings()
near = odd(day="2026-11-09", start_km=5576, end_km=5600, end_lat=home["home_lat"] + 0.001, end_lon=home["home_lon"])  # 약 110m
assert near["checks"] == [] and near["return_note"].startswith("본사 반납 확인")
away = odd(day="2026-11-10", start_km=5600, end_km=5630, end_lat=home["home_lat"] + 0.05, end_lon=home["home_lon"])  # 약 5.6km
assert kinds(away) == [("return", "warn")] and "5.6km" in away["checks"][0]["msg"]
assert (app.one_trip(r["id"])["return_note"], app.one_trip(p["id"])["return_note"]) == ("반납 위치 미확인", "")  # 개인차량은 반납이 없다

# ---------- 주유, 운영 현황, 정비 주기 ----------
# 주유 정보는 법인차량에만, 카드 구분과 함께. 그 사람이 그날 한 운행에 붙는다
f1 = app.add_fuel(app.FuelIn(user="김민수", vehicle_id=car["id"], day="2026-12-18", liters=40.5, amount=68000, card="법인카드"))
assert f1["trip_id"] == a["id"]
app.add_fuel(app.FuelIn(user="이서연", vehicle_id=car["id"], day="2026-12-19", liters=10, amount=17000, card="개인카드"))
# 반납하면서 적은 주유는 그 운행에 바로 붙는다
f2 = app.add_fuel(app.FuelIn(user="김민수", vehicle_id=car["id"], day="2026-12-25", liters=5, amount=9000, card="법인카드", trip_id=c["id"]))
assert f2["trip_id"] == c["id"]
fails(400, app.add_fuel, app.FuelIn(user="김민수", vehicle_id=mine["id"], day="2026-12-18", liters=10, amount=17000, card="법인카드"))

# 운영 현황: 차량별 누적 거리, 이용 횟수, 이용자와 기간, 주유 합계와 카드 구분
st = {s["id"]: s for s in app.stats()}[car["id"]]
assert (st["distance"], st["trips"]) == (52 + 38 + 30 + 70 + 10 + 60 + 730, 7)
assert st["users"] == [{"user": "김민수", "count": 6, "first": "2026-12-18", "last": "2026-12-23"},
                       {"user": "미확인", "count": 1, "first": "2026-12-19", "last": "2026-12-19"}]
assert (st["liters"], st["fuel_amount"], st["card"]["법인카드"]["amount"], st["card"]["개인카드"]["count"]) == (55.5, 94000, 77000, 1)


# 정비 주기: 마지막 정비 뒤 달린 거리가 주의 기준을 넘으면 노랑, 정비 기준을 넘도록 안 하면 빨강. 정비를 기록하면 다시 센다
def upkeep():
    return next(v for v in app.maintenance() if v["id"] == car["id"])


assert (upkeep()["since_km"], upkeep()["state"]) == (990, "양호")  # 기본 기준은 10,000km와 30,000km
app.put_settings(app.SettingsIn(**{**app.settings(), "maint_warn": 700, "maint_due": 900}))
assert upkeep()["state"] == "정비 필요"
app.add_maintenance(app.MaintIn(vehicle_id=car["id"], day="2026-12-22", memo="엔진오일"))
assert (upkeep()["since_km"], upkeep()["state"], upkeep()["last_day"]) == (730, "주의", "2026-12-22")
app.add_maintenance(app.MaintIn(vehicle_id=car["id"], day="2026-12-23"))
assert (upkeep()["since_km"], upkeep()["state"]) == (0, "양호")
app.put_settings(app.SettingsIn(**{**app.settings(), "maint_warn": 10000, "maint_due": 30000}))

# ---------- 관리자 확인과 엑셀 ----------
# 문제 없는 건만 한 번에 확인한다: a, b, c, e, p, p2, d1, r, near. 표시가 붙은 건과 미기록 운행은 사람이 본다
assert app.verify_clean()["count"] == 9
left = {t["id"] for t in app.trips() if t["status"] == "미확인"}
assert {d["id"], far["id"], g["id"], inv["id"], off["id"], away["id"]} <= left and a["id"] not in left
assert app.verify(g["id"])["status"] == "확인"

# 운행기록부: 받은 양식 그대로, 제목에 차량, 5행부터 한 줄에 한 건. 앞 운행의 주행 후와 다음 운행의 주행 전이 이어진다
log = book_of(app.trips_xlsx(vehicle_id=car["id"])).active
assert log["A1"].value == f"업무용 차량 운행기록부 ({car['plate']} / {car['model']})" and log["A3"].value == "출 발"
assert [x.value for x in log[5]] == ["12/18", "09:00", "12/18", "10:00", "재무팀", "김민수", 45210, 45262, 52,
                                     "수원 고객사", "40.5 / 68,000", "법인"]
assert log["I11"].value == 730 and log["A12"].value == "/" and log["K6"].value == "/"
assert (log["K8"].value, log["L8"].value) == ("5 / 9,000", "법인")  # 반납 때 적은 주유
assert all(log.cell(r, 7).value == log.cell(r - 1, 8).value for r in range(6, 12))
assert len(book_of(app.trips_xlsx()).sheetnames) == 2  # 차량마다 시트 하나

# 관리자 화면의 운행기록부는 엑셀과 같은 줄을 쓴다 (화면과 엑셀이 서로 달라질 수 없다)
page = app.logbook(vehicle_id=car["id"])
assert [(b["plate"], b["model"]) for b in page] == [(car["plate"], car["model"])]
assert page[0]["rows"][0] == [x.value for x in log[5]] and len(page[0]["rows"]) == 7
assert len(app.logbook()) == 2 and app.logbook(user="없는 사람") == []
assert page[0]["cells"][0]["id"] == a["id"]  # 화면에서 줄을 눌러 그 운행을 고친다

# 개인차량 경비 정산서: 받은 양식 그대로, 10행부터. 유류환산과 합계는 양식의 수식이 계산한다
ws = book_of(app.expenses_xlsx(user="김민수")).worksheets[0]
assert (ws["A4"].value, ws["B4"].value, ws["R6"].value, ws["I8"].value) == ("재무팀", "김민수", 190, "소요거리(Km)")
assert ws["A10"].value.date() == date(2026, 12, 18)
assert [ws.cell(10, c).value for c in (3, 4, 6, 7, 8, 9, 11, 12, 13)] == ["여비교통비", "국내출장", "본사", "오창", "수원 고객사", 40, 3400, 2000, None]
assert (ws["J10"].value, ws["P10"].value, ws["I7"].value, ws["I11"].value, ws["I12"].value) == (
    "=$R$6*I10", "=SUM(J10:O10)", "=SUM(I8:I120)", 10, None)
assert sum(t["expense"] for t in app.trips(user="김민수", kind="개인")) == 13000 + 1900  # 화면 합계도 같은 식
assert book_of(app.expenses_xlsx(user="김민수", month="2026-11")).worksheets[0]["I10"].value is None


# ---------- 법인차량 예약 ----------
def at(hour):
    return datetime(2030, 1, 10, hour)


def book(**over):
    base = dict(vehicle_id=car["id"], user="김민수", start=at(13), end=at(15), destination="수원")
    return app.ReservationIn(**{**base, **over})


r1 = app.add_reservation(book())
msg = fails(409, app.add_reservation, book(user="이서연", start=at(14), end=at(16)))
assert "김민수" in msg and "15:00" in msg  # 누가 잡았는지와 언제부터 되는지 알려 준다
r2 = app.add_reservation(book(user="이서연", start=at(15), end=at(17)))  # 맞닿는 시간은 겹침이 아니다
app.add_reservation(book(user="이서연", vehicle_id=car2["id"], start=at(14), end=at(16)))  # 다른 차량은 된다
fails(400, app.add_reservation, book(start=at(15), end=at(15)))
fails(404, app.add_reservation, book(vehicle_id=mine["id"]))  # 개인차량은 예약 대상이 아니다

# 예약 가능 여부: 겹치는 차량은 누가 언제 잡았는지, 같은 길이로 언제부터 되는지 알려 준다
av = {v["id"]: v for v in app.availability(start=at(14), end=at(16))}
assert av[car["id"]]["free"] is False and [x["user"] for x in av[car["id"]]["conflicts"]] == ["김민수", "이서연"]
assert av[car["id"]]["next_free"] == "2030-01-10T17:00" and av[car2["id"]]["free"] is False
assert any(v["free"] for v in av.values())  # 세 번째 차량은 비어 있다

# 변경과 취소는 예약자만. 자기 예약 시간과는 겹침으로 보지 않는다
fails(403, app.edit_reservation, r1["id"], book(user="이서연"))
assert app.edit_reservation(r1["id"], book(start=at(12), end=at(15)))["start"] == "2030-01-10T12:00"
fails(409, app.edit_reservation, r1["id"], book(start=at(12), end=at(16)))
fails(403, app.cancel_reservation, r1["id"], user="이서연")
assert [x["id"] for x in app.reservations(user="김민수", upcoming=True)] == [r1["id"]]

# 예약은 '승인 대기'로 들어가고 관리자가 승인하거나 사유를 적어 반려한다. 반려된 예약은 자리를 막지 않는다
assert (r1["status"], r1["kind"]) == ("승인 대기", "법인")
assert app.decide_reservation(r1["id"], app.DecideIn(ok=True))["status"] == "승인"
fails(400, app.decide_reservation, r2["id"], app.DecideIn(ok=False))
assert app.decide_reservation(r2["id"], app.DecideIn(ok=False, reason="차량 정비"))["reason"] == "차량 정비"
r3 = app.add_reservation(book(user="박지훈", start=at(15), end=at(17)), admin=True)  # 반려된 자리는 다시 잡힌다. 관리자가 넣으면 바로 승인
assert r3["status"] == "승인"
app.cancel_reservation(r3["id"], admin=True)
# 개인차량 이용 계획: 법인차량 없이 구간과 내 차량만 적어 승인을 받는다
plan = app.add_reservation(book(vehicle_id="", car="11마 1111 모닝", origin="본사", destination="오창"))
assert (plan["kind"], plan["status"], plan["plate"], plan["origin"]) == ("개인", "승인 대기", "11마 1111 모닝", "본사")
fails(400, app.add_reservation, book(vehicle_id="", car=""))
app.cancel_reservation(plan["id"], user="김민수")

# 앞으로 예약이 남은 차량은 지우지 못한다. 관리자는 남의 예약도 취소할 수 있다
fails(409, app.delete_vehicle, car["id"])
app.cancel_reservation(r1["id"], admin=True)
app.cancel_reservation(r2["id"], user="이서연")
app.delete_vehicle(car["id"])
assert len(app.trips(vehicle_id=car["id"])) == 7  # 차량을 지워도 운행 기록은 남는다

# 서버에 AI 키가 없을 때: 사진 읽기만 Claude 로그인이 있는 컴퓨터의 같은 앱에 맡긴다 (READER_URL)
import asyncio  # noqa: E402
import json  # noqa: E402
from pathlib import Path  # noqa: E402

os.environ.pop("ANTHROPIC_API_KEY", None)
photo = Path(os.environ["DATA_DIR"]) / "p.jpg"
photo.write_bytes(b"jpeg")
answers = {"odometer": {"km": 4640, "unsure": True, "by": "qwen-test", "error": ""}, "fuel": {"ai": {"liters": 40.5, "amount": 68000}, "error": ""}}
sent = []
app.READER_URL = "http://reader"
app.urlopen = lambda req, timeout=0: sent.append(req) or io.BytesIO(json.dumps(answers[req.full_url.split("kind=")[1]]).encode())
r = asyncio.run(app.read_photo(photo, "odometer"))
assert (r["km"], r["unsure"], r["error"]) == (4640, True, "") and b"jpeg" in sent[0].data
assert r["by"] == "qwen-test"  # 맡긴 쪽에서 실제로 읽은 모델 이름
assert asyncio.run(app.read_photo(photo, "fuel"))["ai"] == {"liters": 40.5, "amount": 68000}
answers["cost"] = {"ai": {"item": "통행료", "amount": 4800, "unsure": []}, "error": ""}  # 통행료·주차 영수증
assert asyncio.run(app.read_photo(photo, "cost"))["ai"]["amount"] == 4800
answers["odometer"] = {"km": None, "unsure": False, "error": "AI 인식 실패: 로그인이 없습니다"}
r = asyncio.run(app.read_photo(photo, "odometer"))
assert r["km"] is None and r["error"] == "AI 인식 실패: 로그인이 없습니다"  # 못 읽으면 0이 아니라 빈 값

# ---------- 자가진단, 경유지 도착, 예외 사유 ----------
tx = app.create_trip(trip(vehicle_id=car2["id"], day="2026-12-26", start_km=100, end_img="", end_at=None, end_km=None,
                          start_issues=["타이어 상태 이상 없음"], start_lat=37.2422, start_lon=127.1332, reservation_id="r-1"))
assert ("check", "warn") in kinds(tx) and tx["start_lat"] == 37.2422 and "checklist" in app.meta()
fails(400, app.add_stop, tx["id"], app.StopIn(place="오산"))  # 출발 때 안 적은 경유지는 사유가 있어야 한다
tx = app.add_stop(tx["id"], app.StopIn(place="오산", km=120, reason="자재 긴급 전달", img=pic()))
assert ("via", "warn") in kinds(tx) and "자재 긴급 전달" in " ".join(c["msg"] for c in tx["checks"])
assert (tx["stops"][0]["planned"], tx["stops"][0]["km"]) == (False, 120)
tx = app.finish_trip(tx["id"], app.FinishIn(end_img=pic(), end_km=150, end_at="2026-12-26T12:00", reason="고객 요청으로 경유"))
assert tx["reason"] == "고객 요청으로 경유" and tx["clean"] is False
fails(400, app.add_stop, tx["id"], app.StopIn(place="오산", reason="끝난 뒤"))
assert ("via", "warn") not in kinds(app.verify(tx["id"]))  # 관리자가 확인하면 예정에 없던 경유도 사후 승인된다
ty = app.create_trip(trip(vehicle_id=car2["id"], day="2026-12-27", start_km=150, via="오산", end_img="", end_at=None, end_km=None))
ty = app.add_stop(ty["id"], app.StopIn(place="오산", km=160))  # 출발 때 적어 둔 경유지는 사유 없이 된다
assert ty["stops"][0]["planned"] is True and ("via", "warn") not in kinds(ty)
ty = app.add_stop(ty["id"], app.StopIn(place="오산", km=90, reason=""))
assert ("via", "warn") in kinds(ty)  # 경유지 계기판 숫자가 출발보다 작으면 표시

# ---------- 예상 거리·시간·유류비와 지도에서 고른 지점 ----------
def fake_map(url):
    if "/reverse" in url:
        return {"name": "", "address": {"city": "용인시", "borough": "기흥구", "road": "흥덕중앙로", "house_number": "120"}}
    if "/search" in url:
        return [] if "nowhere" in url else [{"lat": "37.1", "lon": "127.1"}]
    return {"routes": [{"distance": 100_000, "duration": 5400, "geometry": {"coordinates": [[127.1, 37.1], [127.4, 36.7]]}}]}


app.geocode, app.route = REAL
app.fetch_json, app.time.sleep = fake_map, lambda s: None
est = app.estimate(origin="본사", via="", destination="시험 목적지")
assert (est["km"], est["minutes"], est["fuel"], est["missing"]) == (100.0, 90, 100 * app.settings()["rate"], [])
assert app.estimate(origin="본사", via="", destination="nowhere")["missing"] == ["nowhere"]
assert app.place(lat=37.27, lon=127.07) == {"name": "용인시 기흥구 흥덕중앙로 120"}
assert app.geocode("용인시 기흥구 흥덕중앙로 120") == [37.27, 127.07]  # 고른 지점 그대로 경로를 찾는다

# ---------- 기록 내보내기와 불러오기 ----------
import zipfile  # noqa: E402


class Up:
    def __init__(self, raw):
        self.raw = raw

    async def read(self, n=-1):
        return self.raw


saved = app.backup().body
assert {"trips.json", "vehicles.json", "reservations.json"} <= set(zipfile.ZipFile(io.BytesIO(saved)).namelist())
count = len(app.trips())
app.delete_trip(tx["id"])
assert asyncio.run(app.restore(Up(saved)))["added"]["trips"] == 1 and len(app.trips()) == count  # 없는 것만 더한다
assert asyncio.run(app.restore(Up(saved)))["added"]["trips"] == 0  # 두 번 불러와도 겹치지 않는다
# 다른 컴퓨터에서 내보낸 기록: 차량 번호가 같으면 여기 차량으로 이어 붙인다
buf = io.BytesIO()
with zipfile.ZipFile(buf, "w") as z:
    z.writestr("vehicles.json", json.dumps([{"id": "zz", "plate": car2["plate"].replace(" ", ""), "model": "x", "kind": "법인", "owner": ""}]))
    z.writestr("trips.json", json.dumps([{"id": "moved", "vehicle_id": "zz", "user": "김민수", "kind": "법인", "plate": car2["plate"],
                                          "model": "x", "start_at": "2026-12-28T09:00", "day": "2026-12-28", "end_at": "", "destination": "오창"}]))
assert asyncio.run(app.restore(Up(buf.getvalue())))["added"] == {"vehicles": 0, "trips": 1}
assert next(t for t in app.trips() if t["id"] == "moved")["vehicle_id"] == car2["id"]
try:
    asyncio.run(app.restore(Up(b"not a zip")))
    raise AssertionError("zip이 아닌 파일을 받아들임")
except HTTPException as e:
    assert e.status_code == 400

# 앱을 쓰기 전에 이미 달린 거리(before_km)는 마지막 정비 것만 더하고, 새로 정비하면 사라진다
def since(vid):
    return next(c for c in app.maintenance() if c["id"] == vid)["since_km"]


vid = app.maintenance()[0]["id"]
kept, ran = app.load("maintenance.json"), since(vid)
app.save("maintenance.json", [{"id": "m1", "vehicle_id": vid, "day": "2020-01-01", "memo": "", "before_km": 12000},
                              {"id": "m0", "vehicle_id": vid, "day": "2019-01-01", "memo": "", "before_km": 500}])
whole = since(vid)
app.save("maintenance.json", [{"id": "m1", "vehicle_id": vid, "day": "2020-01-01", "memo": ""}])
assert whole == since(vid) + 12000
app.save("maintenance.json", kept)
assert since(vid) == ran

# ---------- 로그인과 권한: 실제 HTTP 요청처럼 앱 전체를 지나간다 ----------
def http(method, path, body=None, cookie="", extra=()):
    """-> (상태 코드, 머리글, 본문)"""
    path, _, query = path.partition("?")
    raw, got = json.dumps(body).encode() if body is not None else b"", {"body": b""}
    heads = [(b"content-type", b"application/json"), (b"cookie", cookie.encode()), *extra]

    async def receive():
        if got.setdefault("sent", False):  # 실제 서버처럼 본문은 한 번만 주고, 그 뒤에는 연결이 끊길 때까지 기다린다
            await asyncio.Event().wait()
        got["sent"] = True
        return {"type": "http.request", "body": raw, "more_body": False}

    async def send(m):
        if m["type"] == "http.response.start":
            got.update(code=m["status"], heads={k.decode(): v.decode() for k, v in m["headers"]})
        else:
            got["body"] += m.get("body", b"")

    asyncio.run(app.app({"type": "http", "asgi": {"version": "3.0"}, "http_version": "1.1", "method": method, "path": path, "raw_path": path.encode(),
                         "query_string": quote(query, safe="=&%").encode(), "headers": heads, "scheme": "http", "server": ("t", 80),
                         "client": ("1.2.3.4", 1), "root_path": ""}, receive, send))
    return got["code"], got["heads"], got["body"]


from urllib.parse import quote  # noqa: E402

# 로그인 전: 화면은 로그인으로 보내고 API와 사진은 막는다
code, heads, _ = http("GET", "/m")
assert (code, heads["location"]) == (307, "/login?next=/m")
assert http("GET", "/login")[0] == 200 and http("GET", "/static/style.css")[0] == 200
for path in ("/api/trips", "/api/meta", "/api/backup.zip", f"/img/{a['start_img']}", "/openapi.json"):
    assert http("GET", path)[0] == 401, path

# 회원가입: 아이디와 이름이 겹치면 막고(남의 기록을 볼 수 없게), 비밀번호는 그대로 저장하지 않는다
join = {"login": "hong", "password": "test-only-1", "name": "홍길동", "dept": "영업팀"}
code, heads, _ = http("POST", "/api/signup", join)
hong = heads["set-cookie"].split(";")[0]
assert code == 200 and "httponly" in heads["set-cookie"].lower() and "samesite=lax" in heads["set-cookie"].lower()
assert http("POST", "/api/signup", {**join, "name": "다른 사람"})[0] == 409
assert http("POST", "/api/signup", {**join, "login": "hong2"})[0] == 409
assert http("POST", "/api/signup", {**join, "login": "hong3", "name": "김민수"})[0] == 409
assert http("POST", "/api/signup", {**join, "login": "hong4", "name": "짧은비번", "password": "123"})[0] == 422
assert "test-only-1" not in (app.DATA / "users.json").read_text(encoding="utf-8")
me = json.loads(http("GET", "/api/meta", cookie=hong)[2])
assert me["me"]["role"] == "user" and [e["name"] for e in me["employees"]] == ["홍길동"]

# 일반 사원: 자기 것만 보고 쓴다. 관리자 기능은 막는다
assert http("GET", "/api/trips", cookie=hong)[::2] == (200, b"[]")
assert http("GET", "/api/trips?user=김민수", cookie=hong)[0] == 403
assert http("GET", "/api/expenses.xlsx?user=김민수", cookie=hong)[0] == 403
assert http("GET", "/api/vehicles?everything=true", cookie=hong)[0] == 403
for method, path in [("GET", "/api/backup.zip"), ("GET", "/api/logbook"), ("GET", "/api/stats"), ("GET", "/openapi.json"), ("PUT", "/api/settings"),
                     ("DELETE", "/api/trips/" + a["id"]), ("POST", f"/api/trips/{a['id']}/verify"), ("DELETE", "/api/vehicles/" + car2["id"]),
                     ("POST", "/api/reservations/x/decide"), ("POST", "/api/maintenance"), ("POST", "/api/restore")]:
    assert http(method, path, {}, hong)[0] == 403, (method, path)
ride = trip(vehicle_id=car2["id"], start_km=160, end_img="", end_at=None, end_km=None).model_dump(mode="json")
assert http("POST", "/api/trips", ride, hong)[0] == 403  # 김민수 이름으로 기록하려는 것
mine2 = json.loads(http("POST", "/api/trips", {**ride, "user": "홍길동"}, hong)[2])
assert mine2["user"] == "홍길동" and mine2["dept"] == "영업팀"
assert http("POST", f"/api/trips/{ty['id']}/stops", {"place": "오산"}, hong)[0] == 403
slot = book(user="홍길동", vehicle_id=car2["id"], start=at(18), end=at(19)).model_dump(mode="json")
assert http("POST", "/api/reservations?admin=true", slot, hong)[0] == 403
assert json.loads(http("POST", "/api/reservations", slot, hong)[2])["status"] == "승인 대기"
others = [r for r in json.loads(http("GET", "/api/reservations", cookie=hong)[2]) if r["user"] != "홍길동"]
assert others and all("destination" not in r and r["kind"] == "법인" for r in others)  # 남의 예약은 시간만 보인다

# 로그인: 틀리면 401, 계속 틀리면 잠시 막는다. 쿠키를 고치면 무효다
assert http("POST", "/api/login", {"login": "hong", "password": "test-only-1"})[0] == 200
assert http("GET", "/api/trips", cookie=hong.replace("hong.", "admin."))[0] == 401
assert http("GET", "/api/backup.zip", cookie=f"drive={app.ticket('admin')}")[0] == 200
# 처음 비밀번호는 코드에 없다. 파일이 없으면 매번 다른 값을 만들어 파일에 적는다
first = app.first_passwords()
assert first == app.first_passwords() == json.loads(app.PW_FILE.read_text(encoding="utf-8")) and min(map(len, first.values())) >= 10 and first["admin"] != first["user"]
for who, pw, role in (("admin", first["admin"], "admin"), ("user", first["user"], "user")):
    code, _, body = http("POST", "/api/login", {"login": who, "password": pw})
    assert (code, json.loads(body)["role"]) == (200, role)
# 로그인 없이 들어가는 체험 계정은 없다. 전에 받은 체험 쿠키도 통하지 않는다
assert http("POST", "/api/guest", {})[0] == 401 and http("GET", "/api/trips", cookie=f"drive={app.ticket('guest')}")[0] == 401
assert {u["login"] for u in app.accounts()} >= {"admin", "user"} and "guest" not in {u["login"] for u in app.accounts()}
# 앱(/m)은 일반 사원만, 웹은 관리자와 일반 사원이 각자 고른 쪽으로만 들어간다
for login, pw, role, want in (("admin", first["admin"], "user", 403), ("admin", first["admin"], "admin", 200), ("user", first["user"], "admin", 403), ("user", first["user"], "user", 200)):
    assert http("POST", "/api/login", {"login": login, "password": pw, "role": role})[0] == want, (login, role)
boss = f"drive={app.ticket('admin')}"
code, heads, _ = http("GET", "/m", cookie=boss)
assert (code, heads["location"]) == (307, "/login?next=/m") and http("GET", "/", cookie=boss)[0] == 200
assert http("GET", "/", cookie=hong)[0] == 200
# 웹과 앱은 로그인을 따로 둔다: 한 브라우저에서 웹은 관리자, 앱은 사용자로 같이 쓸 수 있고 서로 로그아웃시키지 않는다
in_app = [(b"x-app", b"1")]
app_in = http("POST", "/api/login", {"login": "hong", "password": "test-only-1", "role": "user"}, extra=in_app)[1]["set-cookie"].split(";")[0]
both = f"{boss}; {app_in}"
assert app_in.startswith("drive_m=") and http("GET", "/m", cookie=both)[0] == 200 and http("GET", "/", cookie=both)[0] == 200
who_am_i = lambda cookie, extra=(): json.loads(http("GET", "/api/meta", cookie=cookie, extra=extra)[2])["me"]["role"]
assert (who_am_i(both), who_am_i(both, in_app)) == ("admin", "user")
assert http("GET", "/api/stats", cookie=both, extra=in_app)[0] == 403  # 앱 쪽 요청은 관리자 로그인을 빌려 쓰지 못한다
assert http("GET", "/img/none.jpg", cookie=app_in, extra=[(b"referer", b"https://t/m")])[0] == 404  # 사진 태그는 머리글을 못 붙여 온 화면으로 가린다
assert http("GET", "/m", cookie=boss)[0] == 307 and http("GET", "/api/trips", cookie=app_in)[0] == 401
assert http("POST", "/api/logout", {}, both, in_app)[1]["set-cookie"].startswith("drive_m=")
assert http("POST", "/api/logout", {}, both)[1]["set-cookie"].startswith("drive=")
# 반납할 때 찍은 통행료·주차 영수증은 그 운행에 남는다. 사진 이름이 아닌 값은 받지 않는다
ride2 = json.loads(http("POST", "/api/trips", {**ride, "user": "홍길동"}, hong)[2])
done = {"end_img": ride["start_img"], "end_km": 170, "receipts": [ride["start_img"]]}
assert http("POST", f"/api/trips/{ride2['id']}/finish", {**done, "receipts": ["../users.json"]}, hong)[0] == 404
assert json.loads(http("POST", f"/api/trips/{ride2['id']}/finish", done, hong)[2])["receipts"] == [ride["start_img"]]
app.save("trips.json", [t for t in app.load("trips.json") if t["id"] != ride2["id"]])
# AI 업무 도우미: 맡은 범위의 집계 숫자만 LLM에 보낸다(이름·목적지는 안 보낸다). LLM이 안 되면 도움말로 답한다
heard, real_ask = [], app.ask_llm
app.ask_llm = lambda system, question: heard.append((system, question)) or ("한 건입니다", "qwen-test")
talk = lambda q, cookie="": http("POST", "/api/chat", {"question": q}, cookie)
assert talk("안녕")[0] == 401 and talk("", hong)[0] == 422 and talk("가" * 501, hong)[0] == 422
assert json.loads(talk("운행 중인 건 몇 건이야?", hong)[2]) == {"answer": "한 건입니다", "source": "qwen-test"}
talk("운행 중인 건 몇 건이야?", boss)
assert "운행 중 1건" in heard[0][0] and heard[0][0] != heard[1][0] and "정비 필요" in heard[1][0]  # 사원은 자기 것, 관리자는 전체
assert not any(p["name"] in s or t["destination"] in s for s, _ in heard for p in app.people() for t in app.load("trips.json"))
app.ask_llm = lambda *a: 1 / 0
r = json.loads(talk("정비는 언제 해?", hong)[2])
assert r["source"] == "도움말" and "10,000" in r["answer"]
app.ask_llm = real_ask
assert http("POST", "/api/llm", {"system": "x", "question": "y"}, boss)[0] == 404  # LLM을 그대로 여는 길은 사진 읽기 전용 앱(NO_LOGIN)에만 있다
# ERP API: 키는 파일에서 읽고, 받은 값은 메모리에만 둔다. 공개 주소에서는 이름과 차량 번호를 가린다
dept = lambda name, people, kids=(): {"DeptSeq": 1, "UppDeptSeq": 0, "DeptName": name, "employees": [{"EmpName": n} for n in people], "children": list(kids)}
replies = {"/org-chart": [dept("회사", ["가나다"], [dept("설계팀", ["라마바", "사아"])])], "/expense-categories": [{"account": "여비교통비", "sub_accounts": []}],
           "/vehicles": [{"plate_number": "99하 1234", "model": "스타리아", "status": "운행", "vehicle_type": "승합"}, {"plate_number": app.vehicles()[0]["plate"].replace(" ", ""), "model": "쏘나타", "status": "운행", "vehicle_type": "승용"}],
           "/projects/search": {"items": [{"PJTNo": "P1", "PJTName": "검사기 시험", "ISComplete": "0"}]}}
calls, web_open, was_public, app.PUBLIC = [], app.urlopen, app.PUBLIC, False
app.urlopen = lambda req, timeout=0: calls.append(req) or io.BytesIO(json.dumps(next(v for k, v in replies.items() if k in req.full_url)).encode())
assert http("GET", "/api/erp", cookie=hong)[0] == 403 and http("POST", "/api/erp/vehicles", {}, hong)[0] == 403
app.ERP_FILE = app.DATA / "erp.json"
assert "설정" in json.loads(http("GET", "/api/erp", cookie=boss)[2])["org"]["error"]
app.ERP_FILE.write_text(json.dumps({"base_url": "https://erp.test", "key": "k-test"}), encoding="utf-8")
got = json.loads(http("GET", "/api/erp", cookie=boss)[2])
assert got["org"]["count"] == 3 and got["org"]["children"][0] == {"name": "설계팀", "people": ["라마바", "사아"], "children": [], "count": 2}
assert calls[0].get_header("X-api-key") == "k-test" and "k-test" not in json.dumps(got)
seen = len(calls)
http("GET", "/api/erp", cookie=boss)
assert len(calls) == seen  # 10분 동안은 다시 부르지 않는다
assert json.loads(http("GET", "/api/erp/projects?q=검사", cookie=hong)[2]) == ["검사기 시험"] and http("GET", "/api/erp/projects?q=검", cookie=hong)[0] == 422
assert json.loads(http("POST", "/api/erp/vehicles", {}, boss)[2])["added"] == 1  # 이미 있는 번호(띄어쓰기만 다른 것 포함)는 건너뛴다
assert json.loads(http("POST", "/api/erp/vehicles", {}, boss)[2])["added"] == 0
app.PUBLIC = True
got = json.loads(http("GET", "/api/erp", cookie=boss)[2])
assert got["org"]["children"][0]["people"] == ["라**", "사*"] and got["vehicles"][0]["plate"] == "99하 ****"
assert json.loads(http("GET", "/api/erp/projects?q=검사", cookie=hong)[2]) == []
assert json.loads(http("GET", "/api/erp/projects?q=검사", cookie=f"drive={app.ticket('user')}")[2]) == ["검사기 시험"]
assert http("POST", "/api/erp/vehicles", {}, boss)[0] == 403
app.PUBLIC, app.urlopen = was_public, web_open
# 운행기록부 칸 편집: 관리자만. 그 칸만 바꾸고 AI가 처음 읽은 값은 둔다. 고친 값이 그대로 엑셀에 나온다
def raw(tid):
    return next(t for t in app.load("trips.json") if t["id"] == tid)


def sheet_line(start_km, vid=car["id"]):
    rows = book_of(app.trips_xlsx(vehicle_id=vid)).active.iter_rows(min_row=5, values_only=True)
    return next(list(r) for r in rows if r[6] == start_km)


cell, was = f"/api/logbook/{a['id']}", raw(a["id"])
gas = {"liters": 30.5, "amount": 50000, "card": "개인카드"}
row = {"vehicle_id": car2["id"], "user": "이서연", "start_at": "2026-12-28T09:00", "end_at": "2026-12-28T11:30",
       "destination": "평택 고객사", "start_km": 146000, "end_km": 146080, "fuel": gas}
for who, want in ((hong, 403), ("", 401)):
    for method, path, body in (("PATCH", cell, {"end_km": 1}), ("PUT", cell + "/fuel", gas), ("POST", "/api/logbook", row)):
        assert http(method, path, body, who)[0] == want, (method, path)
assert raw(a["id"]) == was
code, _, body = http("PATCH", cell, {"end_km": was["end_km"] + 8}, boss)
assert code == 200 and json.loads(body)["distance"] == 60
assert {k for k, v in raw(a["id"]).items() if v != was[k]} == {"end_km"} and raw(a["id"])["ai_end_km"] == was["ai_end_km"]
assert json.loads(http("PATCH", cell, {"user": "박지훈"}, boss)[2])["dept"] == "영업팀"
assert http("PATCH", cell, {"destination": " 오산 고객사 "}, boss)[0] == 200 and http("PATCH", cell, {"start_at": "2026-12-17T08:40"}, boss)[0] == 200
assert (raw(a["id"])["destination"], raw(a["id"])["day"]) == ("오산 고객사", "2026-12-17")
for bad in ({"end_km": -1}, {"end_km": "많이"}, {"destination": "  "}, {"user": ""}, {"start_at": None}, {"end_at": ""}, {"ai_end_km": 5}):
    assert http("PATCH", cell, bad, boss)[0] == 422, bad
assert http("PATCH", f"/api/logbook/{p['id']}", {"end_km": 9}, boss)[0] == 400  # 개인차량은 이 표에 없다
# 주유 칸: 한 건이면 그 기록을 고치고, 없으면 만들고, 여러 건이면 손대지 않는다. 사진이 붙은 기록은 비워서 지울 수 없다
n = len(app.load("fuels.json"))
assert http("PUT", cell + "/fuel", gas, boss)[0] == 200 and len(app.load("fuels.json")) == n
assert http("PUT", cell + "/fuel", {**gas, "liters": 0}, boss)[0] == 422 and http("PUT", cell + "/fuel", {**gas, "card": ""}, boss)[0] == 422
assert sheet_line(was["start_km"]) == ["12/17", "08:40", "12/18", "10:00", "영업팀", "박지훈", 45210, 45270, 60, "오산 고객사", "30.5 / 50,000", "개인"]
code, _, body = http("POST", "/api/logbook", row, boss)
added = json.loads(body)
assert code == 200 and added["start_img"] == "" and added["ai_start_km"] is None and added["distance"] == 80
assert sheet_line(146000, car2["id"]) == ["12/28", "09:00", "12/28", "11:30", "P&C팀", "이서연", 146000, 146080, 80, "평택 고객사", "30.5 / 50,000", "개인"]
assert len(app.load("fuels.json")) == n + 1
assert http("PUT", f"/api/logbook/{added['id']}/fuel", None, boss)[0] == 200 and len(app.load("fuels.json")) == n  # 직접 적은 주유는 비우면 지운다
assert sheet_line(146000, car2["id"])[10:] == ["/", None]
for bad in ({**row, "user": ""}, {**row, "destination": ""}, {**row, "start_at": ""}, {**row, "fuel": {"liters": 3}}):
    assert http("POST", "/api/logbook", bad, boss)[0] == 422
assert http("POST", "/api/logbook", {**row, "vehicle_id": "없음"}, boss)[0] == 404
fuels_now = app.load("fuels.json")
mine_fuel = next(f for f in fuels_now if f["trip_id"] == a["id"])
app.save("fuels.json", [{**f, "image": "0" * 32 + ".jpg"} if f is mine_fuel else f for f in fuels_now])
assert http("PUT", cell + "/fuel", None, boss)[0] == 400
app.save("fuels.json", fuels_now + [{**mine_fuel, "id": "second"}])
assert http("PUT", cell + "/fuel", gas, boss)[0] == 400 and len(app.load("fuels.json")) == n + 1
app.save("fuels.json", fuels_now)
shown = next(b for b in app.logbook(vehicle_id=car["id"]))
assert shown["vehicle_id"] == car["id"] and len(shown["cells"]) == len(shown["rows"])
assert shown["cells"][0]["id"] == a["id"] and shown["cells"][0]["fuels"] == [gas]
codes = [http("POST", "/api/login", {"login": "admin", "password": "wrong-guess"})[0] for _ in range(9)]
assert codes[0] == 401 and codes[-1] == 429

# ---------- 로컬 LLM(OpenAI 방식): 가짜 서버에 사진과 키가 제대로 가는지 ----------
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer  # noqa: E402
import time  # noqa: E402
import threading  # noqa: E402
from urllib.request import urlopen  # noqa: E402

seen, reply = {}, {"text": "<think>{숫자를 보자}</think>\n```json\n{\"km\": 25214, \"unsure\": false}\n```"}


class FakeLLM(BaseHTTPRequestHandler):
    def answer(self, body):
        raw = json.dumps(body).encode()
        self.send_response(200)
        self.send_header("Content-Length", str(len(raw)))
        self.end_headers()
        self.wfile.write(raw)

    def do_GET(self):
        self.answer({"data": [{"id": "local-vision"}]})

    def do_POST(self):
        seen["now"] = seen.get("now", 0) + 1
        seen["most"] = max(seen.get("most", 0), seen["now"])
        time.sleep(0.2)
        seen.update(path=self.path, key=self.headers["Authorization"], body=json.loads(self.rfile.read(int(self.headers["Content-Length"]))))
        seen["now"] -= 1
        self.answer({"choices": [{"message": {"content": reply["text"]}}]})

    def log_message(self, *_):
        pass


fake = ThreadingHTTPServer(("127.0.0.1", 0), FakeLLM)
threading.Thread(target=fake.serve_forever, daemon=True).start()
app.urlopen, app.READER_URL = urlopen, ""  # 앞에서 바꿔 둔 것을 되돌린다
app.LLM_FILE = app.DATA / "llm.json"
app.LLM_FILE.write_text(json.dumps({"base_url": f"http://127.0.0.1:{fake.server_port}/v1/", "key": "k-test", "model": ""}), encoding="utf-8")
photo = app.DATA / "fake.jpg"
photo.write_bytes(b"jpeg")
got = asyncio.run(app.read_photo(photo, "odometer"))
assert (got["km"], got["by"], got["error"]) == (25214, "local-vision", "")  # 모델 이름을 안 적으면 서버에 물어본다
assert seen["path"] == "/v1/chat/completions" and seen["key"] == "Bearer k-test"
# 사내 LLM 안내문: 생각 끄기, JSON 형식 지정, 한 번에 1건씩
assert seen["body"]["reasoning_effort"] == "none" and seen["body"]["response_format"]["json_schema"]["schema"]["required"] == ["km", "unsure"]


async def two():
    return await asyncio.gather(app.read_photo(photo, "odometer"), app.read_photo(photo, "odometer"))


asyncio.run(two())
assert seen["most"] == 1
assert seen["body"]["messages"][0]["content"][1]["image_url"]["url"].startswith("data:image/jpeg;base64,")
login_path = app.extract_login  # 로컬 LLM이 엉뚱한 답을 하면 원래 쓰던 AI로 넘어간다


async def spare(*_):
    return {"km": 99, "unsure": False}


app.extract_login, reply["text"] = spare, "모르겠습니다"
got = asyncio.run(app.read_photo(photo, "odometer"))
assert (got["km"], got["by"]) == (99, app.MODEL)
app.LLM_FILE.write_text(json.dumps({"base_url": "", "key": "k-test", "model": ""}), encoding="utf-8")  # 주소가 아직 없으면 쓰지 않는다
assert asyncio.run(app.read_photo(photo, "odometer"))["by"] == app.MODEL
app.extract_login = login_path
fake.shutdown()

print("OK - 규칙 점검 통과")
