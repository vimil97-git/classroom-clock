# 미세먼지 중계 파일(air.json) 만들기
#  - Open-Meteo 예보 모델(키 불필요): 만수역 좌표, 어제~내일 시간별 → 최상위 hourly
#  - 에어코리아 실측값(인천 전체 측정소): 저장소 Secret AIRKOREA_KEY가 있을 때만 → kr
#  - 측정소정보 API도 신청돼 있으면 인천 만수3동에서 가까운 측정소 순서(kr.near)를 계산
#  어느 한쪽이 실패해도 이전 값을 유지하고, 작업은 실패로 끝내지 않음.
import json
import math
import os
import urllib.parse
import urllib.request
from datetime import datetime, timedelta, timezone

KST = timezone(timedelta(hours=9))
OM_URL = ("https://air-quality-api.open-meteo.com/v1/air-quality?latitude=37.4551&longitude=126.7321"
          "&hourly=pm10,pm2_5&timezone=Asia%2FSeoul&past_days=1&forecast_days=2")
AK_PATH = "/B552584/ArpltnInforInqireSvc/getCtprvnRltmMesureDnsty"
ST_PATH = "/B552584/MsrstnInfoInqireSvc/getMsrstnList"
SIDO = "인천"
BASE_NAME = "인천 만수3동"
BASE_LAT, BASE_LON = 37.4551, 126.7321  # 인천2호선 만수역(만수3동 부근)
HOSTS = ("https://apis.data.go.kr", "http://apis.data.go.kr")


def get(url, timeout=30):
    req = urllib.request.Request(url, headers={"User-Agent": "classroom-clock"})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return r.read().decode("utf-8")


def km(lat1, lon1, lat2, lon2):
    r = math.pi / 180
    a = (math.sin((lat2 - lat1) * r / 2) ** 2 +
         math.cos(lat1 * r) * math.cos(lat2 * r) * math.sin((lon2 - lon1) * r / 2) ** 2)
    return 6371 * 2 * math.asin(math.sqrt(a))


def ak_items(path, params):
    """공공데이터포털 호출 → items 목록 (실패 시 예외)"""
    q = urllib.parse.urlencode(params)
    last = None
    for host in HOSTS:
        body = ""
        try:
            body = get(host + path + "?" + q)
            res = json.loads(body)["response"]
            if res["header"]["resultCode"] != "00":
                raise RuntimeError(res["header"])
            return res["body"]["items"]
        except Exception as e:
            last = "%s %s | %s" % (host, e, body[:300])
    raise RuntimeError(last)


def fnum(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def num(v):
    try:
        return round(float(v), 1)
    except (TypeError, ValueError):
        return None


try:
    with open("air.json", encoding="utf-8") as f:
        old = json.load(f)
except Exception:
    old = {}

# 1) Open-Meteo
out = {k: v for k, v in old.items() if k != "kr"}
try:
    d = json.loads(get(OM_URL))
    assert len(d["hourly"]["pm10"]) > 0
    d.pop("generationtime_ms", None)  # 매번 바뀌는 값이라 빼서 불필요한 커밋을 줄임
    out = d
    print("Open-Meteo OK")
except Exception as e:
    print("Open-Meteo 실패(이전 값 유지):", e)

# 2) 에어코리아 — 전국 측정소 실측값(+ 측정소 좌표). 화면이 기기 위치에서 가장 가까운 측정소를 고름
SIDO_SHORT = {"서울특별시": "서울", "부산광역시": "부산", "대구광역시": "대구", "인천광역시": "인천",
              "광주광역시": "광주", "대전광역시": "대전", "울산광역시": "울산", "세종특별자치시": "세종",
              "경기도": "경기", "강원도": "강원", "강원특별자치도": "강원", "충청북도": "충북", "충청남도": "충남",
              "전라북도": "전북", "전북특별자치도": "전북", "전라남도": "전남", "경상북도": "경북",
              "경상남도": "경남", "제주특별자치도": "제주", "제주도": "제주"}


def addr_sido(addr):
    tok = (addr or "").split(" ")[0]
    return SIDO_SHORT.get(tok, tok[:2])


kr = old.get("kr")
key = os.environ.get("AIRKOREA_KEY", "").strip()
if not key:
    print("AIRKOREA_KEY 없음 → 에어코리아 건너뜀")
else:
    skey = urllib.parse.unquote(key)  # Encoding/Decoding 키 어느 쪽을 넣어도 됨
    items = None
    for sido in ("전국", SIDO):
        try:
            items = ak_items(AK_PATH, {"serviceKey": skey, "returnType": "json", "numOfRows": "1000",
                                       "pageNo": "1", "sidoName": sido, "ver": "1.3"})
            if items:
                print("측정값 범위:", sido, len(items))
                break
        except Exception as e:
            print("에어코리아 실패(" + sido + "):", e)
    if items:
        # 측정소 이름이 시도끼리 겹치면 '이름(시도)'로 구분
        cnt = {}
        for it in items:
            cnt[it.get("stationName")] = cnt.get(it.get("stationName"), 0) + 1
        stations, by_name = {}, {}
        for it in items:
            name, sd = it.get("stationName"), it.get("sidoName") or ""
            if not name:
                continue
            k = name if cnt[name] == 1 else name + "(" + sd + ")"
            stations[k] = {"t": it.get("dataTime"), "pm10": num(it.get("pm10Value")),
                           "pm25": num(it.get("pm25Value")), "m": it.get("mangName") or "", "s": sd}
            by_name.setdefault(name, []).append((k, sd))
        # 좌표(측정소정보 API — 별도 활용신청). 실패하면 이전 좌표 유지
        old_st = (kr or {}).get("stations", {})
        got_ll = False
        try:
            lst = ak_items(ST_PATH, {"serviceKey": skey, "returnType": "json", "numOfRows": "1000", "pageNo": "1"})
            for it in lst:
                x, y = fnum(it.get("dmX")), fnum(it.get("dmY"))  # 좌표는 반올림하지 않음
                cands = by_name.get(it.get("stationName"), [])
                if x is None or y is None or not cands:
                    continue
                lat, lon = (x, y) if x < 90 else (y, x)
                k = cands[0][0]
                if len(cands) > 1:
                    sd = addr_sido(it.get("addr"))
                    k = next((c[0] for c in cands if c[1] == sd), None)
                if k:
                    stations[k]["ll"] = [round(lat, 4), round(lon, 4)]
                    got_ll = True
        except Exception as e:
            print("측정소정보 실패(좌표 없이 진행):", e)
        if not got_ll:
            for k, v in stations.items():
                if "ll" in old_st.get(k, {}):
                    v["ll"] = old_st[k]["ll"]
        near = []
        cand = [(km(BASE_LAT, BASE_LON, v["ll"][0], v["ll"][1]), k) for k, v in stations.items()
                if "ll" in v and v["m"] in ("도시대기", "")]
        cand.sort()
        near = [{"name": k, "km": round(d, 1)} for d, k in cand[:8]]
        if near:
            print("만수3동에서 가까운 측정소:", near[:3])
        kr = {"base": BASE_NAME, "lat": BASE_LAT, "lon": BASE_LON,
              "updated": datetime.now(KST).strftime("%Y-%m-%d %H:%M"), "stations": stations}
        if near:
            kr["near"] = near
        print("에어코리아 OK:", len(stations), "개 측정소, 좌표", sum(1 for v in stations.values() if "ll" in v), "개")

if kr:
    out["kr"] = kr

with open("air.json", "w", encoding="utf-8") as f:
    json.dump(out, f, ensure_ascii=False, separators=(",", ":"))
