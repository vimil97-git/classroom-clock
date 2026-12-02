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

# 2) 에어코리아
kr = old.get("kr")
key = os.environ.get("AIRKOREA_KEY", "").strip()
if not key:
    print("AIRKOREA_KEY 없음 → 에어코리아 건너뜀")
else:
    skey = urllib.parse.unquote(key)  # Encoding/Decoding 키 어느 쪽을 넣어도 됨
    try:
        items = ak_items(AK_PATH, {"serviceKey": skey, "returnType": "json", "numOfRows": "200",
                                   "pageNo": "1", "sidoName": SIDO, "ver": "1.3"})
        stations = {}
        for it in items:
            name = it.get("stationName")
            if name:
                stations[name] = {"t": it.get("dataTime"),
                                  "pm10": num(it.get("pm10Value")),
                                  "pm25": num(it.get("pm25Value"))}
        if any(v["pm10"] is not None or v["pm25"] is not None for v in stations.values()):
            near = (kr or {}).get("near")
            try:  # 측정소정보(위치) — 별도 활용신청 필요, 실패해도 무시
                lst = ak_items(ST_PATH, {"serviceKey": skey, "returnType": "json", "numOfRows": "200",
                                         "pageNo": "1", "addr": SIDO})
                cand = []
                for it in lst:
                    x, y = num(it.get("dmX")), num(it.get("dmY"))
                    if x is None or y is None or it.get("stationName") not in stations:
                        continue
                    lat, lon = (x, y) if x < 90 else (y, x)
                    cand.append({"name": it["stationName"], "km": round(km(BASE_LAT, BASE_LON, lat, lon), 1)})
                cand.sort(key=lambda c: c["km"])
                if cand:
                    near = cand[:8]
                    print("가까운 측정소:", near[:3])
            except Exception as e:
                print("측정소정보 실패(가까운 순서 생략):", e)
            kr = {"sido": SIDO, "base": BASE_NAME, "updated": datetime.now(KST).strftime("%Y-%m-%d %H:%M"),
                  "stations": stations}
            if near:
                kr["near"] = near
            print("에어코리아 OK:", len(stations), "개 측정소")
    except Exception as e:
        print("에어코리아 실패(이전 값 유지):", e)

if kr:
    out["kr"] = kr

with open("air.json", "w", encoding="utf-8") as f:
    json.dump(out, f, ensure_ascii=False, separators=(",", ":"))
