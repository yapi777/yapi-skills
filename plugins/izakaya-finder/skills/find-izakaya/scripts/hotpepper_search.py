#!/usr/bin/env python3
"""ホットペッパーグルメ グルメサーチ API で店を探し、要点だけの JSON を標準出力に出す。

  python hotpepper_search.py search --keyword "新宿" --station "新宿" --private-room --non-smoking --budget B003 --count 30
  python hotpepper_search.py search --lat 35.69 --lng 139.70 --range 2 --genre G001
  python hotpepper_search.py masters            # 予算コードとジャンルコードの一覧

API キーは環境変数 HOTPEPPER_API_KEY から読む（引数では受け取らない。画面にも出さない）。
終了コード: 0=成功 / 1=API のエラー・通信エラー / 2=キーが無い・引数の誤り

仕様: https://webservice.recruit.co.jp/doc/hotpepper/reference.html
標準ライブラリだけで動く（Python 3.10+）。
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys
import urllib.error
import urllib.parse
import urllib.request

BASE = "https://webservice.recruit.co.jp/hotpepper"
CREDIT_TEXT = "Powered by ホットペッパーグルメ Webサービス"
CREDIT_URL = "http://webservice.recruit.co.jp/"
ENV_KEY = "HOTPEPPER_API_KEY"

NO_KEY_MESSAGE = f"""ERROR: 環境変数 {ENV_KEY} がありません。
ホットペッパーグルメ Webサービスの API キー（メールアドレスで登録）が必要です。
  1. https://webservice.recruit.co.jp/register/ で登録し、メールで届くキーを控える
  2. 環境変数に入れる
       Windows:      setx {ENV_KEY} "届いたキー"
       macOS/Linux:  export {ENV_KEY}="届いたキー"   （~/.zshrc などに書く）
  3. ターミナルと Claude Code を開き直す
キーはチャットに貼らず、ファイルにも書かないでください。"""


def die(message: str, code: int = 1) -> None:
    print(message, file=sys.stderr)
    sys.exit(code)


def call(path: str, params: dict) -> dict:
    """API を1回呼んで results を返す。エラーは HTTP 200 の本文で返るので本文を見る。"""
    key = os.environ.get(ENV_KEY, "").strip()
    if not key:
        die(NO_KEY_MESSAGE, 2)
    query = {k: v for k, v in params.items() if v not in (None, "", [])}
    query.update({"key": key, "format": "json"})
    url = f"{BASE}/{path}/v1/?" + urllib.parse.urlencode(query, doseq=True)
    req = urllib.request.Request(url, headers={"User-Agent": "find-izakaya-skill/1.0"})
    try:
        with urllib.request.urlopen(req, timeout=20) as res:
            body = json.loads(res.read().decode("utf-8"))
    except urllib.error.HTTPError as e:  # URL にはキーが入っているので出さない
        die(f"ERROR: API が HTTP {e.code} を返しました。")
    except (urllib.error.URLError, TimeoutError) as e:
        die(f"ERROR: API に接続できません（{getattr(e, 'reason', e)}）。")
    except json.JSONDecodeError:
        die("ERROR: API の応答が JSON ではありません。")
    results = body.get("results", {})
    err = results.get("error")
    if err:
        first = err[0] if isinstance(err, list) else err
        code, msg = first.get("code"), first.get("message", "")
        hint = {
            2000: f"（{ENV_KEY} の値を確かめてください）",
            3000: "（引数の組み合わせを確かめてください。検索には keyword・座標・ジャンルなどの条件が1つ以上必要です）",
            1000: "（API 側の障害です。時間をおいて試してください）",
        }.get(code, "")
        die(f"ERROR: API エラー {code}: {msg}{hint}")
    return results


WALK = r"(?:徒歩|歩いて)\s*(?:約)?\s*(\d{1,2})\s*分"


def walk_minutes(*texts: str, station: str = "") -> int | None:
    """「徒歩3分」のような記載から分数を拾う。無ければ None（推測しない）。

    station を渡すと、その駅名のすぐ後ろにある分数を先に探す。
    「湯島駅徒歩1分／上野駅から徒歩8分」で station="上野" なら 8。
    駅名と分数のあいだに別の「駅」や区切りがあるもの（「上野広小路駅徒歩1分」など）は拾わない。
    駅名の後ろに分数が見つからなければ、最初に出てくる分数を返す。
    """
    st = station.removesuffix("駅").strip()
    if st:
        near = re.compile(re.escape(st) + r"(?:駅)?[^駅/／、,，。\n]{0,20}?" + WALK)
        for text in texts:
            m = near.search(text or "")
            if m:
                return int(m.group(1))
    for text in texts:
        m = re.search(WALK, text or "")
        if m:
            return int(m.group(1))
    return None


def sub(d: dict, *keys: str) -> str:
    cur = d
    for k in keys:
        cur = cur.get(k, {}) if isinstance(cur, dict) else {}
    return cur if isinstance(cur, str) else ""


def to_float(v) -> float | None:
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def slim(shop: dict, station: str = "") -> dict:
    return {
        "id": shop.get("id", ""),
        "name": shop.get("name", ""),
        "genre": sub(shop, "genre", "name"),
        "sub_genre": sub(shop, "sub_genre", "name"),
        "catch": shop.get("catch", "") or sub(shop, "genre", "catch"),
        "address": shop.get("address", ""),
        "station_name": shop.get("station_name", ""),
        "access": shop.get("access", ""),
        "walk_min": walk_minutes(shop.get("access", ""), shop.get("mobile_access", ""), station=station),
        "budget": sub(shop, "budget", "name"),
        "budget_average": sub(shop, "budget", "average"),
        "budget_memo": shop.get("budget_memo", ""),
        "private_room": shop.get("private_room", ""),
        "non_smoking": shop.get("non_smoking", ""),
        "free_drink": shop.get("free_drink", ""),
        "course": shop.get("course", ""),
        "capacity": shop.get("capacity", ""),
        "party_capacity": shop.get("party_capacity", ""),
        "open": shop.get("open", ""),
        "close": shop.get("close", ""),
        "midnight": shop.get("midnight", ""),
        "card": shop.get("card", ""),
        "lat": to_float(shop.get("lat")),
        "lng": to_float(shop.get("lng")),
        "url": sub(shop, "urls", "pc"),
        "coupon_url": sub(shop, "coupon_urls", "sp") or sub(shop, "coupon_urls", "pc"),
    }


def cmd_search(a: argparse.Namespace) -> None:
    if (a.lat is None) != (a.lng is None):
        die("ERROR: --lat と --lng は両方指定してください。", 2)
    if not (a.keyword or a.lat is not None or a.genre or a.name or a.address):
        die("ERROR: --keyword / --lat --lng / --genre / --name / --address のどれかを指定してください。", 2)
    if a.budget and len(a.budget) > 2:
        die("ERROR: --budget は2つまでです。", 2)
    flag = lambda on: 1 if on else None  # noqa: E731
    results = call("gourmet", {
        "keyword": " ".join(a.keyword) if a.keyword else None,
        "name": a.name,
        "address": a.address,
        "lat": a.lat,
        "lng": a.lng,
        "range": a.range if a.lat is not None else None,
        "genre": ",".join(a.genre) if a.genre else None,
        "budget": ",".join(a.budget) if a.budget else None,
        "party_capacity": a.party_capacity,
        "private_room": flag(a.private_room),
        "non_smoking": flag(a.non_smoking),
        "free_drink": flag(a.free_drink),
        "course": flag(a.course),
        "midnight": flag(a.midnight),
        "order": a.order,
        "start": a.start,
        "count": a.count,
    })
    shops = [slim(s, a.station or "") for s in results.get("shop", [])]
    returned = len(shops)
    dropped = []
    if a.station:
        want = a.station.removesuffix("駅")
        kept = [s for s in shops if s["station_name"].removesuffix("駅") == want]
        dropped.append(f"最寄り駅が「{a.station}」でない店 {len(shops) - len(kept)} 軒を除外")
        shops = kept
    if a.max_walk is not None:
        kept = [s for s in shops if s["walk_min"] is None or s["walk_min"] <= a.max_walk]
        dropped.append(f"徒歩 {a.max_walk} 分を超える店 {len(shops) - len(kept)} 軒を除外（徒歩の記載が無い店は残した）")
        shops = kept
    out = {
        "results_available": int(results.get("results_available", 0) or 0),
        "results_returned": returned,
        "after_local_filter": len(shops),
        "local_filter": dropped,
        "notes": [
            "private_room / non_smoking / walk_min は掲載情報の文面。全面禁煙かどうかは non_smoking の文面を読む。",
            "walk_min は --station の駅名の後ろにある「徒歩N分」を優先して拾う。access に複数の駅が書いてある店は、目的の駅の分数か access で確かめる。",
            "walk_min が null の店は徒歩の記載が拾えなかった店。推測で埋めない。",
            "この結果を24時間を超えて保存しない（利用規約）。",
        ],
        "credit": {"text": CREDIT_TEXT, "url": CREDIT_URL},
        "shops": shops,
    }
    print(json.dumps(out, ensure_ascii=False, indent=2))


def cmd_masters(_: argparse.Namespace) -> None:
    budgets = call("budget", {}).get("budget", [])
    genres = call("genre", {}).get("genre", [])
    print(json.dumps({
        "budget": [{"code": b.get("code"), "name": b.get("name")} for b in budgets],
        "genre": [{"code": g.get("code"), "name": g.get("name")} for g in genres],
    }, ensure_ascii=False, indent=2))


def main() -> None:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8")
    p = argparse.ArgumentParser(description="ホットペッパーグルメ API で店を探す")
    sp = p.add_subparsers(dest="cmd", required=True)

    s = sp.add_parser("search", help="店を探す")
    s.add_argument("--keyword", action="append", help="店名・住所・駅名・キャッチの部分一致。複数指定は AND")
    s.add_argument("--name", help="店名の部分一致（特定の店を引くとき）")
    s.add_argument("--address", help="住所の部分一致")
    s.add_argument("--lat", type=float, help="中心の緯度（世界測地系）")
    s.add_argument("--lng", type=float, help="中心の経度")
    s.add_argument("--range", type=int, choices=[1, 2, 3, 4, 5], default=2,
                   help="座標からの範囲 1:300m 2:500m 3:1000m 4:2000m 5:3000m（既定 2）")
    s.add_argument("--genre", action="append", help="ジャンルコード（masters で調べる）")
    s.add_argument("--budget", action="append", help="ディナー予算コード（masters で調べる。2つまで）")
    s.add_argument("--party-capacity", type=int, help="宴会収容人数がこの数より多い店")
    s.add_argument("--private-room", action="store_true", help="個室ありに絞る")
    s.add_argument("--non-smoking", action="store_true", help="禁煙席ありに絞る（一部禁煙も含む）")
    s.add_argument("--free-drink", action="store_true", help="飲み放題ありに絞る")
    s.add_argument("--course", action="store_true", help="コースありに絞る")
    s.add_argument("--midnight", action="store_true", help="23時以降も営業に絞る")
    s.add_argument("--order", type=int, choices=[1, 2, 3, 4], default=4,
                   help="並び順 4:おすすめ順（既定）。座標検索で 4 以外を選ぶと距離順になる")
    s.add_argument("--start", type=int, default=1, help="何件目から取るか")
    s.add_argument("--count", type=int, default=30, help="取る件数（1〜100、既定 30）")
    s.add_argument("--station", help="最寄り駅がこの駅名の店だけ残す（手元での絞り込み）")
    s.add_argument("--max-walk", type=int, help="徒歩がこの分数以内の店だけ残す（手元での絞り込み）")
    s.set_defaults(func=cmd_search)

    m = sp.add_parser("masters", help="予算コードとジャンルコードの一覧を出す")
    m.set_defaults(func=cmd_masters)

    a = p.parse_args()
    if getattr(a, "count", 1) < 1 or getattr(a, "count", 1) > 100:
        die("ERROR: --count は 1〜100 です。", 2)
    a.func(a)


if __name__ == "__main__":
    main()
