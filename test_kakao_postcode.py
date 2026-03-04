import os

import requests
import yaml


def load_kakao_key() -> str:
    here = os.path.dirname(__file__)
    rules_path = os.path.join(here, "config", "rules.yaml")
    try:
        with open(rules_path, encoding="utf-8") as f:
            rules = yaml.safe_load(f) or {}
        services = (rules or {}).get("services") or {}
        postcode_conf = services.get("postcode") or {}
        if isinstance(postcode_conf, dict):
            return str(postcode_conf.get("kakao_rest_api_key") or "").strip()
    except Exception as e:
        print("rules.yaml 로드 실패:", e)
    return ""


def lookup(addr: str) -> None:
    key = load_kakao_key()
    if not key:
        print("키 없음")
        return
    url = "https://dapi.kakao.com/v2/local/search/address.json"
    headers = {"Authorization": f"KakaoAK {key}"}
    params = {"query": addr}
    try:
        resp = requests.get(url, headers=headers, params=params, timeout=5)
        print("status:", resp.status_code)
        print("body:", resp.text[:500])
    except Exception as e:
        print("요청 실패:", e)


if __name__ == "__main__":
    # 샘플 주소 하나로 테스트
    sample = "서울특별시 서초구 서초중앙로29길 28"
    lookup(sample)

