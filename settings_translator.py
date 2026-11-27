#!/usr/bin/env python3
"""
자연어 → 설정 변경 액션(JSON) 번역 + 검증 (설정 탭용)
====================================================
제약 코드생성(constraint_translator)과 달리, 설정은 '데이터'이므로
코드를 만들지 않고 **구조화된 액션 JSON**으로 번역한다 (훨씬 안전).

액션 스키마 (화이트리스트):
  {"op": "set_config",   "key": "...", "value": <숫자/문자열>}
  {"op": "update_jig",   "code": "B", "max_jigs": 120, "pcs_per_jig": 1}   # name 선택
  {"op": "add_jig",      "code": "J", "name": "...", "max_jigs": 80, "pcs_per_jig": 1}
  {"op": "delete_jig",   "code": "Z"}
  {"op": "add_item",     "car_type": "THPE", "item_name": "STD", "detail": "", "color": "WHT", "jig_group": ""}
  {"op": "delete_item",  "car_type": "...", "item_name": "...", "detail": "...", "color": "..."}
"""
import json
import os

ALLOWED_OPS = {
    'set_config':  {'key', 'value'},
    'update_jig':  {'code'},               # max_jigs/pcs_per_jig/name 중 하나 이상
    'add_jig':     {'code', 'name', 'max_jigs'},
    'delete_jig':  {'code'},
    'add_item':    {'car_type', 'item_name', 'color'},
    'delete_item': {'car_type', 'item_name', 'color'},
}

PROMPT_TEMPLATE = """\
너는 자동차 범퍼 도장 생산계획 시스템의 '설정'을 자연어로 바꾸는 번역기다.
사용자의 한국어 지시를 받아, 아래 액션들의 리스트를 담은 JSON 하나만 출력한다.
설명/마크다운/주석 없이 **순수 JSON만** 출력하라.

출력 형식:
{{"actions": [ <액션>, ... ]}}

사용 가능한 액션(이 외의 op는 금지):
- {{"op":"set_config","key":"<설정키>","value":<숫자 또는 문자열>}}
- {{"op":"update_jig","code":"<코드>","max_jigs":<정수>,"pcs_per_jig":<정수>,"name":"<이름>"}}  (바꿀 필드만)
- {{"op":"add_jig","code":"<코드>","name":"<이름>","max_jigs":<정수>,"pcs_per_jig":<정수>}}
- {{"op":"delete_jig","code":"<코드>"}}
- {{"op":"add_item","car_type":"<차종>","item_name":"<아이템>","detail":"<세부 또는 빈문자열>","color":"<컬러>","jig_group":"<지그코드 또는 빈문자열(자동추론)>"}}
- {{"op":"delete_item","car_type":"<차종>","item_name":"<아이템>","detail":"<세부>","color":"<컬러>"}}

현재 설정(참고 — 키/코드를 정확히 매칭하라):
[시스템 설정 키=값]
{config}
[지그 그룹 코드: 이름 (최대지그/pcs)]
{jigs}

규칙:
- "지그예산 주간/야간" 같은 표현은 위 설정 키 목록에서 가장 알맞은 키로 매핑하라.
- 존재하지 않는 키/코드를 지어내지 마라. 모호하면 actions를 비우고 대신
  {{"actions":[], "note":"<무엇이 모호한지>"}} 를 출력하라.
- 숫자 값은 JSON 숫자로, 코드/이름/컬러는 문자열로.

이제 지시에 맞는 JSON 하나만 출력하라."""


class SettingsError(Exception):
    pass


def build_context(config_rows, jig_rows):
    """config_rows: [{key,value,...}], jig_rows: [{code,name,max_jigs,pcs_per_jig}]"""
    cfg = '\n'.join(f"{c['key']}={c.get('value')}" for c in config_rows) or '(없음)'
    jg = '\n'.join(
        f"{g['code']}: {g.get('name','')} ({g.get('max_jigs')}지그/{g.get('pcs_per_jig',1)}pcs)"
        for g in jig_rows) or '(없음)'
    return cfg, jg


def translate_settings(nl_text, config_rows, jig_rows, model=None):
    """자연어 → {'actions':[...], 'note':?}. (API 키 필요)"""
    api_key = os.environ.get('ANTHROPIC_API_KEY')
    if not api_key:
        raise SettingsError('ANTHROPIC_API_KEY 환경변수가 설정되지 않았습니다.')
    try:
        import anthropic
    except ImportError:
        raise SettingsError("anthropic SDK가 없습니다.")

    cfg, jg = build_context(config_rows, jig_rows)
    system = PROMPT_TEMPLATE.format(config=cfg, jigs=jg)
    model = model or os.environ.get('CONSTRAINT_MODEL', 'claude-sonnet-4-6')
    client = anthropic.Anthropic(api_key=api_key)
    resp = client.messages.create(
        model=model, max_tokens=1500, system=system,
        messages=[{'role': 'user', 'content': nl_text}],
    )
    text = ''.join(b.text for b in resp.content if b.type == 'text').strip()
    text = _strip_fence(text)
    try:
        data = json.loads(text)
    except json.JSONDecodeError:
        raise SettingsError(f'JSON 파싱 실패: {text[:200]}')
    if not isinstance(data, dict) or 'actions' not in data:
        raise SettingsError('actions 필드가 없습니다.')
    return data


def _strip_fence(t):
    t = t.strip()
    if t.startswith('```'):
        lines = t.splitlines()
        if lines and lines[0].startswith('```'):
            lines = lines[1:]
        if lines and lines[-1].strip().startswith('```'):
            lines = lines[:-1]
        t = '\n'.join(lines).strip()
    return t


def validate_actions(actions):
    """액션 리스트를 화이트리스트로 검증. 통과하면 None, 실패 시 SettingsError."""
    if not isinstance(actions, list):
        raise SettingsError('actions는 리스트여야 합니다.')
    if len(actions) > 50:
        raise SettingsError('한 번에 50개 액션을 넘길 수 없습니다.')
    for a in actions:
        if not isinstance(a, dict) or 'op' not in a:
            raise SettingsError(f'잘못된 액션: {a}')
        op = a['op']
        if op not in ALLOWED_OPS:
            raise SettingsError(f'허용되지 않은 op: {op}')
        required = ALLOWED_OPS[op]
        missing = [k for k in required if not str(a.get(k, '')).strip()]
        if missing:
            raise SettingsError(f"{op}: 필수 필드 누락 {missing}")
        if op == 'update_jig' and not any(k in a for k in ('max_jigs', 'pcs_per_jig', 'name')):
            raise SettingsError('update_jig: 바꿀 필드가 없습니다.')
    return None


def summarize_actions(actions):
    """사람이 읽을 한국어 요약 리스트."""
    out = []
    for a in actions:
        op = a.get('op')
        if op == 'set_config':
            out.append(f"설정 {a.get('key')} → {a.get('value')}")
        elif op == 'update_jig':
            parts = [f"{k}={a[k]}" for k in ('name', 'max_jigs', 'pcs_per_jig') if k in a]
            out.append(f"지그 {a.get('code')} 수정: {', '.join(parts)}")
        elif op == 'add_jig':
            out.append(f"지그 추가 {a.get('code')}:{a.get('name')} ({a.get('max_jigs')}지그)")
        elif op == 'delete_jig':
            out.append(f"지그 삭제 {a.get('code')}")
        elif op == 'add_item':
            out.append(f"아이템 추가 {a.get('car_type')}/{a.get('item_name')}/{a.get('color')}")
        elif op == 'delete_item':
            out.append(f"아이템 삭제 {a.get('car_type')}/{a.get('item_name')}/{a.get('color')}")
        else:
            out.append(str(a))
    return out
