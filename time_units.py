"""Numerical X conversions shared by preview and Origin export."""
import re
RAW='원본 유지'
SECONDS='초 (s) → 시간 (h)'
MINUTES='분 (min) → 시간 (h)'
MILLI='밀리초 (ms) → 시간 (h)'
HOURS='시간 (h) 유지'
CAPACITY='Ah/g → mAh/g'
CUSTOM='직접 배율 입력'
FACTORS={RAW:1., SECONDS:1/3600, MINUTES:1/60, MILLI:1/3600000,HOURS:1.,CAPACITY:1000.}
OPTIONS=(*FACTORS,CUSTOM)
TIME_MODES={SECONDS,MINUTES,MILLI,HOURS}
def is_time(name):
    return bool(re.search(r'time|시간|elapsed|duration',name,re.I))
def suggest(name):
    n=name.lower().strip().replace(' ','')
    if is_time(name):
        if re.search(r'(\(|\[|_|/)(ms|msec|milliseconds?|밀리초)(\)|\]|$)',n) or '밀리초' in n: return MILLI
        if re.search(r'(\(|\[|_|/)(min|mins|minutes?|분)(\)|\]|$)',n): return MINUTES
        if re.search(r'(\(|\[|_|/)(h|hr|hrs|hours?|시간)(\)|\]|$)',n): return HOURS
        if re.search(r'(\(|\[|_|/)(s|sec|secs|seconds?|초)(\)|\]|$)',n): return SECONDS
    if 'ah/g' in n and 'mah/g' not in n: return CAPACITY
    return RAW

def axis_label(name,mode):
    if mode in TIME_MODES: return 'Test time (h)'
    if mode==CAPACITY: return 'Specific capacity (mAh/g)'
    n=name.lower()
    if '용량' in name or 'q_s' in n or 'capacity' in n:
        if 'mah/g' in n: return 'Specific capacity (mAh/g)'
        if 'ah/g' in n: return 'Specific capacity (Ah/g)'
    return name
