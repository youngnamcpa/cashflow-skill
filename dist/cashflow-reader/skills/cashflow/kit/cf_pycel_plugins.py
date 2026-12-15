# -*- coding: utf-8 -*-
"""cf_recalc.py 가 쓰는 pycel 함수 보충.

pycel 은 엑셀 함수를 다 구현하지 않았다. 정산표에서 필요한 것만 여기에
채운다. 없는 함수 하나가 그 셀에서 끝나지 않고 **그 셀에 매달린 통계표 전체**를
무너뜨리기 때문에, 검증 블록이 통째로 '실패'로 나온다.

예: 연결정산표의 손익 시트가 XLOOKUP 으로 계정을 끌어오면, 그 한 함수 때문에
현금흐름표 시트의 검증이 전부 실패한다. 조정 수식에는 아무 문제가 없는데도.

pycel 은 ExcelCompiler(filename=..., plugins=(...)) 로 이 모듈을 받는다.
"""
from __future__ import unicode_literals

from pycel.excelutil import ERROR_CODES, NA_ERROR, VALUE_ERROR
from pycel.lib.function_helpers import excel_helper


def _flat(arr):
    """pycel 은 범위를 행의 튜플로 준다. 한 줄짜리 벡터로 편다."""
    if not isinstance(arr, tuple):
        return [arr]
    if arr and isinstance(arr[0], tuple):
        if len(arr) == 1:                      # 1행 x n열
            return list(arr[0])
        if len(arr[0]) == 1:                   # n행 x 1열
            return [row[0] for row in arr]
        # 직사각형이면 행 우선으로 편다. XLOOKUP 은 벡터끼리 쓰는 것이 정상이다
        return [v for row in arr for v in row]
    return list(arr)


def _cmp_key(v):
    """숫자와 글자를 섞어 비교하지 않는다. 엑셀도 형이 다르면 안 맞는다."""
    if isinstance(v, bool):
        return (2, v)
    if isinstance(v, (int, float)):
        return (0, v)
    return (1, str(v).lower())


def _xlookup(lookup_value, lookup_array, return_array,
             if_not_found=None, match_mode=0, search_mode=1):
    """XLOOKUP 의 알맹이. 데코레이터를 거치지 않고 xmatch 에서도 부른다.

    일치방식  0 정확히(기본) / -1 이하 중 가장 큰 값 / 1 이상 중 가장 작은 값
    검색방향  1 처음부터(기본) / -1 끝에서부터

    와일드카드(2)와 이진검색(±2)은 구현하지 않았다. 정산표에서 쓰이는 것을
    본 적이 없고, 틀린 답을 내느니 #N/A 를 내는 편이 낫다.
    """
    if lookup_value in ERROR_CODES:
        return lookup_value
    keys = _flat(lookup_array)
    vals = _flat(return_array)
    if not keys or len(keys) != len(vals):
        return VALUE_ERROR
    try:
        match_mode = int(match_mode or 0)
        search_mode = int(search_mode or 1)
    except (TypeError, ValueError):
        return VALUE_ERROR
    if match_mode not in (0, -1, 1) or search_mode not in (1, -1):
        return NA_ERROR                        # 흉내내지 않는다

    order = range(len(keys)) if search_mode == 1 else range(len(keys) - 1, -1, -1)

    # 1) 정확히 일치
    for i in order:
        k = keys[i]
        if k == lookup_value or (
                isinstance(k, str) and isinstance(lookup_value, str)
                and k.strip().lower() == lookup_value.strip().lower()):
            return vals[i]
    if match_mode == 0:
        return NA_ERROR if if_not_found is None else if_not_found

    # 2) 근사. 형이 같은 것끼리만 견준다
    try:
        target = _cmp_key(lookup_value)
    except Exception:
        return NA_ERROR if if_not_found is None else if_not_found
    best, best_key = None, None
    for i in range(len(keys)):
        try:
            k = _cmp_key(keys[i])
        except Exception:
            continue
        if k[0] != target[0]:
            continue
        if match_mode == -1 and k <= target:
            if best_key is None or k > best_key:
                best, best_key = i, k
        elif match_mode == 1 and k >= target:
            if best_key is None or k < best_key:
                best, best_key = i, k
    if best is None:
        return NA_ERROR if if_not_found is None else if_not_found
    return vals[best]


@excel_helper(cse_params=0, err_str_params=0)
def xlookup(lookup_value, lookup_array, return_array,
            if_not_found=None, match_mode=0, search_mode=1):
    """XLOOKUP(찾을값, 찾을범위, 반환범위, [없을때], [일치방식], [검색방향])"""
    return _xlookup(lookup_value, lookup_array, return_array,
                    if_not_found, match_mode, search_mode)


@excel_helper(cse_params=0, err_str_params=0)
def xmatch(lookup_value, lookup_array, match_mode=0, search_mode=1):
    """XMATCH(찾을값, 찾을범위, [일치방식], [검색방향]) — 자리(1부터)를 돌려준다."""
    keys = _flat(lookup_array)
    pos = tuple((i,) for i in range(1, len(keys) + 1))
    return _xlookup(lookup_value, lookup_array, pos, None,
                    match_mode, search_mode)
