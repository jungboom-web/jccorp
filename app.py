#!/usr/bin/env python3
"""
jccorp V3.36 app.py 자동 패치 스크립트
적용 내용:
1) github_pull_json_file_ex / github_push_json_file_ex 진입 시 _refresh_github_env() 호출
2) github_push_json_file_ex에서 GET 응답 상태(last_get_status) 추적 및 PUT 404 시 _classify_github_put_404() 진단 메시지 노출
3) /api/stocks/learning, /api/stocks/learning/sync, /api/stocks/learn 진입 시 _refresh_github_env() 호출
4) _push_merged_learning_with_conflict_retry()에서 max_retries=3, retry_on_conflict=True 보강
"""
import os
import shutil
import py_compile

TARGET_FILE = "app.py"
BACKUP_FILE = "app.py.bak"


def apply_patch():
    if not os.path.exists(TARGET_FILE):
        raise FileNotFoundError(f"{TARGET_FILE} 파일을 현재 폴더에서 찾을 수 없습니다.")

    with open(TARGET_FILE, "r", encoding="utf-8") as f:
        src = f.read()

    # 백업 생성
    shutil.copy2(TARGET_FILE, BACKUP_FILE)
    print(f"[백업 완료] {BACKUP_FILE}")

    replacements = [
        (
            "github_pull_json_file_ex 환경변수 갱신",
            '    if not (GITHUB_TOKEN and GITHUB_REPO):\n        return None, None, "disabled", "GitHub 환경변수(GITHUB_TOKEN/GITHUB_REPO) 미설정"',
            '    _refresh_github_env()\n    if not (GITHUB_TOKEN and GITHUB_REPO):\n        return None, None, "disabled", "GitHub 환경변수(GITHUB_TOKEN/GITHUB_REPO) 미설정"',
        ),
        (
            "github_push_json_file_ex 환경변수 갱신",
            '    if not (GITHUB_TOKEN and GITHUB_REPO):\n        return False, None, 0, "GitHub 환경변수(GITHUB_TOKEN/GITHUB_REPO) 미설정"',
            '    _refresh_github_env()\n    if not (GITHUB_TOKEN and GITHUB_REPO):\n        return False, None, 0, "GitHub 환경변수(GITHUB_TOKEN/GITHUB_REPO) 미설정"',
        ),
        (
            "github_push_json_file_ex last_get_status 추적",
            '    last_status = 0\n    last_error = None\n    try:\n        async with httpx.AsyncClient(timeout=25.0, follow_redirects=True) as client:\n            sha = known_sha\n            for attempt in range(max(1, max_retries)):\n                if attempt > 0 or sha is None:\n                    get_resp = await client.get(url, headers=headers, params={"ref": GITHUB_BRANCH})\n                    if get_resp.status_code == 200:',
            '    last_status = 0\n    last_error = None\n    last_get_status: Optional[int] = None\n    try:\n        async with httpx.AsyncClient(timeout=25.0, follow_redirects=True) as client:\n            sha = known_sha\n            for attempt in range(max(1, max_retries)):\n                if attempt > 0 or sha is None:\n                    get_resp = await client.get(url, headers=headers, params={"ref": GITHUB_BRANCH})\n                    last_get_status = get_resp.status_code\n                    if get_resp.status_code == 200:',
        ),
        (
            "github_push_json_file_ex PUT 404 상세 진단",
            '                    snippet = (put_resp.text or "").strip().replace("\\n", " ")[:200]\n                    last_error = f"GitHub PUT HTTP {put_resp.status_code}: {snippet}"',
            '                    if put_resp.status_code == 404:\n                        diag = _classify_github_put_404(\n                            GITHUB_REPO,\n                            GITHUB_BRANCH,\n                            repo_path.strip().lstrip("/"),\n                            sha,\n                            last_get_status,\n                            put_resp,\n                        )\n                        last_error = (\n                            f"GitHub PUT HTTP 404 [{diag[\'reason\']}]: {diag[\'hint\']} "\n                            f"(repo={diag[\'repo\']}, branch={diag[\'branch\']}, path={diag[\'path\']}, "\n                            f"get_status={diag[\'get_status\']}, req_id={diag[\'gh_request_id\'] or \'none\'}, "\n                            f"scopes={diag[\'oauth_scopes\']})"\n                        )\n                    else:\n                        snippet = (put_resp.text or "").strip().replace("\\n", " ")[:200]\n                        last_error = f"GitHub PUT HTTP {put_resp.status_code}: {snippet}"',
        ),
        (
            "/api/stocks/learning 환경변수 갱신",
            '@stock_router.get("/learning")\nasync def get_stock_learning_corpus(pull: bool = Query(default=True)):\n    async with _get_stock_learning_lock():',
            '@stock_router.get("/learning")\nasync def get_stock_learning_corpus(pull: bool = Query(default=True)):\n    _refresh_github_env()\n    async with _get_stock_learning_lock():',
        ),
        (
            "/api/stocks/learning/sync 환경변수 갱신",
            '@stock_router.post("/learning/sync")\nasync def sync_stock_learning_corpus(req: Optional[TrendLearningImportRequest] = None):\n    want_push = (not req) or bool(req.push_github)',
            '@stock_router.post("/learning/sync")\nasync def sync_stock_learning_corpus(req: Optional[TrendLearningImportRequest] = None):\n    _refresh_github_env()\n    want_push = (not req) or bool(req.push_github)',
        ),
        (
            "/api/stocks/learn 환경변수 갱신",
            '@stock_router.post("/learn")\nasync def save_stock_channel_learning(req: TrendFeedbackRequest):\n    sym = normalize_kr_symbol(req.symbol)',
            '@stock_router.post("/learn")\nasync def save_stock_channel_learning(req: TrendFeedbackRequest):\n    _refresh_github_env()\n    sym = normalize_kr_symbol(req.symbol)',
        ),
        (
            "_push_merged_learning_with_conflict_retry 재시도 보강",
            '        known_sha=sha,\n        max_retries=2,\n        retry_on_conflict=False,',
            '        known_sha=sha,\n        max_retries=3,\n        retry_on_conflict=True,',
        ),
    ]

    applied = 0
    for label, old, new in replacements:
        if old in src:
            src = src.replace(old, new, 1)
            print(f"[적용 완료] {label}")
            applied += 1
        elif new in src:
            print(f"[이미 적용됨] {label}")
        else:
            print(f"[주의 - 미일치] {label} (수동 확인 필요)")

    with open(TARGET_FILE, "w", encoding="utf-8") as f:
        f.write(src)

    py_compile.compile(TARGET_FILE, doraise=True)
    print(f"\n[문법 검사 통과] 총 {applied}개 항목 패치 완료!")


if __name__ == "__main__":
    apply_patch()
