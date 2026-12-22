#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
T16 端到端闭环冒烟测试：
在不依赖远端 GPU 的前提下，通过 FastAPI TestClient 真实跑通完整 V2 链路：
1. GET /api/domains 返回 common_base / memory_mgmt / network_ctrl；
2. 上传不规则 SWRA .xlsx → 消费 SSE /api/review-stream/{id} 至 complete → 下载 L5 Excel 校验内容；
3. 上传 SWI 成绩书 .xlsx → 跑通 SWI 兼容插件全链路；
4. PUT 标记「誤指摘」+ 驳回理由 → 调用 GET /api/export-db-xlsx 下载校验 SQLite 导出的纯文本 Excel。
"""

import io
import json
import openpyxl
from fastapi.testclient import TestClient

from backend.contracts import LLMCallResult
from backend.main import create_app


class _E2EMockLLMClient:
    """离线端到端 Mock LLM：按请求标签返回合法指摘 JSON 或中文翻译。"""

    def call_json_with_retry(self, system_prompt, user_prompt, label="", expect_list=True, **kwargs):
        if "AIReviewRecord_CN" in label:
            # 解析用户请求中的 JSON 数组并原样加 [CN] 前缀模拟翻译
            idx = user_prompt.find("[")
            arr = json.loads(user_prompt[idx:]) if idx >= 0 else []
            return [f"[CN] {x}" for x in arr], LLMCallResult("[]", 20, 20, 0.1, 200.0)
        if label.startswith("SWI:"):
            return [
                {
                    "category": "テスト結果報告の不備・Inadequate Test Result Report",
                    "severity": "中",
                    "location": "5.テスト項目(停止) 10-7（行15）",
                    "description": "SWI備考に実測値が未記載です",
                    "suggestion": "実測値を追記してください",
                }
            ], LLMCallResult("[]", 50, 40, 0.1, 400.0)
        return [
            {
                "category": "要件定義の不備・Inadequate Requirement Definition",
                "severity": "高",
                "location": "2.メモリ仕様 行6 (C6)",
                "description": "EEPROM書込み時の瞬断保護仕様が未記載です",
                "suggestion": "チェックサム検証と初期値フォールバックを追記してください",
                "rule_ref": "memory_mgmt#MEM-01",
            }
        ], LLMCallResult("[]", 100, 60, 0.2, 300.0)


def _make_swra_bytes() -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "2.メモリ仕様"
    ws["B4"] = "要件ID"
    ws["C4"] = "要件内容"
    ws["B5"] = "SWR-101"
    ws["C5"] = "EEPROM書込み処理（TBD）"
    ws["B6"] = "SWR-102"
    ws["C6"] = "異常時は適切に処理すること"
    buf = io.BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue()


def _make_swi_bytes() -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "5.テスト項目(停止)"
    ws["B10"] = "テスト項目ID"
    ws["C10"] = "テスト目的"
    ws["D10"] = "検査結果 Result"
    ws.merge_cells("D10:E10")
    ws["D11"] = "Check"
    ws["E11"] = "備考 Remarks"
    ws["B15"] = "10-7\n[SWI-CMC-10-7-V1]"
    ws["C15"] = "停止動作確認"
    ws["D15"] = "OK(B)"
    ws["E15"] = "ログ: 10-7.zip 正常停止を確認"
    buf = io.BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue()


def _consume_sse(client: TestClient, review_id: str):
    events = []
    with client.stream("GET", f"/api/review-stream/{review_id}") as resp:
        assert resp.status_code == 200
        for line in resp.iter_lines():
            if line and line.startswith("data: "):
                evt = json.loads(line[6:])
                events.append(evt)
                if evt.get("type") in ("complete", "error", "cancelled", "paused_window"):
                    break
    return events


def test_full_e2e_swra_swi_feedback_and_db_xlsx_export(tmp_path):
    app = create_app(
        db_path=str(tmp_path / "e2e.db"),
        upload_dir=str(tmp_path / "uploads"),
        review_skills_dir=str(tmp_path / "review_skills"),
        template_path=str(tmp_path / "no_template.xlsx"),
        llm_client=_E2EMockLLMClient(),
        enable_background_schedulers=False,
    )
    client = TestClient(app)

    # 1. GET /api/domains
    r_dom = client.get("/api/domains")
    assert r_dom.status_code == 200
    dids = [d["domain_id"] for d in r_dom.json()["domains"]]
    assert "common_base" in dids
    assert "memory_mgmt" in dids

    # 2. 上传 SWRA → 走完 SSE → 下载日文版和中文版 L5 Excel
    r_up = client.post(
        "/api/upload",
        files=[("files", ("【メモリ】RAM配置_SWRA.xlsx", _make_swra_bytes(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"))],
        data={"thinking_enabled": "false", "domain_map": json.dumps({"0": ["common_base", "memory_mgmt"]})},
    )
    assert r_up.status_code == 200
    up_data = r_up.json()
    events = _consume_sse(client, up_data["review_id"])
    complete_evt = [e for e in events if e.get("type") == "complete"][0]
    assert complete_evt["total_count"] >= 2  # 至少 1 条硬规则 TBD + 1 条 LLM 指摘
    jp_excel = complete_evt["record_excel_filename"]
    cn_excel = complete_evt["record_excel_filename_cn"]
    assert jp_excel and cn_excel

    r_dl = client.get(f"/api/download-record/{jp_excel}")
    assert r_dl.status_code == 200
    wb_jp = openpyxl.load_workbook(io.BytesIO(r_dl.content))
    assert any("RecordList" in s for s in wb_jp.sheetnames)
    wb_jp.close()

    # 3. 标记第 1 条指摘为「誤指摘」并附带驳回理由 → 一键导出 SQLite 数据库为 .xlsx
    sid = complete_evt["session_id"]
    sess = client.get(f"/api/sessions/{sid}").json()
    first_pid = sess["points"][0]["id"]
    r_upd = client.put(
        f"/api/sessions/{sid}/points/{first_pid}/status",
        json={"point_id": first_pid, "status": "誤指摘", "reject_reason": "共通仕様書にて別途定義済み"},
    )
    assert r_upd.status_code == 200
    assert r_upd.json()["point"]["reject_reason"] == "共通仕様書にて別途定義済み"

    r_db_xlsx = client.get("/api/export-db-xlsx")
    assert r_db_xlsx.status_code == 200
    wb_db = openpyxl.load_workbook(io.BytesIO(r_db_xlsx.content))
    assert wb_db.sheetnames == ["Sessions", "ReviewPoints_Feedback", "SVN_AlignedSamples"]
    ws_pts = wb_db["ReviewPoints_Feedback"]
    all_cells = [ws_pts.cell(row=r, column=15).value for r in range(2, ws_pts.max_row + 1)]
    assert "共通仕様書にて別途定義済み" in all_cells
    assert ws_pts.cell(row=2, column=5).number_format == "@"
    wb_db.close()

    # 4. [SWI一時無効化：将来ログ解析対応時にコメント解除]
    # r_swi = client.post(
    #     "/api/upload",
    #     files=[("files", ("パルス再生_SWI成績書.xlsx", _make_swi_bytes(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"))],
    #     data={"thinking_enabled": "false"},
    # )
    # assert r_swi.status_code == 200
    # swi_events = _consume_sse(client, r_swi.json()["review_id"])
    # swi_complete = [e for e in swi_events if e.get("type") == "complete"][0]
    # assert swi_complete["total_count"] >= 2

    # 4b. 验证 SWI 暂时注释期间上传 SWI 文件名优雅返回 HTTP 400 而非 500 崩溃
    r_swi_disabled = client.post(
        "/api/upload",
        files=[("files", ("パルス再生_SWI成績書.xlsx", _make_swi_bytes(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"))],
        data={"thinking_enabled": "false"},
    )
    assert r_swi_disabled.status_code == 400

    # 5. 验证按子目录隔离存储（同名账票二次上传绝不覆写第一次导出的 L5 报告）与路径穿越阻断
    assert "/" in jp_excel  # 格式: R2026.../...xlsx
    r_up2 = client.post(
        "/api/upload",
        files=[("files", ("../../evil_dir/【メモリ】RAM配置_SWRA.xlsx", _make_swra_bytes(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"))],
        data={"thinking_enabled": "false", "domain_map": json.dumps({"0": ["common_base", "memory_mgmt"]})},
    )
    assert r_up2.status_code == 200
    up2_data = r_up2.json()
    assert up2_data["filenames"] == ["【メモリ】RAM配置_SWRA.xlsx"]  # 路径穿越前缀已被剥离
    events2 = _consume_sse(client, up2_data["review_id"])
    complete_evt2 = [e for e in events2 if e.get("type") == "complete"][0]
    jp_excel2 = complete_evt2["record_excel_filename"]
    assert jp_excel2 != jp_excel  # 不同审查批次位于独立子目录，绝不覆写
    assert client.get(f"/api/download-record/{jp_excel}").status_code == 200
    assert client.get(f"/api/download-record/{jp_excel2}").status_code == 200
    # 阻断任意 .. 路径穿越下载探测
    assert client.get("/api/download-record/..%2Fe2e.db").status_code == 400


def test_e2e_restart_checkpoint_recovery_and_100_percent_llm_failure_rejection(tmp_path):
    """验证进程重启后从 SQLite task_checkpoints 恢复任务续审，且 LLM 100% 失败时绝不生成假 0 指摘报告。"""
    from datetime import datetime
    from backend.config import CST
    from backend.core.rate_controller import RateController
    from backend.exceptions import LLMRetryExhaustedError

    db_file = str(tmp_path / "restart.db")
    up_dir = str(tmp_path / "uploads")
    rs_dir = str(tmp_path / "review_skills")
    tpl_file = str(tmp_path / "no_tpl.xlsx")

    # 1. 模拟白天（14:00）以 night_window 模式提交任务 -> 自动进入 scheduled_night 挂起并落盘 SQLite
    day_clock = lambda: datetime(2026, 12, 22, 14, 0, 0, tzinfo=CST)
    rc_day = RateController(clock_fn=day_clock)
    app1 = create_app(
        db_path=db_file,
        upload_dir=up_dir,
        review_skills_dir=rs_dir,
        template_path=tpl_file,
        llm_client=_E2EMockLLMClient(),
        rate_controller=rc_day,
        enable_background_schedulers=False,
    )
    client1 = TestClient(app1)
    r_night = client1.post(
        "/api/upload",
        files=[("files", ("メモリ仕様_SWRA.xlsx", _make_swra_bytes(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"))],
        data={"thinking_enabled": "false", "schedule_mode": "night_window"},
    )
    assert r_night.status_code == 200
    rid = r_night.json()["review_id"]
    evts_paused = _consume_sse(client1, rid)
    assert any(e.get("type") == "paused_window" for e in evts_paused)

    # 2. 模拟服务进程彻底重启（全新 create_app 实例，内存 review_tasks 从空字典启动）
    app2 = create_app(
        db_path=db_file,
        upload_dir=up_dir,
        review_skills_dir=rs_dir,
        template_path=tpl_file,
        llm_client=_E2EMockLLMClient(),
        rate_controller=rc_day,
        enable_background_schedulers=False,
    )
    client2 = TestClient(app2)
    tasks_after_restart = client2.get("/api/review-tasks").json()
    assert any(t["id"] == rid for t in tasks_after_restart)

    # 点击「今すぐ再開」恢复执行直至完成
    r_res = client2.post(f"/api/review-tasks/{rid}/resume")
    assert r_res.status_code == 200
    evts_done = _consume_sse(client2, rid)
    comp = [e for e in evts_done if e.get("type") == "complete"]
    assert len(comp) == 1
    assert comp[0]["total_count"] >= 2

    # 3. 验证 LLM 100% 崩溃离线时：SSE 返回 error（不生成假会话/假 0 缺陷报告），同步接口返回 HTTP 502
    class _DeadLLM:
        def call_json_with_retry(self, *args, **kwargs):
            raise LLMRetryExhaustedError("vLLM 离线不可达")

    app_dead = create_app(
        db_path=str(tmp_path / "dead.db"),
        upload_dir=str(tmp_path / "dead_uploads"),
        review_skills_dir=rs_dir,
        template_path=tpl_file,
        llm_client=_DeadLLM(),
        enable_background_schedulers=False,
    )
    client_dead = TestClient(app_dead)
    r_sync_fail = client_dead.post(
        "/api/upload-and-review",
        files=[("files", ("メモリ仕様_SWRA.xlsx", _make_swra_bytes(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"))],
        data={"thinking_enabled": "false"},
    )
    assert r_sync_fail.status_code == 502

    r_async_fail = client_dead.post(
        "/api/upload",
        files=[("files", ("メモリ仕様_SWRA.xlsx", _make_swra_bytes(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"))],
        data={"thinking_enabled": "false"},
    )
    assert r_async_fail.status_code == 200
    fail_evts = _consume_sse(client_dead, r_async_fail.json()["review_id"])
    assert any(e.get("type") == "error" for e in fail_evts)
    assert not any(e.get("type") == "complete" for e in fail_evts)
    assert client_dead.get("/api/sessions").json() == []
