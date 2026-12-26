import io
from pathlib import Path
import re
import zipfile
from openpyxl import load_workbook
import pytest
from web import create_app

SAMPLE_DIR = Path(__file__).resolve().parent.parent / "sample_data"
REQUIRED = ("actuals", "budget", "mapping", "owners", "trial_balance")


def _csrf(client):
    html = client.get("/").get_data(as_text=True)
    m = re.search(r'name="csrf_token"\s+value="([^"]+)"', html)
    assert m, "csrf_token missing from index form"
    return m.group(1)


def _sample_upload_data(period="2026-06", override_actuals=None, csrf_token=None):
    data = {
        "period": period,
        "amount": "10000",
        "percent": "10",
        "fy_start": "4",
    }
    if csrf_token:
        data["csrf_token"] = csrf_token
    for name in REQUIRED:
        if name == "actuals" and override_actuals is not None:
            data[name] = (io.BytesIO(override_actuals), f"{name}.csv")
        else:
            raw = (SAMPLE_DIR / f"{name}.csv").read_bytes()
            data[name] = (io.BytesIO(raw), f"{name}.csv")
    return data


@pytest.fixture()
def client(tmp_path):
    app = create_app(work_dir=tmp_path / "work")
    app.config["TESTING"] = True
    return app.test_client()


def test_index_renders_title_and_form(client):
    resp = client.get("/")
    assert resp.status_code == 200
    body = resp.get_data(as_text=True)
    assert "Monthly Variance Review" in body
    assert "<form" in body
    for name in REQUIRED:
        assert f'name="{name}"' in body


def test_run_renders_checks_and_all_tabs(client):
    token = _csrf(client)
    data = _sample_upload_data(csrf_token=token)
    data["budget_total"] = "8190000"
    resp = client.post(
        "/run",
        data=data,
        content_type="multipart/form-data",
        follow_redirects=True,
    )
    assert resp.status_code == 200
    body = resp.get_data(as_text=True)
    assert "Checks passed" in body
    for tab in ("Brief", "P&amp;L", "Variances", "Prompts", "Follow-ups", "Run log"):
        assert tab in body
    assert "Traceback" not in body


def test_load_sample_shows_checks_passed(client):
    token = _csrf(client)
    resp = client.post("/load-sample", data={"csrf_token": token}, follow_redirects=True)
    assert resp.status_code == 200
    body = resp.get_data(as_text=True)
    assert "Checks passed" in body
    assert "DRAFT" not in body
    assert "4,520,000.00" in body


def test_download_review_returns_valid_xlsx(client):
    token = _csrf(client)
    run_resp = client.post(
        "/run",
        data=_sample_upload_data(csrf_token=token),
        content_type="multipart/form-data",
        follow_redirects=True,
    )
    assert run_resp.status_code == 200

    resp = client.get("/download/review/2026-06")
    assert resp.status_code == 200
    assert resp.mimetype == "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    wb = load_workbook(io.BytesIO(resp.data))
    assert "Brief" in wb.sheetnames
    assert "Mapping" in wb.sheetnames


def test_download_owners_returns_valid_zip_only_current_run(client, tmp_path):
    token = _csrf(client)
    run_resp = client.post(
        "/run",
        data=_sample_upload_data(csrf_token=token),
        content_type="multipart/form-data",
        follow_redirects=True,
    )
    assert run_resp.status_code == 200

    # Plant an unrelated stale file in outputs/owners to confirm ZIP only includes this run's owner_files
    stale = tmp_path / "work" / "2026-06" / "outputs" / "owners" / "STALE.xlsx"
    stale.write_bytes(b"not-from-this-run")

    resp = client.get("/download/owners/2026-06")
    assert resp.status_code == 200
    assert resp.mimetype == "application/zip"
    with zipfile.ZipFile(io.BytesIO(resp.data)) as zf:
        names = sorted(zf.namelist())
        assert "STALE.xlsx" not in names
        assert names == ["HR.xlsx", "SALES.xlsx", "TECH.xlsx"]
        for name in names:
            assert load_workbook(io.BytesIO(zf.read(name))).active.max_row >= 2


def test_bad_data_shows_plain_error_without_traceback(client):
    token = _csrf(client)
    bad_actuals = (SAMPLE_DIR / "actuals.csv").read_bytes() + b"2026-06,6000,TECH,x,1.005\n"
    resp = client.post(
        "/run",
        data=_sample_upload_data(override_actuals=bad_actuals, csrf_token=token),
        content_type="multipart/form-data",
    )
    assert resp.status_code == 400
    body = resp.get_data(as_text=True)
    assert "bad amount" in body.lower()
    assert "1.005" in body
    assert "Traceback" not in body


@pytest.mark.parametrize("bad_period", ["../2026-06", "2026-13", "not-a-period", "..%2F2026-06"])
def test_invalid_period_rejected(client, bad_period):
    token = _csrf(client)
    post_resp = client.post(
        "/run",
        data=_sample_upload_data(period=bad_period, csrf_token=token),
        content_type="multipart/form-data",
    )
    assert post_resp.status_code == 400
    body = post_resp.get_data(as_text=True)
    assert "YYYY-MM" in body
    assert "Traceback" not in body

    rev_resp = client.get(f"/download/review/{bad_period}")
    assert rev_resp.status_code in (400, 404)
    own_resp = client.get(f"/download/owners/{bad_period}")
    assert own_resp.status_code in (400, 404)


def test_csrf_missing_rejected_on_post(client):
    assert client.post("/reset", data={"period": "2026-06"}).status_code == 403
    assert client.post("/load-sample").status_code == 403
    assert client.post("/run", data=_sample_upload_data(), content_type="multipart/form-data").status_code == 403


def test_host_header_rejected(client):
    resp = client.get("/", headers={"Host": "evil.example.com"})
    assert resp.status_code == 403


def test_dropzone_non_canonical_files_require_confirmation(client):
    token = _csrf(client)
    renamed = {
        "actuals.csv": "June_2026_GL.csv",
        "budget.csv": "FY26_Bud.csv",
        "mapping.csv": "acct_map.csv",
        "owners.csv": "cc_owners.csv",
        "trial_balance.csv": "TB_June.csv",
    }
    files = [(io.BytesIO((SAMPLE_DIR / k).read_bytes()), v) for k, v in renamed.items()]
    data = {
        "csrf_token": token,
        "period": "2026-06",
        "amount": "10000",
        "percent": "10",
        "fy_start": "4",
        "csv_files": files,
    }
    resp = client.post("/run", data=data, content_type="multipart/form-data", follow_redirects=True)
    assert resp.status_code == 200
    body = resp.get_data(as_text=True)
    assert "Confirm" in body
    assert "June_2026_GL.csv" in body
    assert "Checks passed" not in body
    assert "Close Package" not in body


def test_follow_ups_persist_across_periods_and_survive_reset(client, tmp_path):
    token = _csrf(client)
    # 1. Run June
    resp = client.post("/run", data=_sample_upload_data(period="2026-06", csrf_token=token), content_type="multipart/form-data", follow_redirects=True)
    assert resp.status_code == 200

    # 2. Fill HR.xlsx with accepted timing follow-up and re-run June
    hr_path = tmp_path / "work" / "2026-06" / "outputs" / "owners" / "HR.xlsx"
    wb = load_workbook(hr_path)
    ws = wb.active
    head = [c.value for c in ws[1]]
    vals = {
        "reason": "Agency ramp",
        "nature": "timing",
        "expected_month": "2026-07",
        "action": "June web follow-up",
        "accepted": "yes",
    }
    for k, v in vals.items():
        ws.cell(2, head.index(k) + 1, v)
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    resp = client.post(
        "/run",
        data={
            "csrf_token": token,
            "period": "2026-06",
            "amount": "10000",
            "percent": "10",
            "fy_start": "4",
            "answers": (buf, "HR.xlsx"),
        },
        content_type="multipart/form-data",
        follow_redirects=True,
    )
    assert resp.status_code == 200
    assert "June web follow-up" in resp.get_data(as_text=True)

    # 3. Reset June — open items must survive outside the period folder
    reset_resp = client.post("/reset", data={"csrf_token": token, "period": "2026-06"})
    assert reset_resp.status_code == 200
    assert not (tmp_path / "work" / "2026-06").exists()

    # 4. Run July in the web app and verify June's follow-up carries over
    july_actuals = (SAMPLE_DIR / "actuals.csv").read_bytes() + b"2026-07,4000,SALES,,500000\n"
    july_budget = (SAMPLE_DIR / "budget.csv").read_bytes() + b"2026-07,4000,SALES,500000\n"
    july_tb = (SAMPLE_DIR / "trial_balance.csv").read_bytes() + b"2026-07,4000,500000\n"
    resp_jul = client.post(
        "/run",
        data={
            "csrf_token": token,
            "period": "2026-07",
            "amount": "10000",
            "percent": "10",
            "fy_start": "4",
            "actuals": (io.BytesIO(july_actuals), "actuals.csv"),
            "budget": (io.BytesIO(july_budget), "budget.csv"),
            "mapping": (io.BytesIO((SAMPLE_DIR / "mapping.csv").read_bytes()), "mapping.csv"),
            "owners": (io.BytesIO((SAMPLE_DIR / "owners.csv").read_bytes()), "owners.csv"),
            "trial_balance": (io.BytesIO(july_tb), "trial_balance.csv"),
        },
        content_type="multipart/form-data",
        follow_redirects=True,
    )
    assert resp_jul.status_code == 200
    assert "June web follow-up" in resp_jul.get_data(as_text=True)
    jul_wb = load_workbook(tmp_path / "work" / "2026-07" / "outputs" / "review_2026-07.xlsx")
    fu_rows = list(jul_wb["Follow-ups"].iter_rows(min_row=2, values_only=True))
    assert any(r[4] == "June web follow-up" for r in fu_rows)


def _full_year_budget_bytes():
    return (SAMPLE_DIR / "budget.csv").read_bytes()


def test_web_valid_control_totals_pass_and_persist(client):
    token = _csrf(client)
    bud_bytes = _full_year_budget_bytes()
    bud_total = str(13 * (500000 + 80000 + 20000 + 30000))  # 8190000
    data = {
        "csrf_token": token,
        "period": "2026-06",
        "amount": "10000",
        "percent": "10",
        "fy_start": "4",
        "budget_total": bud_total,
        "actuals": (io.BytesIO((SAMPLE_DIR / "actuals.csv").read_bytes()), "actuals.csv"),
        "budget": (io.BytesIO(bud_bytes), "budget.csv"),
        "mapping": (io.BytesIO((SAMPLE_DIR / "mapping.csv").read_bytes()), "mapping.csv"),
        "owners": (io.BytesIO((SAMPLE_DIR / "owners.csv").read_bytes()), "owners.csv"),
        "trial_balance": (io.BytesIO((SAMPLE_DIR / "trial_balance.csv").read_bytes()), "trial_balance.csv"),
    }
    resp = client.post("/run", data=data, content_type="multipart/form-data", follow_redirects=True)
    assert resp.status_code == 200
    body = resp.get_data(as_text=True)
    assert "Checks passed" in body
    assert f'value="{bud_total}"' in body


def test_web_wrong_control_total_shows_draft_with_both_numbers(client):
    token = _csrf(client)
    bud_bytes = _full_year_budget_bytes()
    data = {
        "csrf_token": token,
        "period": "2026-06",
        "amount": "10000",
        "percent": "10",
        "fy_start": "4",
        "budget_total": "9999999",
        "actuals": (io.BytesIO((SAMPLE_DIR / "actuals.csv").read_bytes()), "actuals.csv"),
        "budget": (io.BytesIO(bud_bytes), "budget.csv"),
        "mapping": (io.BytesIO((SAMPLE_DIR / "mapping.csv").read_bytes()), "mapping.csv"),
        "owners": (io.BytesIO((SAMPLE_DIR / "owners.csv").read_bytes()), "owners.csv"),
        "trial_balance": (io.BytesIO((SAMPLE_DIR / "trial_balance.csv").read_bytes()), "trial_balance.csv"),
    }
    resp = client.post("/run", data=data, content_type="multipart/form-data", follow_redirects=True)
    assert resp.status_code == 200
    body = resp.get_data(as_text=True)
    assert "DRAFT" in body
    assert "9999999" in body
    assert "8190000" in body


def test_web_reset_then_rerun_keeps_open_items(client, tmp_path):
    token = _csrf(client)
    data = _sample_upload_data(period="2026-06", csrf_token=token)
    data["budget_total"] = "8190000"
    assert client.post("/run", data=data, content_type="multipart/form-data", follow_redirects=True).status_code == 200

    hr_path = tmp_path / "work" / "2026-06" / "outputs" / "owners" / "HR.xlsx"
    wb = load_workbook(hr_path)
    ws = wb.active
    head = [c.value for c in ws[1]]
    for k, v in {"reason": "r", "nature": "timing", "expected_month": "2026-07", "action": "Keep across reset rerun", "accepted": "yes"}.items():
        ws.cell(2, head.index(k) + 1, v)
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    r_ans = client.post(
        "/run",
        data={"csrf_token": token, "period": "2026-06", "amount": "10000", "percent": "10", "fy_start": "4", "budget_total": "8190000", "answers": (buf, "HR.xlsx")},
        content_type="multipart/form-data",
        follow_redirects=True,
    )
    assert r_ans.status_code == 200
    assert "Keep across reset rerun" in r_ans.get_data(as_text=True)

    # Reset June, then rerun June with NO answer files -> item MUST survive!
    assert client.post("/reset", data={"csrf_token": token, "period": "2026-06"}).status_code == 200
    r_rerun = client.post("/run", data=_sample_upload_data(period="2026-06", csrf_token=token), content_type="multipart/form-data", follow_redirects=True)
    assert r_rerun.status_code == 200
    assert "Keep across reset rerun" in r_rerun.get_data(as_text=True)
