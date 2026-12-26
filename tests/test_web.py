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
    resp = client.post(
        "/run",
        data=_sample_upload_data(csrf_token=token),
        content_type="multipart/form-data",
    )
    assert resp.status_code == 200
    body = resp.get_data(as_text=True)
    # sample_data has no Jul-Mar budget, so outlook is blocked and run is marked DRAFT
    assert "DRAFT" in body
    assert "Incomplete full-year outlook" in body
    for tab in ("Brief", "P&amp;L", "Variances", "Prompts", "Follow-ups", "Run log"):
        assert tab in body
    assert "Traceback" not in body


def test_download_review_returns_valid_xlsx(client):
    token = _csrf(client)
    run_resp = client.post(
        "/run",
        data=_sample_upload_data(csrf_token=token),
        content_type="multipart/form-data",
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
    resp = client.post("/run", data=data, content_type="multipart/form-data")
    assert resp.status_code == 200
    body = resp.get_data(as_text=True)
    assert "Confirm" in body
    assert "June_2026_GL.csv" in body
    assert "Checks passed" not in body
    assert "Close Package" not in body
