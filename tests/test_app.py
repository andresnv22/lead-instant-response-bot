from unittest.mock import MagicMock, patch
from openpyxl import load_workbook
from fastapi.testclient import TestClient

import app as lead_app

client = TestClient(lead_app.app)


def test_health():
    res = client.get("/health")
    assert res.status_code == 200
    assert res.json()["status"] == "ok"


def test_rejects_invalid_webhook_secret(monkeypatch):
    monkeypatch.setenv("WEBHOOK_SECRET", "top-secret")
    res = client.post(
        "/webhook/lead",
        json={
            "name": "Carlos",
            "email": "carlos@empresa.com",
            "phone": "+573001112233",
            "source": "Meta Ads",
            "message": "Quiero cotizar",
        },
        headers={"X-Webhook-Secret": "wrong"},
    )
    assert res.status_code == 403


def test_process_lead_deduplicates_and_sanitizes_excel(tmp_path, monkeypatch):
    monkeypatch.setenv("OPENAI_API_KEY", "sk-test")
    monkeypatch.setenv("WEBHOOK_SECRET", "top-secret")
    monkeypatch.setenv("SMTP_USER", "bot@example.com")
    monkeypatch.setenv("SMTP_PASS", "app-pass")
    monkeypatch.setenv("DATABASE_PATH", str(tmp_path / "leads.db"))
    excel_path = tmp_path / "leads.xlsx"
    monkeypatch.setenv("LEADS_EXCEL_PATH", str(excel_path))

    mock_resp = MagicMock()
    mock_resp.choices = [
        MagicMock(message=MagicMock(content='{"score": "ALTO", "instant_reply": "Hola!"}'))
    ]
    payload = {
        "name": "=CMD|'/C calc'!A0",
        "email": "carlos@empresa.com",
        "phone": "+573001112233",
        "source": "Meta Ads",
        "message": "Quiero cotizar urgente",
    }

    with patch("app.OpenAI") as mock_openai, patch("app.smtplib.SMTP") as mock_smtp:
        mock_openai.return_value.chat.completions.create.return_value = mock_resp
        r1 = client.post("/webhook/lead", json=payload, headers={"X-Webhook-Secret": "top-secret"})
        r2 = client.post("/webhook/lead", json=payload, headers={"X-Webhook-Secret": "top-secret"})

    assert r1.status_code == 200
    assert r1.json()["status"] == "processed"
    assert r1.json()["score"] == "ALTO"
    assert r2.status_code == 200
    assert r2.json()["status"] == "duplicate_ignored"
    mock_smtp.return_value.__enter__.return_value.send_message.assert_called_once()

    wb = load_workbook(excel_path)
    ws = wb.active
    assert ws.max_row == 2
    assert ws.cell(row=2, column=2).value.startswith("'")



def test_rejects_missing_webhook_secret(monkeypatch, tmp_path):
    monkeypatch.delenv("WEBHOOK_SECRET", raising=False)
    monkeypatch.setenv("DATABASE_PATH", str(tmp_path / "leads.db"))
    res = client.post(
        "/webhook/lead",
        json={
            "name": "Carlos",
            "email": "carlos@example.com",
            "phone": "+573001112233",
            "source": "form",
            "message": "Info",
        },
    )
    assert res.status_code == 500
    assert res.json()["detail"] == "WEBHOOK_SECRET is not configured"


def test_failed_smtp_is_retried_for_duplicate(tmp_path, monkeypatch):
    monkeypatch.setenv("OPENAI_API_KEY", "sk-test")
    monkeypatch.setenv("WEBHOOK_SECRET", "top-secret")
    monkeypatch.setenv("SMTP_USER", "bot@example.com")
    monkeypatch.setenv("SMTP_PASS", "app-pass")
    monkeypatch.setenv("DATABASE_PATH", str(tmp_path / "retry.db"))
    monkeypatch.setenv("LEADS_EXCEL_PATH", str(tmp_path / "leads.xlsx"))
    payload = {
        "name": "Carlos",
        "email": "carlos@example.com",
        "phone": "+573001112233",
        "source": "form",
        "message": "Necesito información",
    }
    ai_response = MagicMock()
    ai_response.choices = [MagicMock(message=MagicMock(
        content='{"score":"MEDIO","instant_reply":"Recibimos tu solicitud"}'
    ))]
    with patch("app.OpenAI") as mock_openai, patch("app.smtplib.SMTP") as mock_smtp:
        mock_openai.return_value.chat.completions.create.return_value = ai_response
        mock_smtp.return_value.__enter__.return_value.send_message.side_effect = [
            RuntimeError("SMTP temporarily unavailable"),
            None,
        ]
        first = client.post("/webhook/lead", json=payload, headers={"X-Webhook-Secret": "top-secret"})
        second = client.post("/webhook/lead", json=payload, headers={"X-Webhook-Secret": "top-secret"})

    assert first.status_code == 200
    assert first.json()["email_status"] == "smtp_failed"
    assert second.status_code == 200
    assert second.json()["status"] == "email_retried"
    assert second.json()["email_status"] == "sent"
    mock_smtp.return_value.__enter__.return_value.send_message.assert_called()



def test_startup_refuses_missing_webhook_secret(monkeypatch):
    monkeypatch.delenv("WEBHOOK_SECRET", raising=False)
    import pytest
    with pytest.raises(RuntimeError, match="WEBHOOK_SECRET is required"):
        lead_app.validate_required_secrets()
