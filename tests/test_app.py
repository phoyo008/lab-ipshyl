import io

import pytest

import app as lab_app

PATIENT = {'nombre': 'Ana Perez', 'documento': '123', 'referencia': 'REF1', 'fecha': '2026-12-13'}


@pytest.fixture
def client(monkeypatch, tmp_path):
    lab_app.app.config.update(TESTING=True, UPLOAD_FOLDER=str(tmp_path))
    lab_app.limiter.enabled = False
    with lab_app.database.connect() as conn:
        for table in ('envios', 'pending_sends', 'login_attempts'):
            conn.execute(f'DELETE FROM {table}')
    monkeypatch.setattr(lab_app, 'extract_pdf_data', lambda path: dict(PATIENT))
    monkeypatch.setattr(lab_app, 'mark_sent_in_sheet', lambda row: True)
    monkeypatch.setattr(lab_app, 'mark_no_email_in_sheet', lambda row: True)
    test_client = lab_app.app.test_client()
    with test_client.session_transaction() as session:
        session['logged_in'] = True
    return test_client


def _use_directory_email(monkeypatch, email, sheet_row=7):
    monkeypatch.setattr(lab_app, 'find_email_in_sheets', lambda documento: (email, sheet_row))


def _upload(client):
    return client.post(
        '/api/preview-pdf',
        data={'file': (io.BytesIO(b'%PDF-1.4 test'), 'result.pdf')},
        content_type='multipart/form-data',
    )


def _envios():
    with lab_app.database.connect() as conn:
        return conn.execute('SELECT * FROM envios ORDER BY id').fetchall()


def _pending():
    with lab_app.database.connect() as conn:
        return conn.execute('SELECT * FROM pending_sends').fetchall()


def test_preview_blocks_typo_domain_and_suggests_the_fix(client, monkeypatch):
    _use_directory_email(monkeypatch, 'ana@gmal.com')

    response = _upload(client)

    body = response.get_json()
    assert response.status_code == 400
    assert 'ana@gmail.com' in body['error']
    assert body['suggestion'] == 'ana@gmail.com'
    assert 'token' not in body
    assert _pending() == []


def test_blocked_typo_is_logged_with_the_address_and_never_as_sent(client, monkeypatch):
    _use_directory_email(monkeypatch, 'ana@gmal.com')

    _upload(client)

    rows = _envios()
    assert len(rows) == 1
    assert rows[0]['email'] == 'ana@gmal.com'
    assert rows[0]['estado'].startswith('Error')
    assert rows[0]['estado'] != 'Enviado'


def test_preview_accepts_a_valid_address(client, monkeypatch):
    _use_directory_email(monkeypatch, 'ana@gmail.com')

    response = _upload(client)

    assert response.status_code == 200
    assert response.get_json()['email'] == 'ana@gmail.com'
    assert len(_pending()) == 1


def test_allowlisted_domain_is_not_blocked(client, monkeypatch):
    monkeypatch.setenv('EMAIL_DOMAIN_ALLOWLIST', 'example.org, gmal.com')
    _use_directory_email(monkeypatch, 'ana@gmal.com')

    response = _upload(client)

    assert response.status_code == 200


def test_confirm_send_saves_the_recipient_as_sent(client, monkeypatch):
    _use_directory_email(monkeypatch, 'ana@gmail.com')
    sent_to = []
    monkeypatch.setattr(lab_app, 'send_email', lambda to_email, patient_name, items: sent_to.append(to_email) or True)
    token = _upload(client).get_json()['token']

    response = client.post('/api/confirm-send', json={'tokens': [token]})

    body = response.get_json()
    rows = _envios()
    assert response.status_code == 200
    assert body['success'] is True
    assert body['warnings'] == []
    assert sent_to == ['ana@gmail.com']
    assert [(r['email'], r['estado']) for r in rows] == [('ana@gmail.com', 'Enviado')]


def test_failed_send_is_saved_with_the_recipient_address(client, monkeypatch):
    _use_directory_email(monkeypatch, 'ana@gmail.com')
    monkeypatch.setattr(lab_app, 'send_email', lambda to_email, patient_name, items: False)
    token = _upload(client).get_json()['token']

    response = client.post('/api/confirm-send', json={'tokens': [token]})

    rows = _envios()
    assert response.status_code == 500
    assert rows[0]['email'] == 'ana@gmail.com'
    assert rows[0]['estado'].startswith('Error')


def test_confirm_send_warns_when_the_delivery_could_not_be_logged(client, monkeypatch):
    _use_directory_email(monkeypatch, 'ana@gmail.com')
    monkeypatch.setattr(lab_app, 'send_email', lambda to_email, patient_name, items: True)
    token = _upload(client).get_json()['token']
    monkeypatch.setattr(lab_app, 'save_to_db', lambda *args, **kwargs: False)

    response = client.post('/api/confirm-send', json={'tokens': [token]})

    body = response.get_json()
    assert response.status_code == 200
    assert len(body['sent_groups']) == 1
    assert len(body['warnings']) == 1
    assert 'history' in body['warnings'][0]


def test_save_to_db_returns_false_instead_of_hiding_a_storage_failure(monkeypatch):
    class BrokenDatabase:
        def connect(self):
            raise RuntimeError('database unreachable')

    monkeypatch.setattr(lab_app, 'database', BrokenDatabase())

    assert lab_app.save_to_db('Ana', '123', 'ana@gmail.com', 'REF1', '2026-12-13', 'Enviado') is False


def test_reports_page_lists_saved_deliveries(client):
    lab_app.save_to_db('Ana Perez', '123', 'ana@gmail.com', 'REF1', '2026-12-13', 'Enviado')

    response = client.get('/reportes')

    assert response.status_code == 200
    assert b'ana@gmail.com' in response.data


def test_login_lockout_after_too_many_failures(client):
    for _ in range(lab_app.LOGIN_MAX_ATTEMPTS):
        lab_app.record_failed_login('9.9.9.9')

    locked, minutes_left = lab_app.is_ip_locked('9.9.9.9')

    assert locked is True
    assert minutes_left >= 1
    lab_app.reset_login_attempts('9.9.9.9')
    assert lab_app.is_ip_locked('9.9.9.9') == (False, 0)


def test_cancel_send_removes_the_pending_delivery(client, monkeypatch):
    _use_directory_email(monkeypatch, 'ana@gmail.com')
    token = _upload(client).get_json()['token']

    response = client.post('/api/cancel-send', json={'token': token})

    assert response.status_code == 200
    assert _pending() == []


def test_stale_pending_sends_are_cleaned_up(client, monkeypatch):
    _use_directory_email(monkeypatch, 'ana@gmail.com')
    _upload(client)
    with lab_app.database.connect() as conn:
        conn.execute("UPDATE pending_sends SET created_at = '2000-01-01 00:00:00'")

    lab_app.cleanup_stale_pending_sends()

    assert _pending() == []


def test_connection_check_reports_the_database(client, monkeypatch):
    monkeypatch.setattr(lab_app, 'get_sheets_client', lambda: (_ for _ in ()).throw(RuntimeError('offline')))

    body = client.get('/api/test-connection').get_json()

    assert body['resultados']['database']['ok'] is True
    assert 'SQLite' in body['resultados']['database']['mensaje']
