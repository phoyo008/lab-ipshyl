"""
Storage tests. They always run against SQLite; set TEST_DATABASE_URL to a
throwaway Postgres database to run the same tests against Postgres as well.
"""

import os

import pytest

from db import Database, DatabaseConfigError

BACKENDS = ['sqlite'] + (['postgres'] if os.getenv('TEST_DATABASE_URL') else [])
TABLES = ('envios', 'pending_sends', 'login_attempts')


@pytest.fixture(params=BACKENDS)
def database(request, tmp_path):
    if request.param == 'sqlite':
        instance = Database(sqlite_path=str(tmp_path / 'test.db'))
    else:
        instance = Database(postgres_url=os.environ['TEST_DATABASE_URL'])
        with instance.connect() as conn:
            for table in TABLES:
                conn.execute(f'DROP TABLE IF EXISTS {table}')
    instance.init_schema()
    return instance


def _insert_envio(database, email='ana@gmail.com', estado='Enviado'):
    with database.connect() as conn:
        conn.execute(
            '''INSERT INTO envios (fecha_envio, nombre, documento, email, referencia, fecha_resultado, estado)
               VALUES (?, ?, ?, ?, ?, ?, ?)''',
            ('2026-12-14 10:00:00', 'Ana Perez', '123', email, 'REF1', '2026-12-13', estado),
        )


def test_init_schema_is_idempotent(database):
    database.init_schema()

    with database.connect() as conn:
        rows = conn.execute('SELECT * FROM envios').fetchall()
    assert rows == []


def test_inserted_row_is_read_back_by_column_name(database):
    _insert_envio(database, email='ana@gmail.com')

    with database.connect() as conn:
        row = conn.execute('SELECT * FROM envios WHERE documento = ?', ('123',)).fetchone()

    assert row['email'] == 'ana@gmail.com'
    assert row['estado'] == 'Enviado'
    assert row['id'] >= 1


def test_ids_increase_so_newest_first_ordering_works(database):
    _insert_envio(database, email='first@gmail.com')
    _insert_envio(database, email='second@gmail.com')

    with database.connect() as conn:
        rows = conn.execute('SELECT * FROM envios ORDER BY id DESC').fetchall()

    assert [r['email'] for r in rows] == ['second@gmail.com', 'first@gmail.com']


def test_fetchone_returns_none_when_no_row_matches(database):
    with database.connect() as conn:
        row = conn.execute('SELECT * FROM envios WHERE documento = ?', ('nope',)).fetchone()

    assert row is None


def test_changes_are_rolled_back_when_the_block_raises(database):
    with pytest.raises(RuntimeError):
        with database.connect() as conn:
            conn.execute(
                'INSERT INTO login_attempts (ip, failed_count, locked_until, last_attempt) VALUES (?, 1, NULL, ?)',
                ('1.2.3.4', '2026-12-14T10:00:00'),
            )
            raise RuntimeError('boom')

    with database.connect() as conn:
        rows = conn.execute('SELECT * FROM login_attempts').fetchall()
    assert rows == []


def test_null_and_integer_values_round_trip(database):
    with database.connect() as conn:
        conn.execute(
            '''INSERT INTO pending_sends
               (token, filepath, nombre, documento, email, referencia, fecha, sheet_row, created_at)
               VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)''',
            ('tok', '/tmp/a.pdf', 'Ana', '123', 'ana@gmail.com', 'REF1', None, 42, '2026-12-14 10:00:00'),
        )

    with database.connect() as conn:
        row = conn.execute('SELECT * FROM pending_sends WHERE token = ?', ('tok',)).fetchone()

    assert row['sheet_row'] == 42
    assert row['fecha'] is None


def test_ping_reports_backend(database):
    assert database.ping() is True
    assert database.backend in ('sqlite', 'postgres')


def test_from_env_prefers_database_url(monkeypatch):
    monkeypatch.setenv('DATABASE_URL', 'postgresql://user:pw@host:6543/postgres')

    assert Database.from_env().backend == 'postgres'


def test_from_env_uses_sqlite_path_when_no_database_url(monkeypatch, tmp_path):
    monkeypatch.delenv('DATABASE_URL', raising=False)
    monkeypatch.setenv('DATABASE_PATH', str(tmp_path / 'data' / 'reportes.db'))

    instance = Database.from_env()

    assert instance.backend == 'sqlite'
    assert instance.is_durable is True


def test_from_env_flags_tmp_fallback_as_not_durable(monkeypatch):
    monkeypatch.delenv('DATABASE_URL', raising=False)
    monkeypatch.delenv('DATABASE_PATH', raising=False)
    monkeypatch.setenv('FLASK_ENV', 'production')

    assert Database.from_env().is_durable is False


def test_from_env_rejects_non_postgres_database_url(monkeypatch):
    monkeypatch.setenv('DATABASE_URL', 'mysql://user:pw@host/db')

    with pytest.raises(DatabaseConfigError):
        Database.from_env()


def test_describe_never_exposes_the_password():
    instance = Database(postgres_url='postgresql://user:s3cret@db.example.com:6543/postgres')

    assert 's3cret' not in instance.describe()
    assert 'db.example.com' in instance.describe()


def test_nul_bytes_from_defective_pdf_fonts_do_not_break_saving(database):
    _insert_envio(database, email='ana@gmail.com', estado='Envi\x00ado')

    with database.connect() as conn:
        row = conn.execute('SELECT * FROM envios').fetchone()

    assert row['estado'].replace('\x00', '') == 'Enviado'


def test_delete_returning_hands_back_the_removed_row(database):
    with database.connect() as conn:
        conn.execute(
            '''INSERT INTO pending_sends (token, filepath, created_at) VALUES (?, ?, ?)''',
            ('tok', '/tmp/a.pdf', '2026-12-14 10:00:00'),
        )

    with database.connect() as conn:
        first = conn.execute('DELETE FROM pending_sends WHERE token = ? RETURNING *', ('tok',)).fetchone()
    with database.connect() as conn:
        second = conn.execute('DELETE FROM pending_sends WHERE token = ? RETURNING *', ('tok',)).fetchone()

    assert first['filepath'] == '/tmp/a.pdf'
    assert second is None
