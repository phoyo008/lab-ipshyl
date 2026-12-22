import pytest

from email_check import check_email


@pytest.mark.parametrize('address', [
    'ana.perez@gmail.com',
    'ANA@GMAIL.COM',
    'ana@hotmail.com',
    'ana@hotmail.es',
    'ana@outlook.com',
    'ana@outlook.es',
    'ana@yahoo.com',
    'ana@yahoo.es',
    'ana@icloud.com',
    'ana@live.com',
    'ana@mail.com',
    'ana@ymail.com',
    'ana@ips-hyl.com',
    'ana@unal.edu.co',
    'ana@hotmail.cl',
    'ana@outlook.cl',
    'ana@outlook.pe',
    'ana@hotmail.de',
    'ana@yahoo.com.co',
    'ana@cloud.com',
    'ana@life.com',
    'ana@email.com',
    'ana@me.com',
    'añ@gmail.com',
])
def test_accepts_valid_addresses(address):
    result = check_email(address)

    assert result.ok is True
    assert result.suggestion is None


@pytest.mark.parametrize('address, expected_suggestion', [
    ('ana@gmal.com', 'ana@gmail.com'),
    ('ana@gmial.com', 'ana@gmail.com'),
    ('ana@gamil.com', 'ana@gmail.com'),
    ('ana@gmaill.com', 'ana@gmail.com'),
    ('ana@gnail.com', 'ana@gmail.com'),
    ('ana@gmail.con', 'ana@gmail.com'),
    ('ana@gmail.co', 'ana@gmail.com'),
    ('ana@gmail.comm', 'ana@gmail.com'),
    ('Ana@Gmal.com', 'Ana@gmail.com'),
    ('ana@hotmial.com', 'ana@hotmail.com'),
    ('ana@hotmai.com', 'ana@hotmail.com'),
    ('ana@hotmal.co', 'ana@hotmail.com'),
    ('ana@outlok.com', 'ana@outlook.com'),
    ('ana@yaho.com', 'ana@yahoo.com'),
    ('ana@iclud.com', 'ana@icloud.com'),
    ('ana@hotmial.es', 'ana@hotmail.es'),
    ('ana@hotmail.con', 'ana@hotmail.com'),
    ('ana@gmail.es', 'ana@gmail.com'),
])
def test_rejects_typo_domains_with_suggestion(address, expected_suggestion):
    result = check_email(address)

    assert result.ok is False
    assert result.suggestion == expected_suggestion
    assert expected_suggestion in result.reason


@pytest.mark.parametrize('address', [
    '',
    'ana',
    'ana@',
    '@gmail.com',
    'ana@gmail',
    'ana perez@gmail.com',
    'ana@gmail..com',
    'ana@@gmail.com',
    'ana@gmail.com.',
    'ana@-gmail.com',
])
def test_rejects_malformed_addresses(address):
    result = check_email(address)

    assert result.ok is False
    assert result.suggestion is None


def test_allowlisted_domain_is_accepted_even_if_it_looks_like_a_typo():
    result = check_email('ana@gmal.com', extra_allowed_domains={'gmal.com'})

    assert result.ok is True


def test_surrounding_whitespace_is_ignored():
    assert check_email('  ana@gmail.com ').ok is True
