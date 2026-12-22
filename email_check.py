"""
Email address checks run before a lab result is sent.

A syntactically valid address is not necessarily a deliverable one: the email
provider accepts `ana@gmal.com` and only bounces it later, so the app would
record the result as sent. This module catches the common case — a mistyped
mailbox provider — before anything is sent.
"""

from dataclasses import dataclass
import re

# Mailbox providers patients actually use, by name (the part before the first
# dot). A name that is *almost* one of these is treated as a typo of it.
PROVIDER_NAMES: frozenset[str] = frozenset({'gmail', 'hotmail', 'outlook', 'yahoo', 'icloud'})

# These providers only exist under .com; hotmail/outlook/yahoo also have real
# regional domains (hotmail.es, outlook.cl, yahoo.com.co ...).
COM_ONLY_PROVIDERS: frozenset[str] = frozenset({'gmail', 'icloud'})

# Real names that sit one edit away from a provider name and must not be
# flagged (mail.com, email.com, ymail.com, cloud.com ...).
LOOKALIKE_REAL_NAMES: frozenset[str] = frozenset({'mail', 'email', 'ymail', 'cloud'})

# Mistyped endings of ".com".
COM_TYPOS: frozenset[str] = frozenset({
    'con', 'cm', 'om', 'co', 'comm', 'coom', 'cmo', 'ocm', 'vom', 'xom', 'cim', 'clm', 'col', 'c',
})

# Longer provider names tolerate two wrong characters before they stop being
# recognisable; short ones would produce false positives at that distance.
LONG_NAME_MIN_LENGTH = 7
MAX_EDITS_SHORT_NAME = 1
MAX_EDITS_LONG_NAME = 2

_LOCAL_PART_RE = re.compile(r'^[^\s@]+$')
_DOMAIN_LABEL_RE = re.compile(r'^[a-z0-9]([a-z0-9-]*[a-z0-9])?$')
_TLD_RE = re.compile(r'^[a-z]{2,}$')


@dataclass(frozen=True)
class EmailCheck:
    ok: bool
    reason: str | None = None
    suggestion: str | None = None


def _edit_distance(a: str, b: str) -> int:
    """Damerau-Levenshtein distance (a swap of adjacent letters counts as one edit)."""
    previous_previous: list[int] = []
    previous = list(range(len(b) + 1))
    for i, char_a in enumerate(a, start=1):
        current = [i]
        for j, char_b in enumerate(b, start=1):
            cost = 0 if char_a == char_b else 1
            best = min(previous[j] + 1, current[j - 1] + 1, previous[j - 1] + cost)
            is_swap = i > 1 and j > 1 and char_a == b[j - 2] and a[i - 2] == char_b
            if is_swap:
                best = min(best, previous_previous[j - 2] + 1)
            current.append(best)
        previous_previous, previous = previous, current
    return previous[-1]


def _is_well_formed_domain(domain: str) -> bool:
    labels = domain.split('.')
    if len(labels) < 2:
        return False
    if not all(_DOMAIN_LABEL_RE.match(label) for label in labels):
        return False
    return bool(_TLD_RE.match(labels[-1]))


def _closest_provider_name(name: str) -> str | None:
    """Return the provider this name is a likely typo of, if any."""
    if name in LOOKALIKE_REAL_NAMES:
        return None
    candidates = []
    for provider in PROVIDER_NAMES:
        max_edits = (
            MAX_EDITS_LONG_NAME if len(provider) >= LONG_NAME_MIN_LENGTH
            else MAX_EDITS_SHORT_NAME
        )
        distance = _edit_distance(name, provider)
        if 0 < distance <= max_edits:
            candidates.append((distance, provider))
    return min(candidates)[1] if candidates else None


def _intended_domain(domain: str) -> str | None:
    """Return the domain the patient most likely meant, or None if `domain` looks fine."""
    name, _, suffix = domain.partition('.')
    if name in PROVIDER_NAMES:
        is_wrong_suffix = suffix in COM_TYPOS or (name in COM_ONLY_PROVIDERS and suffix != 'com')
        return f'{name}.com' if is_wrong_suffix else None

    provider = _closest_provider_name(name)
    if provider is None:
        return None
    keeps_suffix = provider not in COM_ONLY_PROVIDERS and suffix not in COM_TYPOS
    return f'{provider}.{suffix}' if keeps_suffix else f'{provider}.com'


def check_email(address: str, extra_allowed_domains: frozenset[str] | set[str] = frozenset()) -> EmailCheck:
    """
    Decide whether a result may be sent to `address`.

    `extra_allowed_domains` lets the clinic accept a real domain that happens
    to resemble a common provider.
    """
    cleaned = (address or '').strip()
    local, separator, raw_domain = cleaned.rpartition('@')
    domain = raw_domain.lower()

    is_well_formed = (
        bool(separator)
        and '@' not in local
        and bool(_LOCAL_PART_RE.match(local))
        and _is_well_formed_domain(domain)
    )
    if not is_well_formed:
        return EmailCheck(ok=False, reason=f'Invalid email: {cleaned}')

    if domain in {d.lower() for d in extra_allowed_domains}:
        return EmailCheck(ok=True)

    intended = _intended_domain(domain)
    if intended is None:
        return EmailCheck(ok=True)

    suggestion = f'{local}@{intended}'
    return EmailCheck(
        ok=False,
        reason=(
            f'Email looks mistyped: {cleaned} — did you mean {suggestion}? '
            'Nothing was sent. Correct it in the directory and upload the PDF again.'
        ),
        suggestion=suggestion,
    )
