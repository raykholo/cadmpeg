"""One version rule for the Fixture Builders (our rule, 2026-11-21).

A builder version is YYYY.MM.DD.N. The date is max(today UTC, last published date) and never in the
future. On the last published date the counter is last + 1; on a later date it restarts at 1. Versions
never go backwards. Each generator keeps its own BUILDER_VERSION and LAST_PUBLISHED and passes them in.
"""
import datetime


def parse_version(version):
    parts = version.split('.')
    if len(parts) != 4 or not all(p.isdigit() for p in parts):
        raise ValueError('builder version must be YYYY.MM.DD.N: ' + version)
    return datetime.date(int(parts[0]), int(parts[1]), int(parts[2])), int(parts[3])


def today_utc():
    return datetime.datetime.now(datetime.timezone.utc).date()


def next_version(last_published, today=None):
    """date = max(today, last published date); counter = last + 1 on that same date, else 1."""
    last_date, last_n = parse_version(last_published)
    date = max(today or today_utc(), last_date)
    n = last_n + 1 if date == last_date else 1
    return '%04d.%02d.%02d.%d' % (date.year, date.month, date.day, n)


def check_version_date(version, last_published, today=None):
    """Refuse a version dated after max(today UTC, last published date), or one behind the last published."""
    built, n = parse_version(version)
    last_date, last_n = parse_version(last_published)
    today = today or today_utc()
    if built > max(today, last_date):
        raise ValueError('builder version %s is dated in the future (today is %s UTC, last published %s); next is %s'
                         % (version, today.isoformat(), last_published, next_version(last_published, today)))
    if (built, n) < (last_date, last_n):
        raise ValueError('builder version %s goes backwards from the last published %s' % (version, last_published))
    return built
