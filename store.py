"""Team workspace storage. Works with any SQLAlchemy URL: Postgres (Supabase, Neon) in production,
SQLite for local testing. Tables are created automatically on first use.

events     one row per event: the whole setup + schedule as JSON, with a version number for safe saves
event_items one row per meeting/polishing status or note, so several people can update the live board
           at the same time without overwriting each other
"""
from __future__ import annotations

import copy
import functools
import threading
import time
import uuid

import sqlalchemy as sa

# Every click reruns the whole page, and each read is a trip to the database (Streamlit Cloud in the US, the
# database in Tokyo: a few tenths of a second each). Reads are therefore kept for a short while. Every save
# made through this app clears them at once, so people working in the app always see each other's changes;
# only an edit made outside the app (straight in the database) can take up to READ_TTL seconds to show.
READ_TTL = 20.0


def _read(fn):
    @functools.wraps(fn)
    def wrapper(self, *args, **kwargs):
        key = (fn.__name__, args, tuple(sorted(kwargs.items())))
        now = time.monotonic()
        with self._lock:
            hit = self._cache.get(key)
            if hit and now - hit[0] < READ_TTL:
                return copy.deepcopy(hit[1])
            gen = self._gen
        val = fn(self, *args, **kwargs)
        with self._lock:
            if self._gen == gen:   # no save happened meanwhile, so this answer is still current
                if len(self._cache) > 300:
                    self._cache = {k: v for k, v in self._cache.items() if now - v[0] < READ_TTL}
                self._cache[key] = (now, val)
        return copy.deepcopy(val)
    return wrapper


def _write(fn):
    @functools.wraps(fn)
    def wrapper(self, *args, **kwargs):
        try:
            return fn(self, *args, **kwargs)
        finally:
            self.forget()
    return wrapper

META = sa.MetaData()
EVENTS = sa.Table(
    "bm_events", META,
    sa.Column("id", sa.String(36), primary_key=True),
    sa.Column("name", sa.Text, nullable=False, default=""),
    sa.Column("data", sa.Text, nullable=False, default="{}"),
    sa.Column("version", sa.Integer, nullable=False, default=1),
    sa.Column("created_at", sa.Float), sa.Column("created_by", sa.Text),
    sa.Column("updated_at", sa.Float), sa.Column("updated_by", sa.Text),
    sa.Column("archived", sa.Boolean, nullable=False, default=False),
)
ITEMS = sa.Table(
    "bm_event_items", META,
    sa.Column("event_id", sa.String(36), primary_key=True),
    sa.Column("item_id", sa.Text, primary_key=True),
    sa.Column("kind", sa.String(16), primary_key=True),       # "status" or "note"
    sa.Column("value", sa.Text, nullable=False, default=""),  # "" means cleared
    sa.Column("updated_at", sa.Float, index=True), sa.Column("updated_by", sa.Text),
)

DIRECTORY = sa.Table(       # the team's company directory: one row per kind ("startup", "partner")
    "bm_directory", META,
    sa.Column("kind", sa.String(16), primary_key=True),
    sa.Column("data", sa.Text, nullable=False, default="{}"),
    sa.Column("version", sa.Integer, nullable=False, default=0),
    sa.Column("updated_at", sa.Float), sa.Column("updated_by", sa.Text),
)

DOCS = sa.Table(            # programs, intake records, report drafts: one JSON document per row
    "bm_docs", META,
    sa.Column("kind", sa.String(24), primary_key=True),
    sa.Column("id", sa.String(200), primary_key=True),
    sa.Column("parent", sa.String(64), index=True),
    sa.Column("name", sa.Text, nullable=False, default=""),
    sa.Column("data", sa.Text, nullable=False, default="{}"),
    sa.Column("version", sa.Integer, nullable=False, default=1),
    sa.Column("updated_at", sa.Float), sa.Column("updated_by", sa.Text),
    sa.Column("archived", sa.Boolean, nullable=False, default=False),
)


FAILS: dict = {}   # url -> (time, reason) of the last failed connection; lives with the server process


def clean_url(url: str) -> str:
    """Postgres URLs as people paste them: the [YOUR-PASSWORD] brackets left around the password, or a
    password with @ # / % in it, which has to be escaped inside a URL."""
    from urllib.parse import quote, unquote
    url = url.strip().strip('"').strip("'").strip()
    if "://" not in url or "@" not in url:
        return url
    scheme, rest = url.split("://", 1)
    userinfo, hostpart = rest.rsplit("@", 1)
    if ":" not in userinfo:
        return url
    user, pw = userinfo.split(":", 1)
    pw = pw.strip()
    if pw.startswith("[") and pw.endswith("]"):
        pw = pw[1:-1].strip()
    return f"{scheme}://{user}:{quote(unquote(pw), safe='')}@{hostpart}"


class Store:
    def __init__(self, url: str):
        url = clean_url(url)
        for pre in ("postgres://", "postgresql://"):   # use the psycopg 3 driver for plain Postgres URLs
            if url.startswith(pre):
                url = "postgresql+psycopg://" + url[len(pre):]
        kw = {"pool_pre_ping": True}
        if url.startswith("sqlite"):
            kw["connect_args"] = {"check_same_thread": False, "timeout": 15}
        else:
            kw.update(pool_size=3, max_overflow=2, pool_recycle=300)
        self._cache, self._gen, self._lock = {}, 0, threading.Lock()
        self.eng = sa.create_engine(url, **kw)
        META.create_all(self.eng)
        if self.eng.dialect.name == "postgresql":
            # Supabase also serves the public schema over its REST API. Row level security with no policies
            # shuts that door, while this app (the table owner) keeps full access.
            with self.eng.begin() as c:
                for t in META.sorted_tables:
                    c.execute(sa.text(f'alter table "{t.name}" enable row level security'))

    def forget(self) -> None:
        """Drop the kept reads, so the next ones come fresh from the database."""
        with self._lock:
            self._gen += 1
            self._cache = {}

    # ---------------- events ----------------
    @_read
    def list_events(self) -> list[dict]:
        q = (sa.select(EVENTS.c.id, EVENTS.c.name, EVENTS.c.updated_at, EVENTS.c.updated_by, EVENTS.c.version)
             .where(EVENTS.c.archived.is_(False)).order_by(EVENTS.c.updated_at.desc()))
        with self.eng.connect() as c:
            return [dict(r._mapping) for r in c.execute(q)]

    @_write
    def create(self, name: str, data: str, user: str) -> tuple[str, int]:
        eid, now = str(uuid.uuid4()), time.time()
        with self.eng.begin() as c:
            c.execute(EVENTS.insert().values(id=eid, name=name, data=data, version=1, created_at=now,
                                             created_by=user, updated_at=now, updated_by=user, archived=False))
        return eid, 1

    @_read
    def get(self, eid: str) -> dict | None:
        with self.eng.connect() as c:
            r = c.execute(sa.select(EVENTS).where(EVENTS.c.id == eid)).first()
            return dict(r._mapping) if r else None

    @_read
    def head(self, eid: str) -> dict | None:
        q = sa.select(EVENTS.c.version, EVENTS.c.updated_at, EVENTS.c.updated_by, EVENTS.c.archived) \
            .where(EVENTS.c.id == eid)
        with self.eng.connect() as c:
            r = c.execute(q).first()
            return dict(r._mapping) if r else None

    @_write
    def save(self, eid: str, name: str, data: str, version: int, user: str) -> int | None:
        """Save only if nobody else saved since `version`. Returns the new version, or None on conflict."""
        with self.eng.begin() as c:
            res = c.execute(EVENTS.update()
                            .where(EVENTS.c.id == eid, EVENTS.c.version == version)
                            .values(name=name, data=data, version=version + 1,
                                    updated_at=time.time(), updated_by=user))
            return version + 1 if res.rowcount == 1 else None

    @_write
    def archive(self, eid: str, user: str) -> None:
        with self.eng.begin() as c:
            c.execute(EVENTS.update().where(EVENTS.c.id == eid)
                      .values(archived=True, updated_at=time.time(), updated_by=user))

    # ---------------- per-item statuses and notes ----------------
    @_read
    def items(self, eid: str, since: float = 0.0) -> list[dict]:
        q = sa.select(ITEMS).where(ITEMS.c.event_id == eid, ITEMS.c.updated_at > since)
        with self.eng.connect() as c:
            return [dict(r._mapping) for r in c.execute(q)]

    @_write
    def put_items(self, eid: str, rows: list[tuple[str, str, str]], user: str) -> float:
        """rows: (item_id, kind, value). Last write wins per item."""
        now = time.time()
        with self.eng.begin() as c:
            for item_id, kind, value in rows:
                cond = (ITEMS.c.event_id == eid, ITEMS.c.item_id == item_id, ITEMS.c.kind == kind)
                res = c.execute(ITEMS.update().where(*cond).values(value=value, updated_at=now, updated_by=user))
                if res.rowcount == 0:
                    c.execute(ITEMS.insert().values(event_id=eid, item_id=item_id, kind=kind, value=value,
                                                    updated_at=now, updated_by=user))
        return now

    # ---------------- company directory ----------------
    @_read
    def get_dir(self, kind: str) -> dict | None:
        with self.eng.connect() as c:
            r = c.execute(sa.select(DIRECTORY).where(DIRECTORY.c.kind == kind)).first()
            return dict(r._mapping) if r else None

    @_read
    def dir_version(self, kind: str) -> int:
        with self.eng.connect() as c:
            v = c.execute(sa.select(DIRECTORY.c.version).where(DIRECTORY.c.kind == kind)).scalar()
            return int(v or 0)

    @_write
    def save_dir(self, kind: str, data: str, version: int, user: str) -> int | None:
        """Save only if nobody else saved since `version` (0 = never saved). Returns the new version or None."""
        now = time.time()
        with self.eng.begin() as c:
            if version == 0:
                exists = c.execute(sa.select(DIRECTORY.c.kind).where(DIRECTORY.c.kind == kind)).first()
                if exists:
                    return None
                c.execute(DIRECTORY.insert().values(kind=kind, data=data, version=1, updated_at=now, updated_by=user))
                return 1
            res = c.execute(DIRECTORY.update().where(DIRECTORY.c.kind == kind, DIRECTORY.c.version == version)
                            .values(data=data, version=version + 1, updated_at=now, updated_by=user))
            return version + 1 if res.rowcount == 1 else None

    # ---------------- generic documents (programs, intake records, report drafts) ----------------
    @_read
    def doc_list(self, kind: str, parent: str | None = None, with_data: bool = False) -> list[dict]:
        cols = [DOCS.c.id, DOCS.c.name, DOCS.c.parent, DOCS.c.version, DOCS.c.updated_at, DOCS.c.updated_by]
        q = sa.select(*(cols + ([DOCS.c.data] if with_data else []))).where(DOCS.c.kind == kind,
                                                                             DOCS.c.archived.is_(False))
        if parent is not None:
            q = q.where(DOCS.c.parent == parent)
        with self.eng.connect() as c:
            return [dict(r._mapping) for r in c.execute(q.order_by(DOCS.c.updated_at.desc()))]

    @_read
    def doc_get(self, kind: str, id_: str) -> dict | None:
        with self.eng.connect() as c:
            r = c.execute(sa.select(DOCS).where(DOCS.c.kind == kind, DOCS.c.id == id_)).first()
            return dict(r._mapping) if r else None

    @_read
    def doc_version(self, kind: str, id_: str) -> int:
        with self.eng.connect() as c:
            v = c.execute(sa.select(DOCS.c.version).where(DOCS.c.kind == kind, DOCS.c.id == id_)).scalar()
            return int(v or 0)

    @_write
    def doc_put(self, kind: str, id_: str, data: str, version: int, user: str, parent: str = "",
                name: str = "") -> int | None:
        """Create (version 0) or update only if nobody saved since `version`. Returns the new version or None."""
        now = time.time()
        if version == 0:
            try:
                with self.eng.begin() as c:
                    if c.execute(sa.select(DOCS.c.id).where(DOCS.c.kind == kind, DOCS.c.id == id_)).first():
                        return None
                    c.execute(DOCS.insert().values(kind=kind, id=id_, parent=parent, name=name, data=data, version=1,
                                                   updated_at=now, updated_by=user, archived=False))
                return 1
            except sa.exc.IntegrityError:   # someone created it at the same moment
                return None
        with self.eng.begin() as c:
            res = c.execute(DOCS.update().where(DOCS.c.kind == kind, DOCS.c.id == id_, DOCS.c.version == version)
                            .values(data=data, name=name, version=version + 1, updated_at=now, updated_by=user))
            return version + 1 if res.rowcount == 1 else None

    @_write
    def doc_archive(self, kind: str, id_: str, user: str) -> None:
        with self.eng.begin() as c:
            c.execute(DOCS.update().where(DOCS.c.kind == kind, DOCS.c.id == id_)
                      .values(archived=True, updated_at=time.time(), updated_by=user))
