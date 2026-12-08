"""Tests for the Neon (Postgres) Tally reference store.

The store talks to a real Neon database, so the CRUD paths are *integration*
tests: they run only when a throwaway test database URL is provided via the
``BOE_TEST_DATABASE_URL`` environment variable (they create/drop their own rows
by unique name and never touch production data). The pure helpers and error
handling are always tested without a database.
"""

from __future__ import annotations

import os
import uuid
from contextlib import nullcontext
from unittest.mock import Mock

import pytest

from boe_converter.tally_store import (
    BuyerRecord,
    SellerRecord,
    StoreError,
    TallyStore,
    _as_lines,
    _dsn,
    _row_to_buyer,
    _row_to_seller,
)


# ---------------------------------------------------------------------------
# DB-free unit tests (helpers, records, error handling)
# ---------------------------------------------------------------------------
def test_record_defaults():
    assert BuyerRecord().address_lines == []
    assert SellerRecord().address_lines == []


def test_as_lines_handles_list_str_and_garbage():
    assert _as_lines(["a", 1]) == ["a", "1"]
    assert _as_lines('["x", "y"]') == ["x", "y"]
    assert _as_lines("not json") == []
    assert _as_lines(None) == []


def test_row_to_buyer_coerces_nulls():
    b = _row_to_buyer(
        {"name": "ACME", "gstin": None, "state": None, "pincode": None, "address_lines": ["A/43"]}
    )
    assert b.name == "ACME"
    assert b.gstin == "" and b.state == "" and b.pincode == ""
    assert b.address_lines == ["A/43"]


def test_row_to_seller_coerces_nulls():
    s = _row_to_seller({"name": "Prayan", "country": None, "address_lines": None})
    assert s.name == "Prayan" and s.country == "" and s.address_lines == []


def test_dsn_prefers_explicit_then_env(monkeypatch):
    monkeypatch.delenv("DATABASE_URL", raising=False)
    monkeypatch.delenv("NEON_DATABASE_URL", raising=False)
    assert _dsn("postgresql://explicit") == "postgresql://explicit"
    monkeypatch.setenv("DATABASE_URL", "postgresql://from-env")
    assert _dsn(None) == "postgresql://from-env"


def test_dsn_missing_raises(monkeypatch):
    monkeypatch.delenv("DATABASE_URL", raising=False)
    monkeypatch.delenv("NEON_DATABASE_URL", raising=False)
    with pytest.raises(StoreError):
        _dsn(None)


def test_constructor_requires_dsn(monkeypatch):
    monkeypatch.delenv("DATABASE_URL", raising=False)
    monkeypatch.delenv("NEON_DATABASE_URL", raising=False)
    with pytest.raises(StoreError):
        TallyStore()


def test_schema_sql_with_percent_comments_is_not_parameter_bound(monkeypatch):
    store = TallyStore(dsn="postgresql://unused")
    cursor = Mock()
    monkeypatch.setattr(store, "_cursor", lambda: nullcontext((None, cursor)))
    store.init_schema()
    sql, params = cursor.execute.call_args.args
    assert "18.00%" in sql
    assert params is None


# ---------------------------------------------------------------------------
# Integration tests (real Neon DB) — opt in via BOE_TEST_DATABASE_URL
# ---------------------------------------------------------------------------
_TEST_DSN = os.environ.get("BOE_TEST_DATABASE_URL")
integration = pytest.mark.skipif(
    not _TEST_DSN, reason="set BOE_TEST_DATABASE_URL to run Neon integration tests"
)


@pytest.fixture()
def store():
    s = TallyStore(dsn=_TEST_DSN)
    s.init_schema()
    yield s


@integration
def test_ping_ok(store):
    store.ping()  # must not raise


@integration
def test_parameterless_queries_preserve_literal_percent_signs(store):
    # Schema initialization also contains '%' in SQL comments. These statements
    # exercise all three helpers with the real driver's placeholder parser.
    store._exec("SELECT 1 -- ledger name: IGST Purchase @ 18.00 %")
    assert store._query("SELECT '50%' AS label, 10 % 3 AS remainder") == [
        {"label": "50%", "remainder": 1}
    ]
    assert store._exec_returning("SELECT '50%' AS label") == 1
    value = "50% O'Reilly"
    assert store._query("SELECT %s AS label", (value,)) == [{"label": value}]


@integration
def test_stock_item_add_list_delete(store):
    name = f"TEST STOCK {uuid.uuid4().hex[:8]}"
    try:
        assert store.add_stock_item(name)
        assert not store.add_stock_item(name.lower())  # case-insensitive dedup
        assert name in store.list_stock_items()
    finally:
        assert store.delete_stock_item(name)
        assert name not in store.list_stock_items()


@integration
def test_stock_items_scoped_by_company(store):
    tag = uuid.uuid4().hex[:8]
    name = f"WIDGET {tag}"
    ca, cb = f"CoA {tag}", f"CoB {tag}"
    try:
        # Same stock name can exist under two different companies.
        assert store.add_stock_item(name, ca)
        assert store.add_stock_item(name, cb)
        # Same name+company is de-duplicated (case-insensitive).
        assert not store.add_stock_item(name.lower(), ca)
        assert store.list_stock_items(ca) == [name]
        assert store.list_stock_items(cb) == [name]
        assert ca in store.list_companies() and cb in store.list_companies()
        # Deleting for one company leaves the other intact.
        assert store.delete_stock_item(name, ca)
        assert store.list_stock_items(ca) == []
        assert store.list_stock_items(cb) == [name]
    finally:
        store.delete_stock_item(name, ca)
        store.delete_stock_item(name, cb)


@integration
def test_buyer_crud(store):
    name = f"TEST BUYER {uuid.uuid4().hex[:8]}"
    try:
        store.add_buyer(
            BuyerRecord(name=name, gstin="27AAYFG7003K1ZW", state="Maharashtra",
                        pincode="400080", address_lines=["A/43", "Mulund"])
        )
        found = store.find_buyer(name.lower())
        assert found and found.gstin == "27AAYFG7003K1ZW"
        assert found.address_lines == ["A/43", "Mulund"]
        # Upsert on same name (case-insensitive).
        store.add_buyer(BuyerRecord(name=name.lower(), gstin="NEW"))
        assert store.find_buyer(name).gstin == "NEW"
    finally:
        assert store.delete_buyer(name)


@integration
def test_seller_crud(store):
    name = f"TEST SELLER {uuid.uuid4().hex[:8]}"
    try:
        store.add_seller(SellerRecord(name=name, country="China", address_lines=["Room 203"]))
        found = store.find_seller(name)
        assert found and found.country == "China"
    finally:
        assert store.delete_seller(name)


@integration
def test_stock_item_carries_hs_code(store):
    tag = uuid.uuid4().hex[:8]
    comp = f"HsCo {tag}"
    name = f"WIDGET {tag}"
    try:
        assert store.add_stock_item(name, comp, "96071190")
        full = store.list_stock_items_full(comp)
        assert (name, "96071190") in full
        # replace_company_stock updates HS codes and handles renames/deletes.
        store.replace_company_stock(comp, [(name, "42029900"), (f"NEW {tag}", "")])
        got = dict(store.list_stock_items_full(comp))
        assert got[name] == "42029900"
        assert got[f"NEW {tag}"] == ""
    finally:
        store.replace_company_stock(comp, [])


@integration
def test_bulk_add_stock_items(store):
    tag = uuid.uuid4().hex[:8]
    comp = f"BulkCo {tag}"
    names = [f"BULK {tag} A", f"BULK {tag} B", f"bulk {tag} a"]  # last is a dup
    try:
        added = store.add_stock_items(names, comp)
        assert added == 2  # dup ignored (case-insensitive)
        listed = store.list_stock_items(comp)
        assert f"BULK {tag} A" in listed and f"BULK {tag} B" in listed
    finally:
        store.delete_stock_item(f"BULK {tag} A", comp)
        store.delete_stock_item(f"BULK {tag} B", comp)


@integration
def test_bulk_add_stock_items_with_per_row_company(store):
    tag = uuid.uuid4().hex[:8]
    ca, cb = f"CoA {tag}", f"CoB {tag}"
    rows = [(f"P {tag}", ca), (f"Q {tag}", cb)]
    try:
        assert store.add_stock_items(rows) == 2
        assert store.list_stock_items(ca) == [f"P {tag}"]
        assert store.list_stock_items(cb) == [f"Q {tag}"]
    finally:
        store.delete_stock_item(f"P {tag}", ca)
        store.delete_stock_item(f"Q {tag}", cb)


@integration
def test_bulk_add_buyers_and_sellers(store):
    tag = uuid.uuid4().hex[:8]
    b = [BuyerRecord(name=f"BB {tag} 1", gstin="27X"), BuyerRecord(name=f"BB {tag} 2")]
    s = [SellerRecord(name=f"SS {tag} 1", country="China")]
    try:
        assert store.add_buyers(b) == 2
        assert store.add_sellers(s) == 1
        assert store.find_buyer(f"BB {tag} 1").gstin == "27X"
        assert store.find_seller(f"SS {tag} 1").country == "China"
    finally:
        store.delete_buyer(f"BB {tag} 1")
        store.delete_buyer(f"BB {tag} 2")
        store.delete_seller(f"SS {tag} 1")
