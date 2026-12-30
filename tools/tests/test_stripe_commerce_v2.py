from __future__ import annotations

import json
import sys
from pathlib import Path
from typing import Any

import pytest


ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "tools"))

import release_product  # noqa: E402
from commerce import stripe_commerce_v2 as cli_commerce  # noqa: E402
from store import stripe_release_core as cli_release_core  # noqa: E402
from tools.commerce import stripe_commerce_v2 as commerce  # noqa: E402
from tools.store import generate_store_products as store_generator  # noqa: E402
from tools.store.stripe_release_core import (  # noqa: E402
    DESKTOP_DOWNLOAD_REDIRECT_URL,
    app_delivery_config,
    base_payload,
    build_app_release,
    sha256_payload,
)


class Page(list):
    def auto_paging_iter(self):
        return iter(self)


class ProductAPI:
    def __init__(self, owner: "FakeStripe") -> None:
        self.owner = owner

    def list(self, **_: Any) -> Page:
        self.owner.api_calls.append("Product.list")
        return Page(self.owner.products.values())

    def create(self, idempotency_key: str, **payload: Any) -> dict[str, Any]:
        self.owner.api_calls.append("Product.create")
        self.owner.idempotency_keys.append(idempotency_key)
        value = {**payload, "id": f"prod_{len(self.owner.products) + 1}", "livemode": True}
        self.owner.products[value["id"]] = value
        return value

    def retrieve(self, object_id: str) -> dict[str, Any]:
        self.owner.api_calls.append("Product.retrieve")
        value = dict(self.owner.products[object_id])
        if self.owner.bad_product_readback:
            value["name"] = "wrong read-back"
        return value


class PriceAPI:
    def __init__(self, owner: "FakeStripe") -> None:
        self.owner = owner

    def list(self, product: str, **_: Any) -> Page:
        self.owner.api_calls.append("Price.list")
        return Page(value for value in self.owner.prices.values() if value["product"] == product and value["active"])

    def create(self, idempotency_key: str, **payload: Any) -> dict[str, Any]:
        self.owner.api_calls.append("Price.create")
        self.owner.idempotency_keys.append(idempotency_key)
        value = {
            **payload,
            "id": f"price_{len(self.owner.prices) + 1}",
            "active": True,
            "livemode": True,
            "type": "one_time",
            "recurring": None,
        }
        self.owner.prices[value["id"]] = value
        return value

    def retrieve(self, object_id: str) -> dict[str, Any]:
        self.owner.api_calls.append("Price.retrieve")
        return dict(self.owner.prices[object_id])


class PaymentLinkAPI:
    def __init__(self, owner: "FakeStripe") -> None:
        self.owner = owner

    def list(self, **_: Any) -> Page:
        self.owner.api_calls.append("PaymentLink.list")
        return Page(value for value in self.owner.links.values() if value["active"])

    def create(self, idempotency_key: str, **payload: Any) -> dict[str, Any]:
        self.owner.api_calls.append("PaymentLink.create")
        self.owner.idempotency_keys.append(idempotency_key)
        link_id = f"plink_{len(self.owner.links) + 1}"
        lines = [dict(line) for line in payload.pop("line_items")]
        value = {
            **payload,
            "id": link_id,
            "url": f"https://buy.stripe.com/{link_id}",
            "active": True,
            "livemode": True,
        }
        self.owner.links[link_id] = value
        self.owner.link_lines[link_id] = lines
        return value

    def retrieve(self, object_id: str) -> dict[str, Any]:
        self.owner.api_calls.append("PaymentLink.retrieve")
        return dict(self.owner.links[object_id])

    def list_line_items(self, object_id: str, **_: Any) -> Page:
        self.owner.api_calls.append("PaymentLink.list_line_items")
        return Page(self.owner.link_lines[object_id])


class FakeStripe:
    def __init__(self) -> None:
        self.api_key = ""
        self.api_calls: list[str] = []
        self.idempotency_keys: list[str] = []
        self.products: dict[str, dict[str, Any]] = {}
        self.prices: dict[str, dict[str, Any]] = {}
        self.links: dict[str, dict[str, Any]] = {}
        self.link_lines: dict[str, list[dict[str, Any]]] = {}
        self.bad_product_readback = False
        self.Product = ProductAPI(self)
        self.Price = PriceAPI(self)
        self.PaymentLink = PaymentLinkAPI(self)


def payload(product_id: str = "example_app") -> dict[str, Any]:
    product_payload = {
        "name": "Example App",
        "description": "Small useful app.",
        "active": True,
        "tax_code": "txcd_10202003",
        "metadata": {"dake_item_id": product_id, "source_original": f"01_apps/{product_id}/ORIGINAL.md"},
    }
    price_payload = {
        "currency": "jpy",
        "unit_amount": 300,
        "product": commerce.PRODUCT_PLACEHOLDER,
        "metadata": {"dake_item_id": product_id},
    }
    link_payload = {
        "line_items": [{"price": commerce.PRICE_PLACEHOLDER, "quantity": 1}],
        "metadata": {"dake_item_id": product_id},
        "payment_intent_data": {"metadata": {"dake_item_id": product_id}},
    }
    return {
        "mode": "dry-run",
        "product_id": product_id,
        "product_type": "app",
        "source_original": f"01_apps/{product_id}/ORIGINAL.md",
        "title": "Example App",
        "price": 300,
        "currency": "jpy",
        "product_payload": product_payload,
        "price_payload": price_payload,
        "payment_link_payload": link_payload,
        "product_payload_sha256": sha256_payload(product_payload),
        "price_payload_sha256": sha256_payload(price_payload),
        "payment_link_payload_sha256": sha256_payload(link_payload),
        "product_idempotency_key": "commerce-product-v2-example",
        "price_idempotency_key": "commerce-price-v2-example",
        "payment_link_idempotency_key": "commerce-link-v2-example",
        "ready_for_live_execution": "yes",
        "secret_read": "no",
        "live_api_called": "no",
        "errors": [],
    }


def test_desktop_private_delivery_adds_canonical_redirect() -> None:
    original = """
- purchase_delivery_method: stripe_session_private_r2
- purchase_delivery_ready: yes
- delivery_object_key: desktop/DAKE_Mail_Draft/current.zip
"""
    delivery = app_delivery_config(original, "DAKE_Mail_Draft")
    assert delivery == {
        "method": "stripe_session_private_r2",
        "ready": "yes",
        "object_key": "desktop/DAKE_Mail_Draft/current.zip",
        "after_completion_url": DESKTOP_DOWNLOAD_REDIRECT_URL,
        "errors": [],
    }

    _, _, payment_link = base_payload(
        product_id="DAKE_Mail_Draft",
        product_type="app",
        title="Dakeメール下書き",
        description="メール下書きを作るDesktop DAKE。",
        price=300,
        currency="jpy",
        source_original="01_apps/DAKE_Mail_Draft/ORIGINAL.md",
        booth_url="",
        github_release_url="",
        tax_code_candidate="txcd_10202003",
        purchase_delivery_method=delivery["method"],
        after_completion_url=delivery["after_completion_url"],
    )
    assert payment_link["after_completion"] == {
        "type": "redirect",
        "redirect": {"url": DESKTOP_DOWNLOAD_REDIRECT_URL},
    }
    assert payment_link["metadata"]["dake_item_id"] == "DAKE_Mail_Draft"
    assert "delivery_object_key" not in json.dumps(payment_link)


@pytest.mark.parametrize(
    ("ready", "object_key"),
    [
        ("no", "desktop/DAKE_Mail_Draft/current.zip"),
        ("yes", "desktop/other/current.zip"),
        ("yes", "../private.zip"),
    ],
)
def test_desktop_private_delivery_stops_when_not_exact(ready: str, object_key: str) -> None:
    original = f"""
- purchase_delivery_method: stripe_session_private_r2
- purchase_delivery_ready: {ready}
- delivery_object_key: {object_key}
"""
    delivery = app_delivery_config(original, "DAKE_Mail_Draft")
    assert delivery["ready"] == "no"
    assert delivery["after_completion_url"] is None
    assert delivery["errors"]


def test_app_without_private_delivery_keeps_existing_payment_link_payload() -> None:
    delivery = app_delivery_config("# ORIGINAL\n", "example_app")
    assert delivery["ready"] == "not_applicable"
    assert delivery["after_completion_url"] is None


def test_app_release_payload_uses_original_delivery_fields() -> None:
    product_id = "DAKE_Mail_Draft"
    result = build_app_release(
        {
            "product_id": product_id,
            "product_type": "app",
            "source_original": f"01_apps/{product_id}/ORIGINAL.md",
            "original_text": """
- purchase_delivery_method: stripe_session_private_r2
- purchase_delivery_ready: yes
- delivery_object_key: desktop/DAKE_Mail_Draft/current.zip
""",
            "item": {
                "title": "Dakeメール下書き",
                "description": "メール下書きを作るDesktop DAKE。",
                "price": 300,
                "currency": "JPY",
                "payment_status": "booth_only",
                "stripe_payment_link": "",
            },
        }
    )
    assert result["ready_for_live_execution"] == "yes"
    assert result["purchase_delivery_method"] == "stripe_session_private_r2"
    assert result["delivery_object_key"] == "desktop/DAKE_Mail_Draft/current.zip"
    assert result["payment_link_payload"]["after_completion"]["redirect"]["url"] == DESKTOP_DOWNLOAD_REDIRECT_URL


def prepare_root(monkeypatch: pytest.MonkeyPatch, tmp_path: Path, data: dict[str, Any]) -> Path:
    monkeypatch.setattr(commerce, "ROOT", tmp_path)
    monkeypatch.setattr(commerce, "ARTIFACT_ROOT", tmp_path / "tools" / "reports" / "release_artifacts")
    original = tmp_path / data["source_original"]
    original.parent.mkdir(parents=True, exist_ok=True)
    lines = ["# ORIGINAL", "", f"- payment_status: {data.get('payment_status_before') or 'booth_only'}"]
    previous_link = data.get("stripe_payment_link_before")
    if previous_link:
        lines.append(f"- Stripe Payment Link: {previous_link}")
    else:
        lines.append("- stripe_payment_link: 未設定")
    original.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return original


def write_original_fixture(monkeypatch: pytest.MonkeyPatch, tmp_path: Path, text: str) -> Path:
    monkeypatch.setattr(commerce, "ROOT", tmp_path)
    source = Path("01_apps/DAKE_Mail_Draft/ORIGINAL.md")
    path = tmp_path / source
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(text, encoding="utf-8")
    return path


@pytest.mark.parametrize(
    "key",
    ["Stripe Payment Link", "stripe_payment_link", "Payment Link", "Stripe URL"],
)
def test_payment_link_compare_and_swap_replaces_legacy_key_in_place(
    monkeypatch: pytest.MonkeyPatch,
    tmp_path: Path,
    key: str,
) -> None:
    old_url = "https://buy.stripe.com/old_mail_draft"
    new_url = "https://buy.stripe.com/new_mail_draft"
    path = write_original_fixture(
        monkeypatch,
        tmp_path,
        f"# ORIGINAL\n\n本文URL: {old_url}\n\n- {key}: {old_url}\n- payment_status: booth_only\n",
    )

    action = commerce.update_original_atomic(
        "01_apps/DAKE_Mail_Draft/ORIGINAL.md",
        new_url,
        expected_previous_link=old_url,
    )

    updated = path.read_text(encoding="utf-8")
    assert action == "updated"
    assert f"- {key}: {new_url}" in updated
    assert f"本文URL: {old_url}" in updated
    assert "- payment_status: stripe_ready" in updated
    if key != "stripe_payment_link":
        assert "- stripe_payment_link:" not in updated


def test_payment_link_compare_and_swap_stops_when_original_changed(
    monkeypatch: pytest.MonkeyPatch,
    tmp_path: Path,
) -> None:
    changed_url = "https://buy.stripe.com/changed_after_dry_run"
    path = write_original_fixture(
        monkeypatch,
        tmp_path,
        f"# ORIGINAL\n\n- Stripe Payment Link: {changed_url}\n- payment_status: stripe_ready\n",
    )
    before = path.read_text(encoding="utf-8")
    with pytest.raises(commerce.SafetyStop, match="Payment Link changed since dry-run"):
        commerce.update_original_atomic(
            "01_apps/DAKE_Mail_Draft/ORIGINAL.md",
            "https://buy.stripe.com/new_mail_draft",
            expected_previous_link="https://buy.stripe.com/old_mail_draft",
        )
    assert path.read_text(encoding="utf-8") == before


def test_payment_link_compare_and_swap_is_unchanged_when_current_is_new(
    monkeypatch: pytest.MonkeyPatch,
    tmp_path: Path,
) -> None:
    new_url = "https://buy.stripe.com/new_mail_draft"
    path = write_original_fixture(
        monkeypatch,
        tmp_path,
        f"# ORIGINAL\n\n- Payment Link: {new_url}\n- payment_status: stripe_ready\n",
    )
    before = path.read_text(encoding="utf-8")
    action = commerce.update_original_atomic(
        "01_apps/DAKE_Mail_Draft/ORIGINAL.md",
        new_url,
        expected_previous_link="https://buy.stripe.com/old_mail_draft",
    )
    assert action == "unchanged"
    assert path.read_text(encoding="utf-8") == before


def test_payment_link_compare_and_swap_adds_canonical_key_when_missing(
    monkeypatch: pytest.MonkeyPatch,
    tmp_path: Path,
) -> None:
    new_url = "https://buy.stripe.com/new_mail_draft"
    path = write_original_fixture(monkeypatch, tmp_path, "# ORIGINAL\n")
    action = commerce.update_original_atomic(
        "01_apps/DAKE_Mail_Draft/ORIGINAL.md",
        new_url,
        expected_previous_link=None,
    )
    updated = path.read_text(encoding="utf-8")
    assert action == "updated"
    assert f"- stripe_payment_link: {new_url}" in updated
    assert "- payment_status: stripe_ready" in updated


def test_payment_link_compare_and_swap_stops_on_conflicting_metadata(
    monkeypatch: pytest.MonkeyPatch,
    tmp_path: Path,
) -> None:
    path = write_original_fixture(
        monkeypatch,
        tmp_path,
        """# ORIGINAL

- Stripe Payment Link: https://buy.stripe.com/old_mail_draft
- stripe_payment_link: https://buy.stripe.com/conflicting_mail_draft
- payment_status: stripe_ready
""",
    )
    before = path.read_text(encoding="utf-8")
    with pytest.raises(commerce.SafetyStop, match="conflicting Payment Link metadata"):
        commerce.update_original_atomic(
            "01_apps/DAKE_Mail_Draft/ORIGINAL.md",
            "https://buy.stripe.com/new_mail_draft",
            expected_previous_link="https://buy.stripe.com/old_mail_draft",
        )
    assert path.read_text(encoding="utf-8") == before


def test_store_generator_reads_replaced_legacy_payment_link(
    monkeypatch: pytest.MonkeyPatch,
    tmp_path: Path,
) -> None:
    old_url = "https://buy.stripe.com/old_mail_draft"
    new_url = "https://buy.stripe.com/new_mail_draft"
    write_original_fixture(
        monkeypatch,
        tmp_path,
        f"""# ORIGINAL

## 基本情報

- app_id: DAKE_Mail_Draft
- title: Dakeメール下書き
- status: available
- price: 300円

## Store表示用情報

- 商品名: Dakeメール下書き
- Stripe Payment Link: {old_url}
""",
    )
    commerce.update_original_atomic(
        "01_apps/DAKE_Mail_Draft/ORIGINAL.md",
        new_url,
        expected_previous_link=old_url,
    )

    generated_dir = tmp_path / "tools" / "generated"
    report_dir = tmp_path / "tools" / "reports"
    monkeypatch.setattr(store_generator, "ROOT", tmp_path)
    monkeypatch.setattr(store_generator, "GENERATED_DIR", generated_dir)
    monkeypatch.setattr(store_generator, "REPORT_DIR", report_dir)
    monkeypatch.setattr(store_generator, "OUTPUT_JSON", generated_dir / "store_products.generated.json")
    monkeypatch.setattr(store_generator, "OUTPUT_REPORT", report_dir / "store_report.md")
    monkeypatch.setattr(store_generator, "SHIMARISU_ORIGINAL", tmp_path / "missing-shimarisu-original.md")

    assert store_generator.main() == 0
    generated = json.loads(store_generator.OUTPUT_JSON.read_text(encoding="utf-8"))
    item = next(row for row in generated["items"] if row["id"] == "DAKE_Mail_Draft")
    assert item["stripe_payment_link"] == new_url
    assert item["payment_status"] == "stripe_ready"


def add_product(fake: FakeStripe, data: dict[str, Any], object_id: str = "prod_existing") -> dict[str, Any]:
    value = {**data["product_payload"], "id": object_id, "livemode": True}
    fake.products[object_id] = value
    return value


def add_price(fake: FakeStripe, data: dict[str, Any], product_id: str, object_id: str = "price_existing") -> dict[str, Any]:
    value = {
        **data["price_payload"],
        "product": product_id,
        "id": object_id,
        "active": True,
        "livemode": True,
        "type": "one_time",
        "recurring": None,
    }
    fake.prices[object_id] = value
    return value


def add_link(fake: FakeStripe, data: dict[str, Any], price_id: str, object_id: str = "plink_existing") -> dict[str, Any]:
    value = {
        "id": object_id,
        "url": f"https://buy.stripe.com/{object_id}",
        "active": True,
        "livemode": True,
        "metadata": dict(data["payment_link_payload"]["metadata"]),
        "payment_intent_data": dict(data["payment_link_payload"]["payment_intent_data"]),
    }
    for key in ("custom_text", "after_completion"):
        if key in data["payment_link_payload"]:
            value[key] = data["payment_link_payload"][key]
    fake.links[object_id] = value
    fake.link_lines[object_id] = [{"price": price_id, "quantity": 1}]
    return value


def run_live(monkeypatch: pytest.MonkeyPatch, tmp_path: Path, fake: FakeStripe, data: dict[str, Any] | None = None):
    data = data or payload()
    original = prepare_root(monkeypatch, tmp_path, data)
    result = commerce.execute_live(data, stripe_client=fake, secret_key="sk_live_fixture_1234567890")
    return result, original


def test_dry_run_reads_no_secret_and_calls_no_api(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    data = payload()
    fake = FakeStripe()
    prepare_root(monkeypatch, tmp_path, data)
    monkeypatch.setattr(commerce, "build_release_payload", lambda _: data)
    monkeypatch.setattr(commerce, "validate_live_secret_key", lambda: (_ for _ in ()).throw(AssertionError("secret read")))
    monkeypatch.setattr(commerce, "import_stripe_module", lambda: (_ for _ in ()).throw(AssertionError("API import")))
    _, plan = commerce.build_dry_run_plan(data["product_id"])
    assert plan["secret_read"] == "no"
    assert plan["live_api_called"] == "no"
    assert fake.api_calls == []


@pytest.mark.parametrize(("key", "error"), [
    ("sk_test_fixture_1234567890", "test mode"),
    ("rk_test_fixture_1234567890", "test mode"),
    ("pk_live_fixture_1234567890", "valid"),
    ("rk_live_", "valid"),
    ("rk_live_bad key", "valid"),
    ("", "not set"),
])
def test_invalid_live_key_is_rejected_before_api(monkeypatch: pytest.MonkeyPatch, tmp_path: Path, key: str, error: str) -> None:
    data = payload()
    fake = FakeStripe()
    prepare_root(monkeypatch, tmp_path, data)
    with pytest.raises(commerce.SafetyStop, match=error):
        commerce.execute_live(data, stripe_client=fake, secret_key=key)
    assert fake.api_calls == []


def test_restricted_key_from_environment_runs_catalog_only(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    data = payload()
    fake = FakeStripe()
    prepare_root(monkeypatch, tmp_path, data)
    key = "rk_live_" + "fixture_1234567890"
    monkeypatch.setenv("STRIPE_SECRET_KEY", key)
    with pytest.raises(commerce.SafetyStop, match="sk_live_"):
        commerce.validate_live_secret_key()
    result = commerce.execute_live(data, stripe_client=fake)
    assert fake.api_key == key
    assert result["commerce_status"] == "READY"
    assert {call.split(".")[0] for call in fake.api_calls} == {"Product", "Price", "PaymentLink"}
    rerun = commerce.execute_live(data, stripe_client=fake)
    assert rerun["actions"] == {"product": "reused", "price": "reused", "payment_link": "reused", "original": "unchanged"}


def test_product_none_creates_all_and_updates_only_on_success(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    fake = FakeStripe()
    result, original = run_live(monkeypatch, tmp_path, fake)
    assert result["actions"] == {"product": "created", "price": "created", "payment_link": "created", "original": "updated"}
    text = original.read_text(encoding="utf-8")
    assert "payment_status: stripe_ready" in text
    assert result["payment_link_url"] in text
    assert len(fake.idempotency_keys) == 3


def test_exact_product_reused_and_partial_product_state_continues(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    data = payload()
    fake = FakeStripe()
    add_product(fake, data)
    result, _ = run_live(monkeypatch, tmp_path, fake, data)
    assert result["actions"]["product"] == "reused"
    assert "Product.create" not in fake.api_calls
    assert result["actions"]["price"] == "created"


def test_multiple_products_stop(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    data = payload()
    fake = FakeStripe()
    add_product(fake, data, "prod_1")
    add_product(fake, data, "prod_2")
    original = prepare_root(monkeypatch, tmp_path, data)
    before = original.read_text(encoding="utf-8")
    with pytest.raises(commerce.SafetyStop, match="ambiguous Stripe Products"):
        commerce.execute_live(data, stripe_client=fake, secret_key="sk_live_fixture_1234567890")
    assert original.read_text(encoding="utf-8") == before


def test_exact_price_reused_and_product_price_partial_state_continues(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    data = payload()
    fake = FakeStripe()
    add_product(fake, data)
    add_price(fake, data, "prod_existing")
    result, _ = run_live(monkeypatch, tmp_path, fake, data)
    assert result["actions"]["price"] == "reused"
    assert "Price.create" not in fake.api_calls
    assert result["actions"]["payment_link"] == "created"


def test_nonmatching_price_is_not_mutated_and_new_price_is_created(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    data = payload()
    fake = FakeStripe()
    add_product(fake, data)
    wrong = add_price(fake, data, "prod_existing")
    wrong["unit_amount"] = 999
    result, _ = run_live(monkeypatch, tmp_path, fake, data)
    assert result["actions"]["price"] == "created"
    assert fake.prices["price_existing"]["unit_amount"] == 999


def test_exact_payment_link_reused(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    data = payload()
    fake = FakeStripe()
    add_product(fake, data)
    add_price(fake, data, "prod_existing")
    add_link(fake, data, "price_existing")
    result, _ = run_live(monkeypatch, tmp_path, fake, data)
    assert result["actions"]["payment_link"] == "reused"
    assert "PaymentLink.create" not in fake.api_calls


def test_mail_draft_private_delivery_reuses_product_and_price_and_replaces_old_link(
    monkeypatch: pytest.MonkeyPatch,
    tmp_path: Path,
) -> None:
    product_id = "DAKE_Mail_Draft"
    data = build_app_release(
        {
            "product_id": product_id,
            "product_type": "app",
            "source_original": f"01_apps/{product_id}/ORIGINAL.md",
            "original_text": """
- purchase_delivery_method: stripe_session_private_r2
- purchase_delivery_ready: yes
- delivery_object_key: desktop/DAKE_Mail_Draft/current.zip
""",
            "item": {
                "title": "Dakeメール下書き",
                "description": "メール下書きを作るDesktop DAKE。",
                "price": 300,
                "currency": "JPY",
                "payment_status": "stripe_ready",
                "stripe_payment_link": "https://buy.stripe.com/old_mail_draft",
            },
        }
    )
    assert "purchase_delivery_method" not in data["product_payload"]["metadata"]
    assert "delivery_policy" not in data["product_payload"]["metadata"]

    fake = FakeStripe()
    add_product(fake, data, "prod_mail_draft")
    add_price(fake, data, "prod_mail_draft", "price_mail_draft_300")
    old_link = {
        "id": "plink_old_mail_draft",
        "url": "https://buy.stripe.com/old_mail_draft",
        "active": True,
        "livemode": True,
        "metadata": {
            "dake_item_id": product_id,
            "dake_type": "app",
            "source_original": f"01_apps/{product_id}/ORIGINAL.md",
        },
        "payment_intent_data": {"metadata": {"dake_item_id": product_id}},
    }
    fake.links[old_link["id"]] = old_link
    fake.link_lines[old_link["id"]] = [{"price": "price_mail_draft_300", "quantity": 1}]

    expected_link = {
        **data["payment_link_payload"],
        "line_items": [{"price": "price_mail_draft_300", "quantity": 1}],
    }
    candidate, candidate_action = commerce.select_payment_link(
        [(old_link, fake.link_lines[old_link["id"]])],
        "price_mail_draft_300",
        expected_link,
    )
    assert candidate is None
    assert candidate_action == "created"

    result, _ = run_live(monkeypatch, tmp_path, fake, data)
    assert result["actions"]["product"] == "reused"
    assert result["actions"]["price"] == "reused"
    assert result["actions"]["payment_link"] == "created"
    assert "Product.create" not in fake.api_calls
    assert "Price.create" not in fake.api_calls
    assert fake.links[old_link["id"]] == old_link

    new_link = fake.links[result["payment_link_id"]]
    assert new_link["metadata"]["purchase_delivery_method"] == "stripe_session_private_r2"
    assert new_link["payment_intent_data"]["metadata"]["delivery_policy"] == "stripe_session_private_r2"
    assert new_link["after_completion"] == {
        "type": "redirect",
        "redirect": {"url": DESKTOP_DOWNLOAD_REDIRECT_URL},
    }

    before_rerun = len(fake.links)
    second = commerce.execute_live(data, stripe_client=fake, secret_key="sk_live_fixture_1234567890")
    assert second["actions"]["payment_link"] == "reused"
    assert len(fake.links) == before_rerun


def test_multiple_exact_payment_links_stop(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    data = payload()
    fake = FakeStripe()
    add_product(fake, data)
    add_price(fake, data, "prod_existing")
    add_link(fake, data, "price_existing", "plink_1")
    add_link(fake, data, "price_existing", "plink_2")
    original = prepare_root(monkeypatch, tmp_path, data)
    with pytest.raises(commerce.SafetyStop, match="ambiguous Stripe Payment Links"):
        commerce.execute_live(data, stripe_client=fake, secret_key="sk_live_fixture_1234567890")
    assert "stripe_ready" not in original.read_text(encoding="utf-8")


def test_readback_mismatch_does_not_update_original(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    data = payload()
    fake = FakeStripe()
    fake.bad_product_readback = True
    original = prepare_root(monkeypatch, tmp_path, data)
    before = original.read_text(encoding="utf-8")
    with pytest.raises(commerce.SafetyStop, match="read-back mismatch"):
        commerce.execute_live(data, stripe_client=fake, secret_key="sk_live_fixture_1234567890")
    assert original.read_text(encoding="utf-8") == before


def test_rerun_reuses_everything_without_duplicates(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    data = payload()
    fake = FakeStripe()
    result, original = run_live(monkeypatch, tmp_path, fake, data)
    counts = (len(fake.products), len(fake.prices), len(fake.links))
    second = commerce.execute_live(data, stripe_client=fake, secret_key="sk_live_fixture_1234567890")
    assert (len(fake.products), len(fake.prices), len(fake.links)) == counts
    assert second["actions"] == {"product": "reused", "price": "reused", "payment_link": "reused", "original": "unchanged"}
    assert result["payment_link_url"] in original.read_text(encoding="utf-8")


def test_no_checkout_or_production_review_is_needed_and_no_other_layer_runs(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    fake = FakeStripe()
    result, _ = run_live(monkeypatch, tmp_path, fake)
    assert result["commerce_status"] == "READY"
    artifact_names = {path.name for path in commerce.artifact_dir("example_app").iterdir()}
    assert artifact_names == {"commerce_state.json", "commerce_result.json"}
    assert not any(name in json.dumps(result) for name in ("SHIP", "BOOTH", "Cloudflare", "Buffer", "production_review", "checkout_review"))


@pytest.mark.parametrize("prefix", ["sk_live_", "rk_live_", "rk_test_"])
def test_secret_like_error_is_redacted_from_state(monkeypatch: pytest.MonkeyPatch, tmp_path: Path, prefix: str) -> None:
    data = payload()
    fake = FakeStripe()
    prepare_root(monkeypatch, tmp_path, data)
    secret = prefix + "fixture_1234567890abcdef"
    fake.Product.list = lambda **_: (_ for _ in ()).throw(RuntimeError(secret))  # type: ignore[method-assign]
    with pytest.raises(commerce.SafetyStop):
        commerce.execute_live(data, stripe_client=fake, secret_key="sk_live_fixture_1234567890")
    state_text = commerce.state_path(data["product_id"]).read_text(encoding="utf-8")
    assert secret not in state_text
    assert "redacted secret-like value" in state_text


def test_selectors_cover_create_reuse_and_ambiguity() -> None:
    data = payload()
    product, action = commerce.select_product([], data["product_id"], data["product_payload"])
    assert product is None and action == "created"
    exact_product = {**data["product_payload"], "id": "prod_x", "livemode": True}
    assert commerce.select_product([exact_product], data["product_id"], data["product_payload"])[1] == "reused"
    expected_price = {**data["price_payload"], "product": "prod_x"}
    price, action = commerce.select_price([], "prod_x", expected_price)
    assert price is None and action == "created"


def cli_plan() -> tuple[dict[str, Any], dict[str, Any]]:
    return payload(), {
        "title": "Example App",
        "amount": 300,
        "currency": "jpy",
        "ready": True,
        "errors": [],
    }


def test_apply_live_is_the_live_intent(monkeypatch: pytest.MonkeyPatch) -> None:
    called: list[str] = []
    monkeypatch.setattr(sys, "argv", ["release_product.py", "example_app", "--apply-live"])
    monkeypatch.setattr(release_product, "build_dry_run_plan", lambda _: cli_plan())
    monkeypatch.setattr(
        release_product,
        "execute_live",
        lambda _: called.append("live") or {
            "title": "Example App",
            "amount": 300,
            "currency": "jpy",
            "actions": {"product": "reused", "price": "reused", "payment_link": "reused", "original": "unchanged"},
        },
    )
    assert release_product.main() == 0
    assert called == ["live"]


def test_execute_live_legacy_flag_stops_before_plan_or_live(monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]) -> None:
    monkeypatch.setattr(sys, "argv", ["release_product.py", "example_app", "--execute-live"])
    monkeypatch.setattr(release_product, "build_dry_run_plan", lambda _: (_ for _ in ()).throw(AssertionError("plan started")))
    monkeypatch.setattr(release_product, "execute_live", lambda _: (_ for _ in ()).throw(AssertionError("live started")))
    assert release_product.main() == 1
    assert "--execute-live is legacy; use --apply-live" in capsys.readouterr().out


def test_cli_default_remains_dry_run(monkeypatch: pytest.MonkeyPatch) -> None:
    called: list[str] = []
    monkeypatch.setattr(sys, "argv", ["release_product.py", "example_app"])
    monkeypatch.setattr(release_product, "build_dry_run_plan", lambda _: cli_plan())
    monkeypatch.setattr(release_product, "execute_live", lambda _: called.append("live"))
    assert release_product.main() == 0
    assert called == []


CONFLICTING_LINKS = (
    "- stripe_payment_link: https://example.test/first\n"
    "- Stripe Payment Link: https://example.test/second\n"
)


@pytest.fixture
def release_catalog(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> Path:
    monkeypatch.setattr(cli_release_core, "ROOT", tmp_path)
    monkeypatch.setattr(cli_release_core, "STORE_PRODUCTS_JSON", tmp_path / "store_products.generated.json")
    monkeypatch.setattr(cli_release_core, "SHIMARISU_V2_ORIGINAL", tmp_path / "SHIMARISU" / "ORIGINAL_v2.md")
    monkeypatch.setattr(cli_release_core, "ROLLOUT_REVIEW_CSV", tmp_path / "rollout.csv")
    monkeypatch.setattr(cli_commerce, "ARTIFACT_ROOT", tmp_path / "release_artifacts")
    return tmp_path


def write_catalog_app(root: Path, folder: str, item_id: str, *, extra: str = "") -> Path:
    path = root / "01_apps" / folder / "ORIGINAL.md"
    path.parent.mkdir(parents=True)
    path.write_text(
        f"# ORIGINAL\n\n- app_id: `{item_id}`\n- title: Example App\n- price: 500\n{extra}",
        encoding="utf-8",
    )
    return path


@pytest.mark.parametrize("product_id", ["target", "generated_alias"])
def test_single_product_ignores_other_original_payment_conflict(
    release_catalog: Path, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str], product_id: str,
) -> None:
    target = write_catalog_app(release_catalog, "Target", "target")
    write_catalog_app(release_catalog, "Other", "other", extra=CONFLICTING_LINKS)
    source_original = target.relative_to(release_catalog).as_posix()
    cli_release_core.STORE_PRODUCTS_JSON.write_text(
        json.dumps({"items": [{"id": "generated_alias", "source_original": source_original}]}), encoding="utf-8",
    )
    monkeypatch.setattr(sys, "argv", ["release_product.py", product_id])

    assert release_product.main() == 0
    assert "COMMERCE: PLAN READY" in capsys.readouterr().out
    plan = json.loads(cli_commerce.plan_path(product_id).read_text(encoding="utf-8"))
    assert (plan["product_id"], plan["source_original"]) == (product_id, source_original)


def test_single_product_stops_on_its_own_payment_conflict(
    release_catalog: Path, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str],
) -> None:
    write_catalog_app(release_catalog, "Target", "target", extra=CONFLICTING_LINKS)
    monkeypatch.setattr(sys, "argv", ["release_product.py", "target"])

    assert release_product.main() == 1
    output = capsys.readouterr().out
    assert "conflicting Payment Link metadata" in output
    assert "example.test" not in output
    assert not cli_commerce.plan_path("target").exists()


@pytest.mark.parametrize("product_id", ["target", "SHIMARISU_v2"])
def test_single_product_checks_duplicate_ids_before_payment_fields(
    release_catalog: Path, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str], product_id: str,
) -> None:
    write_catalog_app(release_catalog, "Target", "target")
    write_catalog_app(release_catalog, "Other", "shared", extra=CONFLICTING_LINKS)
    write_catalog_app(release_catalog, "Duplicate", "shared")
    if product_id == "SHIMARISU_v2":
        shim = cli_release_core.SHIMARISU_V2_ORIGINAL
        shim.parent.mkdir()
        shim.write_text("# ORIGINAL\n\n- title: Shimarisu\n- price: 500\n", encoding="utf-8")
    monkeypatch.setattr(sys, "argv", ["release_product.py", product_id])

    assert release_product.main() == 1
    output = capsys.readouterr().out
    assert "duplicate product id in ORIGINAL.md files: shared" in output
    assert "01_apps/Other/ORIGINAL.md" in output
    assert "01_apps/Duplicate/ORIGINAL.md" in output
    assert "conflicting Payment Link metadata" not in output
    assert not cli_commerce.plan_path(product_id).exists()


def test_full_original_discovery_still_rejects_payment_conflicts(release_catalog: Path) -> None:
    write_catalog_app(release_catalog, "Target", "target")
    write_catalog_app(release_catalog, "Other", "other", extra=CONFLICTING_LINKS)

    with pytest.raises(cli_release_core.SafetyStop, match=r"01_apps/Other/ORIGINAL\.md: .*conflicting Payment Link metadata"):
        cli_release_core.discover_original_items()


def test_discover_originals_ignores_nested_build_copies_but_keeps_duplicate_check(release_catalog: Path) -> None:
    write_catalog_app(release_catalog, "AppA", "app_a")
    nested = release_catalog / "01_apps" / "AppA" / "build" / "ship-series" / "01_apps" / "AppA" / "ORIGINAL.md"
    nested.parent.mkdir(parents=True)
    nested.write_text("# ORIGINAL\n\n- app_id: `app_a`\n- title: Nested Copy\n- price: 500\n", encoding="utf-8")

    sources = cli_release_core.discover_original_sources()
    assert list(sources.keys()) == ["app_a"]
    assert sources["app_a"].label == "01_apps/AppA/ORIGINAL.md"

    write_catalog_app(release_catalog, "AppA_Copy", "app_a")
    with pytest.raises(cli_release_core.SafetyStop, match="duplicate product id in ORIGINAL.md files: app_a"):
        cli_release_core.discover_original_sources()


@pytest.mark.parametrize(
    ("product_id", "expected_price"),
    [
        ("dake_mansion_schedule", 1980),
        ("dake_mail_attachmentextract", 1980),
        ("dake_folder_overviewrename", 980),
    ],
)
def test_repriced_target_apps_have_verified_r2_delivery_contract(product_id: str, expected_price: int) -> None:
    result = cli_release_core.build_release_payload(product_id)
    assert result["errors"] == []
    assert result["ready_for_live_execution"] == "yes"
    assert result["price"] == expected_price
    assert result["purchase_delivery_method"] == "stripe_session_private_r2"
    assert result["purchase_delivery_ready"] == "yes"
    assert result["delivery_object_key"] == f"desktop/{product_id}/current.zip"
    link = result["payment_link_payload"]
    assert link["after_completion"] == {
        "type": "redirect",
        "redirect": {"url": DESKTOP_DOWNLOAD_REDIRECT_URL},
    }
    assert link["metadata"]["dake_item_id"] == product_id
    assert link["metadata"]["purchase_delivery_method"] == "stripe_session_private_r2"
    assert "delivery_object_key" not in json.dumps(link)


@pytest.mark.parametrize(
    "product_id",
    ["dake_mansion_schedule", "dake_mail_attachmentextract", "dake_folder_overviewrename"],
)
def test_required_r2_delivery_targets_stop_when_delivery_fields_missing(product_id: str) -> None:
    result = build_app_release(
        {
            "product_id": product_id,
            "product_type": "app",
            "source_original": f"01_apps/{product_id}/ORIGINAL.md",
            "original_text": f"# ORIGINAL\n\n- app_id: {product_id}\n- price: 1980円\n",
            "item": {
                "title": product_id,
                "description": "Fixture without delivery metadata.",
                "price": 1980,
                "currency": "JPY",
                "payment_status": "stripe_ready",
                "stripe_payment_link": "https://buy.stripe.com/existing",
            },
        }
    )
    assert result["ready_for_live_execution"] == "no"
    assert result["purchase_delivery_ready"] == "no"
    assert result["errors"]
    assert cli_release_core.validate_dry_run_payload(result)


@pytest.mark.parametrize(
    ("product_id", "amount"),
    [
        ("dake_mansion_schedule", 1980),
        ("dake_mail_attachmentextract", 1980),
        ("dake_folder_overviewrename", 980),
    ],
)
def test_required_targets_never_create_product_when_missing(
    monkeypatch: pytest.MonkeyPatch,
    tmp_path: Path,
    product_id: str,
    amount: int,
) -> None:
    data = build_app_release(
        {
            "product_id": product_id,
            "product_type": "app",
            "source_original": f"01_apps/{product_id}/ORIGINAL.md",
            "original_text": (
                f"- app_id: {product_id}\n"
                f"- price: {amount}円\n"
                "- purchase_delivery_method: stripe_session_private_r2\n"
                "- purchase_delivery_ready: yes\n"
                f"- delivery_object_key: desktop/{product_id}/current.zip\n"
            ),
            "item": {
                "title": product_id,
                "description": "Existing product only target.",
                "price": amount,
                "currency": "JPY",
                "payment_status": "stripe_ready",
                "stripe_payment_link": "https://buy.stripe.com/existing",
            },
        }
    )
    fake = FakeStripe()
    prepare_root(monkeypatch, tmp_path, data)
    with pytest.raises(commerce.SafetyStop, match="Product.create is blocked"):
        commerce.execute_live(data, stripe_client=fake, secret_key="rk_live_fixture_1234567890")
    assert "Product.create" not in fake.api_calls


def test_repricing_changes_payment_link_idempotency_key_while_retry_reuses_it(
    monkeypatch: pytest.MonkeyPatch,
    tmp_path: Path,
) -> None:
    def make_app_plan(amount: int) -> dict[str, Any]:
        return build_app_release(
            {
                "product_id": "dake_mail_attachmentextract",
                "product_type": "app",
                "source_original": "01_apps/DAKE_Mail_AttachmentExtract/ORIGINAL.md",
                "original_text": (
                    "- purchase_delivery_method: stripe_session_private_r2\n"
                    "- purchase_delivery_ready: yes\n"
                    "- delivery_object_key: desktop/dake_mail_attachmentextract/current.zip\n"
                ),
                "item": {
                    "title": "Dakeメール添付抽出",
                    "description": "添付抽出",
                    "price": amount,
                    "currency": "JPY",
                    "payment_status": "stripe_ready",
                    "stripe_payment_link": "https://buy.stripe.com/old_link",
                },
            }
        )

    plan_500 = make_app_plan(500)
    plan_1980_a = make_app_plan(1980)
    plan_1980_b = make_app_plan(1980)
    assert plan_500["price_idempotency_key"] != plan_1980_a["price_idempotency_key"]
    assert plan_500["payment_link_idempotency_key"] != plan_1980_a["payment_link_idempotency_key"]
    assert plan_1980_a["price_idempotency_key"] == plan_1980_b["price_idempotency_key"]
    assert plan_1980_a["payment_link_idempotency_key"] == plan_1980_b["payment_link_idempotency_key"]

    fake = FakeStripe()
    add_product(fake, plan_500, "prod_mail_attachmentextract")
    prepare_root(monkeypatch, tmp_path, plan_500)
    res_500 = commerce.execute_live(plan_500, stripe_client=fake, secret_key="sk_live_fixture_1234567890")
    link_key_500 = fake.idempotency_keys[-1]

    plan_1980_a["stripe_payment_link_before"] = res_500["payment_link_url"]
    res_1980 = commerce.execute_live(plan_1980_a, stripe_client=fake, secret_key="sk_live_fixture_1234567890")
    link_key_1980 = fake.idempotency_keys[-1]
    assert res_500["product_id_on_stripe"] == res_1980["product_id_on_stripe"]
    assert res_500["price_id"] != res_1980["price_id"]
    assert res_500["payment_link_id"] != res_1980["payment_link_id"]
    assert link_key_500 != link_key_1980

    # Retrying identical payload + price_id reuses the exact same Payment Link idempotency key.
    expected_link = {
        **plan_1980_a["payment_link_payload"],
        "line_items": [{"price": res_1980["price_id"], "quantity": 1}],
    }
    retry_key = cli_release_core.idempotency_key(
        "link",
        "dake_mail_attachmentextract",
        cli_release_core.sha256_payload(expected_link),
    )
    assert link_key_1980 == retry_key


def test_store_generated_uses_canonical_git_tracked_casing() -> None:
    data = json.loads((ROOT / "tools" / "generated" / "store_products.generated.json").read_text(encoding="utf-8"))
    by_id = {item["id"]: item for item in data["items"]}
    assert by_id["dake_screenshot_print"]["source_original"] == "01_apps/Dake_Screenshot_Print/ORIGINAL.md"
    assert by_id["dake_work_calendar"]["source_original"] == "01_apps/Dake_Work_Calendar/ORIGINAL.md"
    assert len(data["items"]) == 50
