from __future__ import annotations

from datetime import datetime

from flask_sqlalchemy import SQLAlchemy
from sqlalchemy import inspect, text


db = SQLAlchemy()


class TimestampMixin:
    created_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)
    updated_at = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow, nullable=False)


class SalesOrder(TimestampMixin, db.Model):
    __tablename__ = "sales_orders"

    id = db.Column(db.Integer, primary_key=True)
    cin7_order_id = db.Column(db.String(128), unique=True, nullable=False, index=True)
    cin7_reference = db.Column(db.String(255), index=True)
    shopify_external_id = db.Column(db.String(255), index=True)
    customer_name = db.Column(db.String(255))
    customer_email = db.Column(db.String(255), index=True)
    customer_phone = db.Column(db.String(255), index=True)
    delivery_address = db.Column(db.Text)
    is_archived = db.Column(db.Boolean, default=False, nullable=False, index=True)
    archived_reason = db.Column(db.Text)
    archived_at = db.Column(db.DateTime)
    stage = db.Column(db.String(120), index=True)
    status = db.Column(db.String(120), index=True)
    is_approved = db.Column(db.Boolean, default=False, nullable=False)
    raw_json = db.Column(db.Text, nullable=False)

    lines = db.relationship("SalesOrderLine", back_populates="sales_order", cascade="all, delete-orphan")


class SalesOrderLine(TimestampMixin, db.Model):
    __tablename__ = "sales_order_lines"

    id = db.Column(db.Integer, primary_key=True)
    sales_order_id = db.Column(db.Integer, db.ForeignKey("sales_orders.id"), nullable=False, index=True)
    cin7_line_id = db.Column(db.String(128), index=True)
    cin7_transaction_id = db.Column(db.String(128), index=True)
    product_code = db.Column(db.String(255), index=True)
    product_name = db.Column(db.String(255))
    barcode = db.Column(db.String(255), index=True)
    quantity = db.Column(db.Float, default=0, nullable=False)
    original_line_json = db.Column(db.Text, nullable=False)
    matched_supplier_id = db.Column(db.Integer, db.ForeignKey("suppliers.id"), index=True)
    matched_supplier_feed_item_id = db.Column(db.Integer, db.ForeignKey("supplier_feed_items.id"), index=True)
    matched_supplier_sku = db.Column(db.String(255), index=True)
    matched_supplier_price = db.Column(db.Float)
    match_status = db.Column(db.String(120), default="Unmatched", nullable=False, index=True)
    match_reason = db.Column(db.Text)
    selected_by = db.Column(db.String(120), index=True)
    matched_at = db.Column(db.DateTime)

    sales_order = db.relationship("SalesOrder", back_populates="lines")
    matched_supplier = db.relationship("Supplier", foreign_keys=[matched_supplier_id])
    matched_supplier_feed_item = db.relationship("SupplierFeedItem", foreign_keys=[matched_supplier_feed_item_id])


class Supplier(TimestampMixin, db.Model):
    __tablename__ = "suppliers"

    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(255), unique=True, nullable=False)
    code = db.Column(db.String(120), unique=True)
    is_active = db.Column(db.Boolean, default=True, nullable=False)

    feed_items = db.relationship("SupplierFeedItem", back_populates="supplier")
    automation_config = db.relationship("SupplierAutomationConfig", back_populates="supplier", uselist=False)


class SupplierFeedItem(TimestampMixin, db.Model):
    __tablename__ = "supplier_feed_items"

    id = db.Column(db.Integer, primary_key=True)
    supplier_id = db.Column(db.Integer, db.ForeignKey("suppliers.id"), nullable=False, index=True)
    supplier_sku = db.Column(db.String(255), index=True)
    barcode = db.Column(db.String(255), index=True)
    product_name = db.Column(db.String(255))
    price = db.Column(db.Float)
    stock_quantity = db.Column(db.Float)
    stock_status = db.Column(db.String(255), index=True)
    product_url = db.Column(db.Text)
    raw_json = db.Column(db.Text)

    supplier = db.relationship("Supplier", back_populates="feed_items")


class ManualMapping(TimestampMixin, db.Model):
    __tablename__ = "manual_mappings"

    id = db.Column(db.Integer, primary_key=True)
    barcode = db.Column(db.String(255), index=True)
    product_code = db.Column(db.String(255), index=True)
    supplier_id = db.Column(db.Integer, db.ForeignKey("suppliers.id"), index=True)
    supplier_feed_item_id = db.Column(db.Integer, db.ForeignKey("supplier_feed_items.id"), index=True)
    supplier_sku = db.Column(db.String(255), index=True)
    product_url = db.Column(db.Text)
    notes = db.Column(db.Text)

    supplier = db.relationship("Supplier")
    supplier_feed_item = db.relationship("SupplierFeedItem")


class ActionLog(TimestampMixin, db.Model):
    __tablename__ = "action_logs"

    id = db.Column(db.Integer, primary_key=True)
    action_name = db.Column(db.String(255), nullable=False, index=True)
    level = db.Column(db.String(50), nullable=False, index=True)
    message = db.Column(db.Text, nullable=False)
    details_json = db.Column(db.Text)


class SupplierOrderGroup(TimestampMixin, db.Model):
    __tablename__ = "supplier_order_groups"

    id = db.Column(db.Integer, primary_key=True)
    sales_order_id = db.Column(db.Integer, db.ForeignKey("sales_orders.id"), nullable=False, index=True)
    supplier_id = db.Column(db.Integer, db.ForeignKey("suppliers.id"), nullable=False, index=True)
    status = db.Column(db.String(120), default="Draft", nullable=False, index=True)
    supplier_order_reference = db.Column(db.String(255), index=True)
    ordered_at = db.Column(db.DateTime)
    notes = db.Column(db.Text)

    sales_order = db.relationship("SalesOrder")
    supplier = db.relationship("Supplier")
    lines = db.relationship("SupplierOrderGroupLine", back_populates="group", cascade="all, delete-orphan")


class SupplierOrderGroupLine(TimestampMixin, db.Model):
    __tablename__ = "supplier_order_group_lines"

    id = db.Column(db.Integer, primary_key=True)
    supplier_order_group_id = db.Column(db.Integer, db.ForeignKey("supplier_order_groups.id"), nullable=False, index=True)
    sales_order_line_id = db.Column(db.Integer, db.ForeignKey("sales_order_lines.id"), nullable=False, index=True)
    quantity = db.Column(db.Float, default=0, nullable=False)
    supplier_sku = db.Column(db.String(255), index=True)
    barcode = db.Column(db.String(255), index=True)
    product_name = db.Column(db.String(255))
    product_url = db.Column(db.Text)

    group = db.relationship("SupplierOrderGroup", back_populates="lines")
    sales_order_line = db.relationship("SalesOrderLine")


class SupplierAutomationConfig(TimestampMixin, db.Model):
    __tablename__ = "supplier_automation_configs"

    id = db.Column(db.Integer, primary_key=True)
    supplier_id = db.Column(db.Integer, db.ForeignKey("suppliers.id"), nullable=False, unique=True, index=True)
    login_url = db.Column(db.Text)
    search_url = db.Column(db.Text)
    search_box_selector = db.Column(db.Text)
    search_submit_selector = db.Column(db.Text)
    product_result_selector = db.Column(db.Text)
    quantity_input_selector = db.Column(db.Text)
    add_to_cart_selector = db.Column(db.Text)
    cart_url = db.Column(db.Text)
    proceed_to_checkout_selector = db.Column(db.Text)
    ship_to_different_address_selector = db.Column(db.Text)
    billing_continue_selector = db.Column(db.Text)
    shipping_address_select_selector = db.Column(db.Text)
    customer_name_selector = db.Column(db.Text)
    shipping_firstname_selector = db.Column(db.Text)
    shipping_lastname_selector = db.Column(db.Text)
    address_line1_selector = db.Column(db.Text)
    address_line2_selector = db.Column(db.Text)
    suburb_city_selector = db.Column(db.Text)
    state_selector = db.Column(db.Text)
    postcode_selector = db.Column(db.Text)
    phone_selector = db.Column(db.Text)
    email_selector = db.Column(db.Text)
    notes = db.Column(db.Text)

    supplier = db.relationship("Supplier", back_populates="automation_config")


def ensure_supplier_orders_schema() -> None:
    inspector = inspect(db.engine)
    _ensure_columns(
        "sales_orders",
        {
            "customer_email": "VARCHAR(255)",
            "customer_phone": "VARCHAR(255)",
            "is_archived": "BOOLEAN DEFAULT 0",
            "archived_reason": "TEXT",
            "archived_at": "DATETIME",
        },
        inspector,
    )
    _ensure_columns(
        "sales_order_lines",
        {
            "cin7_transaction_id": "VARCHAR(128)",
            "matched_supplier_id": "INTEGER",
            "matched_supplier_feed_item_id": "INTEGER",
            "matched_supplier_sku": "VARCHAR(255)",
            "matched_supplier_price": "FLOAT",
            "match_reason": "TEXT",
            "selected_by": "VARCHAR(120)",
            "matched_at": "DATETIME",
        },
        inspector,
    )
    _ensure_columns(
        "supplier_automation_configs",
        {
            "proceed_to_checkout_selector": "TEXT",
            "ship_to_different_address_selector": "TEXT",
            "billing_continue_selector": "TEXT",
            "shipping_address_select_selector": "TEXT",
            "shipping_firstname_selector": "TEXT",
            "shipping_lastname_selector": "TEXT",
        },
        inspector,
    )
    _ensure_columns(
        "supplier_feed_items",
        {
            "price": "FLOAT",
            "stock_quantity": "FLOAT",
            "stock_status": "VARCHAR(255)",
            "product_url": "TEXT",
        },
        inspector,
    )
    _ensure_columns(
        "manual_mappings",
        {
            "supplier_feed_item_id": "INTEGER",
            "supplier_sku": "VARCHAR(255)",
            "product_url": "TEXT",
        },
        inspector,
    )
    with db.engine.begin() as connection:
        connection.execute(
            text(
                "CREATE INDEX IF NOT EXISTS ix_sales_order_lines_match_status "
                "ON sales_order_lines (match_status)"
            )
        )
        connection.execute(
            text(
                "UPDATE sales_order_lines SET match_status = 'Unmatched' "
                "WHERE match_status IS NULL OR lower(match_status) = 'unmatched'"
            )
        )


def _ensure_columns(table_name: str, columns: dict[str, str], inspector) -> None:
    existing = {column["name"] for column in inspector.get_columns(table_name)}
    missing = {name: sql_type for name, sql_type in columns.items() if name not in existing}
    if not missing:
        return

    with db.engine.begin() as connection:
        for column_name, sql_type in missing.items():
            connection.execute(text(f"ALTER TABLE {table_name} ADD COLUMN {column_name} {sql_type}"))
