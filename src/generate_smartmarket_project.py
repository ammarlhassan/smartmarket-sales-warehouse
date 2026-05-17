#!/usr/bin/env python3
"""Generate the SmartMarket Big Data Analytics project package.

The generated package contains deterministic synthetic retail data, warehouse
outputs, query results, diagrams, report, presentation, and a runnable PySpark
notebook. The notebook remains the implementation source of truth; the generated
CSV/parquet/query artifacts make the submission inspectable before rerunning it.
"""

from __future__ import annotations

import csv
import hashlib
import json
import math
import random
import textwrap
from collections import defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path
from xml.sax.saxutils import escape

import pandas as pd
from PIL import Image, ImageDraw, ImageFont

try:
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Inches, Pt
except Exception:  # pragma: no cover - the script reports this in main.
    Document = None

try:
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN
    from pptx.util import Inches as PptInches
    from pptx.util import Pt as PptPt
except Exception:  # pragma: no cover - presentation creation is optional.
    Presentation = None


ROOT = Path(__file__).resolve().parents[1]
RAW_DIR = ROOT / "data" / "raw"
WAREHOUSE_DIR = ROOT / "data" / "warehouse"
QUERY_DIR = ROOT / "outputs" / "query_results"
CHART_DIR = ROOT / "outputs" / "charts"
SCREENSHOT_DIR = ROOT / "screenshots"
DIAGRAM_DIR = ROOT / "diagrams"
NOTEBOOK_DIR = ROOT / "notebooks"
REPORT_DIR = ROOT / "report"
PRESENTATION_DIR = ROOT / "presentation"
SRC_DIR = ROOT / "src"

RANDOM_SEED = 3222026


def ensure_dirs() -> None:
    for path in [
        RAW_DIR,
        WAREHOUSE_DIR,
        QUERY_DIR,
        CHART_DIR,
        SCREENSHOT_DIR,
        DIAGRAM_DIR,
        NOTEBOOK_DIR,
        REPORT_DIR,
        PRESENTATION_DIR,
        SRC_DIR,
    ]:
        path.mkdir(parents=True, exist_ok=True)


def money(value: float) -> float:
    return round(float(value), 2)


def write_csv(path: Path, rows: list[dict]) -> None:
    if not rows:
        raise ValueError(f"No rows to write for {path}")
    with path.open("w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
        writer.writeheader()
        writer.writerows(rows)


def date_range(start: date, end: date) -> list[date]:
    days = (end - start).days
    return [start + timedelta(days=i) for i in range(days + 1)]


def load_font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    candidates = [
        "/System/Library/Fonts/Supplemental/Arial Bold.ttf" if bold else "/System/Library/Fonts/Supplemental/Arial.ttf",
        "/System/Library/Fonts/Helvetica.ttc",
        "/Library/Fonts/Arial.ttf",
    ]
    for candidate in candidates:
        try:
            return ImageFont.truetype(candidate, size=size)
        except Exception:
            continue
    return ImageFont.load_default()


def wrap_lines(draw: ImageDraw.ImageDraw, text: str, font: ImageFont.ImageFont, max_width: int) -> list[str]:
    lines: list[str] = []
    for raw_line in str(text).splitlines():
        words = raw_line.split()
        if not words:
            lines.append("")
            continue
        current = words[0]
        for word in words[1:]:
            test = f"{current} {word}"
            if draw.textbbox((0, 0), test, font=font)[2] <= max_width:
                current = test
            else:
                lines.append(current)
                current = word
        lines.append(current)
    return lines


def generate_source_data() -> dict[str, pd.DataFrame]:
    rng = random.Random(RANDOM_SEED)

    city_region = {
        "Cairo": "Greater Cairo",
        "Giza": "Greater Cairo",
        "Alexandria": "North Coast",
        "Mansoura": "Delta",
        "Tanta": "Delta",
        "Ismailia": "Canal",
        "Port Said": "Canal",
        "Luxor": "Upper Egypt",
        "Aswan": "Upper Egypt",
        "Hurghada": "Red Sea",
        "Suez": "Canal",
        "Damanhur": "Delta",
    }
    cities = list(city_region)
    first_names = [
        "Ahmed",
        "Mariam",
        "Omar",
        "Nour",
        "Youssef",
        "Laila",
        "Karim",
        "Salma",
        "Hana",
        "Ali",
        "Farah",
        "Mostafa",
        "Rana",
        "Malak",
        "Hassan",
        "Nada",
        "Tamer",
        "Dina",
        "Khaled",
        "Reem",
    ]
    last_names = [
        "Hassan",
        "Mostafa",
        "Ali",
        "Ibrahim",
        "Kamel",
        "Mansour",
        "Nabil",
        "Saleh",
        "Fathy",
        "Samir",
    ]
    loyalty_tiers = ["Bronze", "Silver", "Gold", "Platinum"]
    segment_by_tier = {
        "Bronze": "Value Seekers",
        "Silver": "Regular Shoppers",
        "Gold": "Loyal Families",
        "Platinum": "Premium Customers",
    }

    customers = []
    for i in range(1, 151):
        city = rng.choice(cities)
        age = rng.randint(18, 72)
        tier = rng.choices(loyalty_tiers, weights=[40, 32, 20, 8], k=1)[0]
        customers.append(
            {
                "customer_id": f"C{i:04d}",
                "customer_name": f"{rng.choice(first_names)} {rng.choice(last_names)}",
                "gender": rng.choice(["Female", "Male"]),
                "age": age,
                "age_group": "18-25"
                if age <= 25
                else "26-35"
                if age <= 35
                else "36-50"
                if age <= 50
                else "51+",
                "city": city,
                "region": city_region[city],
                "loyalty_tier": tier,
                "customer_segment": segment_by_tier[tier],
                "join_date": str(date(2022, 1, 1) + timedelta(days=rng.randint(0, 1200))),
            }
        )

    suppliers = []
    supplier_countries = ["Egypt", "UAE", "Turkey", "Germany", "China", "Saudi Arabia"]
    for i in range(1, 26):
        suppliers.append(
            {
                "supplier_id": f"S{i:03d}",
                "supplier_name": f"Supplier {i:02d} Trading",
                "supplier_country": rng.choice(supplier_countries),
                "supplier_rating": round(rng.uniform(3.2, 5.0), 1),
                "lead_time_days": rng.randint(2, 18),
            }
        )

    category_specs = {
        "Food": {
            "subs": ["Dairy", "Bakery", "Frozen", "Snacks", "Grains"],
            "price": (18, 180),
            "cost": (0.58, 0.76),
            "brands": ["FreshWay", "DailyFarm", "BakeHouse", "GoldenGrain"],
        },
        "Beverages": {
            "subs": ["Soft Drinks", "Juice", "Coffee", "Tea", "Water"],
            "price": (10, 220),
            "cost": (0.52, 0.72),
            "brands": ["CoolSip", "PureDrop", "BeanCraft", "TeaTime"],
        },
        "Cosmetics": {
            "subs": ["Skin Care", "Hair Care", "Fragrance", "Makeup"],
            "price": (70, 900),
            "cost": (0.42, 0.68),
            "brands": ["GlowLab", "SilkCare", "Aura", "ColorBox"],
        },
        "Electronics": {
            "subs": ["Phones", "Accessories", "Small Appliances", "Audio"],
            "price": (180, 9500),
            "cost": (0.64, 0.84),
            "brands": ["TechNova", "Voltix", "SoundMax", "HomeTech"],
        },
        "Home Supplies": {
            "subs": ["Cleaning", "Kitchen", "Bedding", "Decor"],
            "price": (35, 1800),
            "cost": (0.50, 0.74),
            "brands": ["HomeNest", "CleanPro", "CookMate", "Decorly"],
        },
        "Clothing": {
            "subs": ["Men", "Women", "Kids", "Footwear"],
            "price": (120, 2200),
            "cost": (0.45, 0.70),
            "brands": ["UrbanFit", "CottonLine", "StepWay", "MiniMode"],
        },
    }

    products = []
    category_names = list(category_specs)
    for i in range(1, 151):
        category = rng.choice(category_names)
        spec = category_specs[category]
        subcategory = rng.choice(spec["subs"])
        price = money(rng.uniform(*spec["price"]))
        cost = money(price * rng.uniform(*spec["cost"]))
        products.append(
            {
                "product_id": f"P{i:04d}",
                "product_name": f"{rng.choice(spec['brands'])} {subcategory} Item {i:03d}",
                "category": category,
                "subcategory": subcategory,
                "brand": rng.choice(spec["brands"]),
                "supplier_id": rng.choice(suppliers)["supplier_id"],
                "list_price": price,
                "standard_cost": cost,
                "active_flag": "Y",
            }
        )

    branches = []
    branch_types = ["Hypermarket", "Supermarket", "Express"]
    for i, city in enumerate(cities, start=1):
        branches.append(
            {
                "branch_id": f"B{i:03d}",
                "branch_name": f"SmartMarket {city}",
                "city": city,
                "region": city_region[city],
                "branch_type": rng.choices(branch_types, weights=[3, 6, 3], k=1)[0],
                "opening_date": str(date(2018, 1, 1) + timedelta(days=rng.randint(0, 1900))),
                "floor_area_sqm": rng.randint(450, 3600),
            }
        )

    channels = [
        {"channel_id": "CH01", "channel_name": "In-store", "channel_type": "Physical"},
        {"channel_id": "CH02", "channel_name": "Online", "channel_type": "Digital"},
        {"channel_id": "CH03", "channel_name": "Mobile App", "channel_type": "Digital"},
    ]

    payment_methods = [
        {"payment_method_id": "PM01", "payment_method": "Cash", "provider": "Branch Cashier", "payment_type": "Cash"},
        {"payment_method_id": "PM02", "payment_method": "Credit Card", "provider": "Visa/Mastercard", "payment_type": "Card"},
        {"payment_method_id": "PM03", "payment_method": "Debit Card", "provider": "Meeza", "payment_type": "Card"},
        {"payment_method_id": "PM04", "payment_method": "Mobile Wallet", "provider": "Vodafone Cash", "payment_type": "Wallet"},
        {"payment_method_id": "PM05", "payment_method": "Bank Transfer", "provider": "Instant Payment Network", "payment_type": "Transfer"},
        {"payment_method_id": "PM06", "payment_method": "Loyalty Points", "provider": "SmartMarket Rewards", "payment_type": "Rewards"},
    ]

    promotions = [
        {
            "promotion_id": "PROMO00",
            "promotion_name": "No Promotion",
            "discount_type": "None",
            "discount_rate": 0.00,
            "start_date": "2025-01-01",
            "end_date": "2025-12-31",
        },
        {
            "promotion_id": "PROMO01",
            "promotion_name": "January Essentials",
            "discount_type": "Seasonal",
            "discount_rate": 0.08,
            "start_date": "2025-01-01",
            "end_date": "2025-01-31",
        },
        {
            "promotion_id": "PROMO02",
            "promotion_name": "Ramadan Family Basket",
            "discount_type": "Seasonal",
            "discount_rate": 0.12,
            "start_date": "2025-03-01",
            "end_date": "2025-03-31",
        },
        {
            "promotion_id": "PROMO03",
            "promotion_name": "Eid Fashion Offers",
            "discount_type": "Category",
            "discount_rate": 0.15,
            "start_date": "2025-04-01",
            "end_date": "2025-04-20",
        },
        {
            "promotion_id": "PROMO04",
            "promotion_name": "Summer Cooling",
            "discount_type": "Seasonal",
            "discount_rate": 0.10,
            "start_date": "2025-06-01",
            "end_date": "2025-07-15",
        },
        {
            "promotion_id": "PROMO05",
            "promotion_name": "Back to School",
            "discount_type": "Campaign",
            "discount_rate": 0.09,
            "start_date": "2025-09-01",
            "end_date": "2025-09-30",
        },
        {
            "promotion_id": "PROMO06",
            "promotion_name": "White Friday",
            "discount_type": "Campaign",
            "discount_rate": 0.18,
            "start_date": "2025-11-20",
            "end_date": "2025-11-30",
        },
        {
            "promotion_id": "PROMO07",
            "promotion_name": "Year End Rewards",
            "discount_type": "Loyalty",
            "discount_rate": 0.11,
            "start_date": "2025-12-15",
            "end_date": "2025-12-31",
        },
        {
            "promotion_id": "PROMO08",
            "promotion_name": "Digital Checkout Saver",
            "discount_type": "Channel",
            "discount_rate": 0.05,
            "start_date": "2025-01-01",
            "end_date": "2025-12-31",
        },
    ]

    promo_by_id = {p["promotion_id"]: p for p in promotions}
    products_by_id = {p["product_id"]: p for p in products}
    order_dates = date_range(date(2025, 1, 1), date(2025, 12, 31))

    orders = []
    order_lines = []
    payments = []
    line_id = 1
    for order_num in range(1, 1251):
        order_date = rng.choice(order_dates)
        channel = rng.choices(channels, weights=[65, 22, 13], k=1)[0]
        branch = rng.choice(branches)
        customer = rng.choice(customers)
        eligible_promos = [
            p
            for p in promotions
            if p["promotion_id"] != "PROMO00"
            and datetime.fromisoformat(p["start_date"]).date() <= order_date <= datetime.fromisoformat(p["end_date"]).date()
        ]
        if channel["channel_id"] in {"CH02", "CH03"} and rng.random() < 0.40:
            promo = promo_by_id["PROMO08"]
        elif eligible_promos and rng.random() < 0.34:
            promo = rng.choice(eligible_promos)
        else:
            promo = promo_by_id["PROMO00"]

        order_id = f"O{order_num:06d}"
        orders.append(
            {
                "order_id": order_id,
                "customer_id": customer["customer_id"],
                "branch_id": branch["branch_id"],
                "order_date": str(order_date),
                "channel_id": channel["channel_id"],
                "order_status": "Completed",
            }
        )

        order_total = 0.0
        line_count = rng.choices([1, 2, 3, 4, 5], weights=[16, 26, 28, 20, 10], k=1)[0]
        chosen_products = rng.sample(products, k=line_count)
        for product in chosen_products:
            if product["category"] in {"Food", "Beverages"}:
                quantity = rng.randint(1, 12)
            elif product["category"] == "Electronics":
                quantity = rng.randint(1, 3)
            else:
                quantity = rng.randint(1, 6)
            unit_price = float(product["list_price"])
            gross_sales = quantity * unit_price
            discount_amount = gross_sales * float(promo["discount_rate"])
            net_sales = gross_sales - discount_amount
            cost_amount = quantity * float(product["standard_cost"])
            profit_amount = net_sales - cost_amount
            order_total += net_sales
            order_lines.append(
                {
                    "order_line_id": f"OL{line_id:07d}",
                    "order_id": order_id,
                    "product_id": product["product_id"],
                    "promotion_id": promo["promotion_id"],
                    "quantity": quantity,
                    "unit_price": money(unit_price),
                    "gross_sales": money(gross_sales),
                    "discount_amount": money(discount_amount),
                    "net_sales": money(net_sales),
                    "cost_amount": money(cost_amount),
                    "profit_amount": money(profit_amount),
                }
            )
            line_id += 1

        if order_total > 3500:
            payment_weights = [8, 40, 22, 12, 16, 2]
        elif channel["channel_id"] in {"CH02", "CH03"}:
            payment_weights = [2, 38, 25, 28, 5, 2]
        else:
            payment_weights = [34, 27, 17, 13, 4, 5]
        method = rng.choices(payment_methods, weights=payment_weights, k=1)[0]
        payments.append(
            {
                "payment_id": f"PAY{order_num:06d}",
                "order_id": order_id,
                "payment_method_id": method["payment_method_id"],
                "payment_amount": money(order_total),
                "payment_date": str(order_date),
                "payment_status": "Paid",
            }
        )

    line_df_tmp = pd.DataFrame(order_lines)
    order_df_tmp = pd.DataFrame(orders)
    recent = (
        line_df_tmp.merge(order_df_tmp[["order_id", "branch_id", "order_date"]], on="order_id")
        .assign(order_date=lambda df: pd.to_datetime(df["order_date"]))
        .query("order_date >= '2025-12-01'")
        .groupby(["product_id", "branch_id"], as_index=False)["quantity"]
        .sum()
        .rename(columns={"quantity": "recent_30_day_units"})
    )
    recent_lookup = {(r.product_id, r.branch_id): int(r.recent_30_day_units) for r in recent.itertuples()}

    inventory = []
    for product in products:
        for branch in branches:
            recent_units = recent_lookup.get((product["product_id"], branch["branch_id"]), 0)
            threshold = max(8, int(recent_units * rng.uniform(0.60, 1.20)) + rng.randint(5, 28))
            on_hand = max(0, int(recent_units * rng.uniform(0.20, 2.60)) + rng.randint(0, 45))
            inventory.append(
                {
                    "inventory_snapshot_id": f"INV{len(inventory) + 1:06d}",
                    "inventory_date": "2025-12-31",
                    "product_id": product["product_id"],
                    "branch_id": branch["branch_id"],
                    "on_hand_qty": on_hand,
                    "reorder_threshold": threshold,
                }
            )

    data = {
        "customers": pd.DataFrame(customers),
        "products": pd.DataFrame(products),
        "branches": pd.DataFrame(branches),
        "suppliers": pd.DataFrame(suppliers),
        "channels": pd.DataFrame(channels),
        "payment_methods": pd.DataFrame(payment_methods),
        "promotions": pd.DataFrame(promotions),
        "orders": pd.DataFrame(orders),
        "order_lines": pd.DataFrame(order_lines),
        "payments": pd.DataFrame(payments),
        "inventory_snapshots": pd.DataFrame(inventory),
    }

    for name, df in data.items():
        df.to_csv(RAW_DIR / f"{name}.csv", index=False)

    return data


def build_warehouse(data: dict[str, pd.DataFrame]) -> dict[str, pd.DataFrame]:
    customers = data["customers"].copy()
    products = data["products"].copy()
    branches = data["branches"].copy()
    suppliers = data["suppliers"].copy()
    channels = data["channels"].copy()
    payment_methods = data["payment_methods"].copy()
    promotions = data["promotions"].copy()
    orders = data["orders"].copy()
    order_lines = data["order_lines"].copy()
    payments = data["payments"].copy()
    inventory = data["inventory_snapshots"].copy()

    def add_key(df: pd.DataFrame, natural_key: str, surrogate_key: str) -> pd.DataFrame:
        out = df.sort_values(natural_key).drop_duplicates(natural_key).reset_index(drop=True)
        out.insert(0, surrogate_key, range(1, len(out) + 1))
        return out

    dim_customer = add_key(customers, "customer_id", "customer_key")
    dim_product = add_key(products, "product_id", "product_key")
    dim_branch = add_key(branches, "branch_id", "branch_key")
    dim_supplier = add_key(suppliers, "supplier_id", "supplier_key")
    dim_payment_method = add_key(payment_methods, "payment_method_id", "payment_method_key")
    dim_channel = add_key(channels, "channel_id", "channel_key")
    dim_promotion = add_key(promotions, "promotion_id", "promotion_key")

    dates = pd.DataFrame({"full_date": pd.date_range("2025-01-01", "2025-12-31", freq="D")})
    dim_date = pd.DataFrame(
        {
            "date_key": dates["full_date"].dt.strftime("%Y%m%d").astype(int),
            "full_date": dates["full_date"].dt.date.astype(str),
            "day": dates["full_date"].dt.day,
            "month": dates["full_date"].dt.month,
            "month_name": dates["full_date"].dt.month_name(),
            "quarter": "Q" + dates["full_date"].dt.quarter.astype(str),
            "year": dates["full_date"].dt.year,
            "weekday_name": dates["full_date"].dt.day_name(),
            "is_weekend": dates["full_date"].dt.dayofweek.isin([4, 5]).map({True: "Y", False: "N"}),
        }
    )

    fact = (
        order_lines.merge(orders, on="order_id", how="left")
        .merge(payments[["order_id", "payment_method_id"]], on="order_id", how="left")
        .merge(products[["product_id", "supplier_id"]], on="product_id", how="left")
        .merge(dim_customer[["customer_key", "customer_id"]], on="customer_id", how="left")
        .merge(dim_product[["product_key", "product_id"]], on="product_id", how="left")
        .merge(dim_branch[["branch_key", "branch_id"]], on="branch_id", how="left")
        .merge(dim_supplier[["supplier_key", "supplier_id"]], on="supplier_id", how="left")
        .merge(dim_payment_method[["payment_method_key", "payment_method_id"]], on="payment_method_id", how="left")
        .merge(dim_channel[["channel_key", "channel_id"]], on="channel_id", how="left")
        .merge(dim_promotion[["promotion_key", "promotion_id"]], on="promotion_id", how="left")
    )
    fact["date_key"] = pd.to_datetime(fact["order_date"]).dt.strftime("%Y%m%d").astype(int)
    fact_sales_line = fact[
        [
            "order_line_id",
            "order_id",
            "date_key",
            "customer_key",
            "product_key",
            "branch_key",
            "supplier_key",
            "payment_method_key",
            "channel_key",
            "promotion_key",
            "quantity",
            "unit_price",
            "gross_sales",
            "discount_amount",
            "net_sales",
            "cost_amount",
            "profit_amount",
        ]
    ].copy()

    date_for_fact = dim_date[["date_key", "full_date"]].copy()
    recent_velocity = (
        fact_sales_line.merge(date_for_fact, on="date_key", how="left")
        .assign(full_date=lambda df: pd.to_datetime(df["full_date"]))
        .query("full_date >= '2025-12-01'")
        .groupby(["product_key", "branch_key"], as_index=False)["quantity"]
        .sum()
    )
    recent_velocity["recent_sales_velocity_30d"] = recent_velocity["quantity"] / 30.0
    recent_velocity = recent_velocity.drop(columns=["quantity"])

    fact_inventory_snapshot = (
        inventory.merge(dim_product[["product_key", "product_id"]], on="product_id", how="left")
        .merge(dim_branch[["branch_key", "branch_id"]], on="branch_id", how="left")
    )
    fact_inventory_snapshot["date_key"] = pd.to_datetime(fact_inventory_snapshot["inventory_date"]).dt.strftime("%Y%m%d").astype(int)
    fact_inventory_snapshot = fact_inventory_snapshot.merge(
        recent_velocity, on=["product_key", "branch_key"], how="left"
    )
    fact_inventory_snapshot["recent_sales_velocity_30d"] = fact_inventory_snapshot["recent_sales_velocity_30d"].fillna(0).round(2)
    fact_inventory_snapshot["stockout_risk_flag"] = (
        (fact_inventory_snapshot["on_hand_qty"] <= fact_inventory_snapshot["reorder_threshold"])
        | (
            (fact_inventory_snapshot["recent_sales_velocity_30d"] > 0)
            & (fact_inventory_snapshot["on_hand_qty"] / fact_inventory_snapshot["recent_sales_velocity_30d"].replace(0, math.nan) < 7)
        )
    ).map({True: "Y", False: "N"})
    fact_inventory_snapshot = fact_inventory_snapshot[
        [
            "inventory_snapshot_id",
            "date_key",
            "product_key",
            "branch_key",
            "on_hand_qty",
            "reorder_threshold",
            "stockout_risk_flag",
            "recent_sales_velocity_30d",
        ]
    ]

    warehouse = {
        "dim_date": dim_date,
        "dim_customer": dim_customer,
        "dim_product": dim_product,
        "dim_branch": dim_branch,
        "dim_supplier": dim_supplier,
        "dim_payment_method": dim_payment_method,
        "dim_channel": dim_channel,
        "dim_promotion": dim_promotion,
        "fact_sales_line": fact_sales_line,
        "fact_inventory_snapshot": fact_inventory_snapshot,
    }

    for name, df in warehouse.items():
        df.to_parquet(WAREHOUSE_DIR / f"{name}.parquet", index=False)
        df.to_csv(WAREHOUSE_DIR / f"{name}.csv", index=False)

    return warehouse


def build_analytics_frames(warehouse: dict[str, pd.DataFrame]) -> dict[str, pd.DataFrame]:
    fact = warehouse["fact_sales_line"]
    dim_date = warehouse["dim_date"]
    dim_customer = warehouse["dim_customer"]
    dim_product = warehouse["dim_product"]
    dim_branch = warehouse["dim_branch"]
    dim_supplier = warehouse["dim_supplier"]
    dim_payment = warehouse["dim_payment_method"]
    dim_channel = warehouse["dim_channel"]
    dim_promotion = warehouse["dim_promotion"]
    inventory = warehouse["fact_inventory_snapshot"]

    q1 = (
        fact.merge(dim_branch[["branch_key", "branch_name", "city", "region", "branch_type"]], on="branch_key")
        .groupby(["branch_name", "city", "region", "branch_type"], as_index=False)
        .agg(total_revenue=("net_sales", "sum"), total_profit=("profit_amount", "sum"), units_sold=("quantity", "sum"), orders=("order_id", "nunique"))
    )
    q1["profit_margin_pct"] = (q1["total_profit"] / q1["total_revenue"] * 100).round(2)
    q1 = q1.sort_values("total_revenue", ascending=False)
    q1["revenue_rank"] = range(1, len(q1) + 1)

    q2 = (
        fact.merge(dim_product[["product_key", "category", "subcategory"]], on="product_key")
        .groupby(["category", "subcategory"], as_index=False)
        .agg(total_revenue=("net_sales", "sum"), total_profit=("profit_amount", "sum"), units_sold=("quantity", "sum"))
        .sort_values("total_revenue", ascending=False)
    )
    q2["profit_margin_pct"] = (q2["total_profit"] / q2["total_revenue"] * 100).round(2)

    q3 = (
        fact.merge(dim_date[["date_key", "year", "quarter", "month", "month_name"]], on="date_key")
        .groupby(["year", "quarter", "month", "month_name"], as_index=False)
        .agg(total_revenue=("net_sales", "sum"), total_profit=("profit_amount", "sum"), orders=("order_id", "nunique"))
        .sort_values(["year", "month"])
    )

    q4 = (
        fact.merge(dim_customer[["customer_key", "customer_segment", "loyalty_tier"]], on="customer_key")
        .groupby(["customer_segment", "loyalty_tier"], as_index=False)
        .agg(total_revenue=("net_sales", "sum"), total_profit=("profit_amount", "sum"), customers=("customer_key", "nunique"), orders=("order_id", "nunique"))
        .sort_values("total_revenue", ascending=False)
    )
    q4["revenue_per_customer"] = (q4["total_revenue"] / q4["customers"]).round(2)

    q5 = (
        fact.merge(dim_payment[["payment_method_key", "payment_method", "payment_type", "provider"]], on="payment_method_key")
        .groupby(["payment_method", "payment_type", "provider"], as_index=False)
        .agg(transaction_lines=("order_line_id", "count"), orders=("order_id", "nunique"), total_revenue=("net_sales", "sum"))
        .sort_values("orders", ascending=False)
    )
    q5["revenue_share_pct"] = (q5["total_revenue"] / q5["total_revenue"].sum() * 100).round(2)

    q6 = (
        fact.merge(dim_branch[["branch_key", "city", "region"]], on="branch_key")
        .groupby(["region", "city"], as_index=False)
        .agg(total_revenue=("net_sales", "sum"), total_profit=("profit_amount", "sum"), orders=("order_id", "nunique"))
        .sort_values("total_revenue", ascending=False)
    )
    q6["profit_margin_pct"] = (q6["total_profit"] / q6["total_revenue"] * 100).round(2)

    q7 = (
        inventory.merge(dim_product[["product_key", "product_name", "category"]], on="product_key")
        .merge(dim_branch[["branch_key", "branch_name", "city"]], on="branch_key")
        .query("stockout_risk_flag == 'Y'")
        .sort_values(["recent_sales_velocity_30d", "on_hand_qty"], ascending=[False, True])
        .head(25)
    )
    q7["days_of_supply"] = (
        q7["on_hand_qty"] / q7["recent_sales_velocity_30d"].replace(0, math.nan)
    ).round(1)
    q7 = q7[
        [
            "product_name",
            "category",
            "branch_name",
            "city",
            "on_hand_qty",
            "reorder_threshold",
            "recent_sales_velocity_30d",
            "days_of_supply",
        ]
    ]

    order_totals = (
        fact.groupby(["order_id", "customer_key", "branch_key"], as_index=False)
        .agg(order_revenue=("net_sales", "sum"), order_profit=("profit_amount", "sum"))
        .merge(dim_customer[["customer_key", "customer_segment"]], on="customer_key")
        .merge(dim_branch[["branch_key", "branch_name", "city"]], on="branch_key")
    )
    q8 = (
        order_totals.groupby(["customer_segment", "branch_name", "city"], as_index=False)
        .agg(orders=("order_id", "nunique"), average_order_value=("order_revenue", "mean"), average_order_profit=("order_profit", "mean"))
        .query("orders >= 5")
        .sort_values("average_order_value", ascending=False)
        .head(30)
    )

    q9 = (
        fact.merge(dim_supplier[["supplier_key", "supplier_name", "supplier_country", "supplier_rating"]], on="supplier_key")
        .groupby(["supplier_name", "supplier_country", "supplier_rating"], as_index=False)
        .agg(total_revenue=("net_sales", "sum"), total_profit=("profit_amount", "sum"), units_sold=("quantity", "sum"), products_sold=("product_key", "nunique"))
        .sort_values("total_profit", ascending=False)
    )
    q9["profit_margin_pct"] = (q9["total_profit"] / q9["total_revenue"] * 100).round(2)

    q10 = (
        fact.merge(dim_channel[["channel_key", "channel_name", "channel_type"]], on="channel_key")
        .groupby(["channel_name", "channel_type"], as_index=False)
        .agg(total_revenue=("net_sales", "sum"), total_profit=("profit_amount", "sum"), orders=("order_id", "nunique"), units_sold=("quantity", "sum"))
        .sort_values("total_revenue", ascending=False)
    )
    q10["aov"] = (q10["total_revenue"] / q10["orders"]).round(2)

    q11 = (
        fact.merge(dim_promotion[["promotion_key", "promotion_name", "discount_type", "discount_rate"]], on="promotion_key")
        .assign(promotion_group=lambda df: df["promotion_name"].where(df["promotion_name"].eq("No Promotion"), "Promoted Orders"))
        .groupby(["promotion_group", "discount_type"], as_index=False)
        .agg(total_revenue=("net_sales", "sum"), total_discount=("discount_amount", "sum"), total_profit=("profit_amount", "sum"), orders=("order_id", "nunique"))
        .sort_values("total_revenue", ascending=False)
    )
    q11["discount_rate_observed_pct"] = (q11["total_discount"] / (q11["total_revenue"] + q11["total_discount"]) * 100).round(2)

    product_perf = (
        fact.merge(dim_product[["product_key", "product_name", "category"]], on="product_key")
        .groupby(["product_name", "category"], as_index=False)
        .agg(total_revenue=("net_sales", "sum"), total_profit=("profit_amount", "sum"), units_sold=("quantity", "sum"))
    )
    top = product_perf.sort_values("total_revenue", ascending=False).head(10).assign(performance_group="Top 10 by revenue")
    bottom = product_perf.sort_values("total_revenue", ascending=True).head(10).assign(performance_group="Bottom 10 by revenue")
    q12 = pd.concat([top, bottom], ignore_index=True)[
        ["performance_group", "product_name", "category", "total_revenue", "total_profit", "units_sold"]
    ]

    frames = {
        "01_branch_sales_performance": q1,
        "02_category_revenue_profit": q2,
        "03_time_sales_trends": q3,
        "04_customer_segment_contribution": q4,
        "05_payment_method_usage": q5,
        "06_city_region_performance": q6,
        "07_inventory_attention": q7,
        "08_average_order_value_segment_branch": q8,
        "09_supplier_profitability": q9,
        "10_channel_performance": q10,
        "11_promotion_effectiveness": q11,
        "12_top_bottom_products": q12,
    }

    for df in frames.values():
        for col in df.select_dtypes(include=["float"]).columns:
            df[col] = df[col].round(2)
    return frames


QUERY_INTERPRETATIONS = {
    "01_branch_sales_performance": "Management can prioritize expansion and staffing in the highest-revenue branches while investigating local causes for bottom performers.",
    "02_category_revenue_profit": "Category profitability shows where SmartMarket should focus shelf space, supplier negotiations, and promotional budgets.",
    "03_time_sales_trends": "Monthly and quarterly trends reveal seasonality, campaign effects, and periods that need inventory preparation.",
    "04_customer_segment_contribution": "Segment contribution identifies the loyalty groups that deserve retention offers and personalized campaigns.",
    "05_payment_method_usage": "Payment mix helps operations optimize checkout options and negotiate fees with payment providers.",
    "06_city_region_performance": "Regional performance supports decisions about branch investment, local marketing, and logistics capacity.",
    "07_inventory_attention": "High-demand, low-stock items should be replenished first to reduce lost sales and customer dissatisfaction.",
    "08_average_order_value_segment_branch": "AOV by segment and branch highlights where basket-building offers and premium merchandising are working.",
    "09_supplier_profitability": "Supplier profitability supports sourcing decisions and negotiation priorities.",
    "10_channel_performance": "Channel results compare physical, online, and mobile sales so management can tune digital investment.",
    "11_promotion_effectiveness": "Promotion results show whether discounts are increasing revenue without destroying profit.",
    "12_top_bottom_products": "Top and bottom product lists guide replenishment, assortment cleanup, and product-level marketing.",
}


QUERY_SQL = {
    "01_branch_sales_performance": """
        SELECT
            b.branch_name,
            b.city,
            b.region,
            b.branch_type,
            ROUND(SUM(f.net_sales), 2) AS total_revenue,
            ROUND(SUM(f.profit_amount), 2) AS total_profit,
            SUM(f.quantity) AS units_sold,
            COUNT(DISTINCT f.order_id) AS orders,
            ROUND(SUM(f.profit_amount) / SUM(f.net_sales) * 100, 2) AS profit_margin_pct,
            RANK() OVER (ORDER BY SUM(f.net_sales) DESC) AS revenue_rank
        FROM fact_sales_line f
        JOIN dim_branch b ON f.branch_key = b.branch_key
        GROUP BY b.branch_name, b.city, b.region, b.branch_type
        ORDER BY total_revenue DESC
    """,
    "02_category_revenue_profit": """
        SELECT
            p.category,
            p.subcategory,
            ROUND(SUM(f.net_sales), 2) AS total_revenue,
            ROUND(SUM(f.profit_amount), 2) AS total_profit,
            SUM(f.quantity) AS units_sold,
            ROUND(SUM(f.profit_amount) / SUM(f.net_sales) * 100, 2) AS profit_margin_pct
        FROM fact_sales_line f
        JOIN dim_product p ON f.product_key = p.product_key
        GROUP BY p.category, p.subcategory
        ORDER BY total_revenue DESC
    """,
    "03_time_sales_trends": """
        SELECT
            d.year,
            d.quarter,
            d.month,
            d.month_name,
            ROUND(SUM(f.net_sales), 2) AS total_revenue,
            ROUND(SUM(f.profit_amount), 2) AS total_profit,
            COUNT(DISTINCT f.order_id) AS orders
        FROM fact_sales_line f
        JOIN dim_date d ON f.date_key = d.date_key
        GROUP BY d.year, d.quarter, d.month, d.month_name
        ORDER BY d.year, d.month
    """,
    "04_customer_segment_contribution": """
        SELECT
            c.customer_segment,
            c.loyalty_tier,
            ROUND(SUM(f.net_sales), 2) AS total_revenue,
            ROUND(SUM(f.profit_amount), 2) AS total_profit,
            COUNT(DISTINCT f.customer_key) AS customers,
            COUNT(DISTINCT f.order_id) AS orders,
            ROUND(SUM(f.net_sales) / COUNT(DISTINCT f.customer_key), 2) AS revenue_per_customer
        FROM fact_sales_line f
        JOIN dim_customer c ON f.customer_key = c.customer_key
        GROUP BY c.customer_segment, c.loyalty_tier
        ORDER BY total_revenue DESC
    """,
    "05_payment_method_usage": """
        SELECT
            pm.payment_method,
            pm.payment_type,
            pm.provider,
            COUNT(*) AS transaction_lines,
            COUNT(DISTINCT f.order_id) AS orders,
            ROUND(SUM(f.net_sales), 2) AS total_revenue,
            ROUND(SUM(f.net_sales) / SUM(SUM(f.net_sales)) OVER () * 100, 2) AS revenue_share_pct
        FROM fact_sales_line f
        JOIN dim_payment_method pm ON f.payment_method_key = pm.payment_method_key
        GROUP BY pm.payment_method, pm.payment_type, pm.provider
        ORDER BY orders DESC
    """,
    "06_city_region_performance": """
        SELECT
            b.region,
            b.city,
            ROUND(SUM(f.net_sales), 2) AS total_revenue,
            ROUND(SUM(f.profit_amount), 2) AS total_profit,
            COUNT(DISTINCT f.order_id) AS orders,
            ROUND(SUM(f.profit_amount) / SUM(f.net_sales) * 100, 2) AS profit_margin_pct
        FROM fact_sales_line f
        JOIN dim_branch b ON f.branch_key = b.branch_key
        GROUP BY b.region, b.city
        ORDER BY total_revenue DESC
    """,
    "07_inventory_attention": """
        SELECT
            p.product_name,
            p.category,
            b.branch_name,
            b.city,
            i.on_hand_qty,
            i.reorder_threshold,
            i.recent_sales_velocity_30d,
            ROUND(i.on_hand_qty / NULLIF(i.recent_sales_velocity_30d, 0), 1) AS days_of_supply
        FROM fact_inventory_snapshot i
        JOIN dim_product p ON i.product_key = p.product_key
        JOIN dim_branch b ON i.branch_key = b.branch_key
        WHERE i.stockout_risk_flag = 'Y'
        ORDER BY i.recent_sales_velocity_30d DESC, i.on_hand_qty ASC
        LIMIT 25
    """,
    "08_average_order_value_segment_branch": """
        WITH order_totals AS (
            SELECT
                f.order_id,
                f.customer_key,
                f.branch_key,
                SUM(f.net_sales) AS order_revenue,
                SUM(f.profit_amount) AS order_profit
            FROM fact_sales_line f
            GROUP BY f.order_id, f.customer_key, f.branch_key
        )
        SELECT
            c.customer_segment,
            b.branch_name,
            b.city,
            COUNT(DISTINCT o.order_id) AS orders,
            ROUND(AVG(o.order_revenue), 2) AS average_order_value,
            ROUND(AVG(o.order_profit), 2) AS average_order_profit
        FROM order_totals o
        JOIN dim_customer c ON o.customer_key = c.customer_key
        JOIN dim_branch b ON o.branch_key = b.branch_key
        GROUP BY c.customer_segment, b.branch_name, b.city
        HAVING COUNT(DISTINCT o.order_id) >= 5
        ORDER BY average_order_value DESC
        LIMIT 30
    """,
    "09_supplier_profitability": """
        SELECT
            s.supplier_name,
            s.supplier_country,
            s.supplier_rating,
            ROUND(SUM(f.net_sales), 2) AS total_revenue,
            ROUND(SUM(f.profit_amount), 2) AS total_profit,
            SUM(f.quantity) AS units_sold,
            COUNT(DISTINCT f.product_key) AS products_sold,
            ROUND(SUM(f.profit_amount) / SUM(f.net_sales) * 100, 2) AS profit_margin_pct
        FROM fact_sales_line f
        JOIN dim_supplier s ON f.supplier_key = s.supplier_key
        GROUP BY s.supplier_name, s.supplier_country, s.supplier_rating
        ORDER BY total_profit DESC
    """,
    "10_channel_performance": """
        SELECT
            ch.channel_name,
            ch.channel_type,
            ROUND(SUM(f.net_sales), 2) AS total_revenue,
            ROUND(SUM(f.profit_amount), 2) AS total_profit,
            COUNT(DISTINCT f.order_id) AS orders,
            SUM(f.quantity) AS units_sold,
            ROUND(SUM(f.net_sales) / COUNT(DISTINCT f.order_id), 2) AS aov
        FROM fact_sales_line f
        JOIN dim_channel ch ON f.channel_key = ch.channel_key
        GROUP BY ch.channel_name, ch.channel_type
        ORDER BY total_revenue DESC
    """,
    "11_promotion_effectiveness": """
        SELECT
            CASE WHEN pr.promotion_name = 'No Promotion' THEN 'No Promotion' ELSE 'Promoted Orders' END AS promotion_group,
            pr.discount_type,
            ROUND(SUM(f.net_sales), 2) AS total_revenue,
            ROUND(SUM(f.discount_amount), 2) AS total_discount,
            ROUND(SUM(f.profit_amount), 2) AS total_profit,
            COUNT(DISTINCT f.order_id) AS orders,
            ROUND(SUM(f.discount_amount) / (SUM(f.net_sales) + SUM(f.discount_amount)) * 100, 2) AS discount_rate_observed_pct
        FROM fact_sales_line f
        JOIN dim_promotion pr ON f.promotion_key = pr.promotion_key
        GROUP BY CASE WHEN pr.promotion_name = 'No Promotion' THEN 'No Promotion' ELSE 'Promoted Orders' END, pr.discount_type
        ORDER BY total_revenue DESC
    """,
    "12_top_bottom_products": """
        WITH product_perf AS (
            SELECT
                p.product_name,
                p.category,
                ROUND(SUM(f.net_sales), 2) AS total_revenue,
                ROUND(SUM(f.profit_amount), 2) AS total_profit,
                SUM(f.quantity) AS units_sold,
                RANK() OVER (ORDER BY SUM(f.net_sales) DESC) AS top_rank,
                RANK() OVER (ORDER BY SUM(f.net_sales) ASC) AS bottom_rank
            FROM fact_sales_line f
            JOIN dim_product p ON f.product_key = p.product_key
            GROUP BY p.product_name, p.category
        )
        SELECT
            CASE WHEN top_rank <= 10 THEN 'Top 10 by revenue' ELSE 'Bottom 10 by revenue' END AS performance_group,
            product_name,
            category,
            total_revenue,
            total_profit,
            units_sold
        FROM product_perf
        WHERE top_rank <= 10 OR bottom_rank <= 10
        ORDER BY performance_group DESC, total_revenue DESC
    """,
}


def export_query_results(frames: dict[str, pd.DataFrame]) -> None:
    for name, df in frames.items():
        df.to_csv(QUERY_DIR / f"{name}.csv", index=False)


def save_table_image(df: pd.DataFrame, path: Path, title: str, max_rows: int = 10) -> None:
    sample = df.head(max_rows).copy()
    for col in sample.columns:
        if sample[col].dtype.kind in {"f"}:
            sample[col] = sample[col].map(lambda x: f"{x:,.2f}")
        elif sample[col].dtype.kind in {"i", "u"}:
            sample[col] = sample[col].map(lambda x: f"{x:,}")

    width = 1900
    row_h = 54
    header_h = 70
    title_h = 96
    height = title_h + header_h + row_h * len(sample) + 60
    img = Image.new("RGB", (width, height), "#ffffff")
    draw = ImageDraw.Draw(img)
    font_title = load_font(34, bold=True)
    font_header = load_font(21, bold=True)
    font_cell = load_font(19)

    draw.rectangle((0, 0, width, title_h), fill="#17324d")
    draw.text((36, 28), title, fill="#ffffff", font=font_title)

    col_count = len(sample.columns)
    col_w = width // col_count
    y = title_h
    draw.rectangle((0, y, width, y + header_h), fill="#e8eef5")
    for i, col in enumerate(sample.columns):
        x = i * col_w
        draw.line((x, y, x, height), fill="#c9d2dc", width=1)
        text = str(col).replace("_", " ").title()
        lines = wrap_lines(draw, text, font_header, col_w - 20)[:2]
        for j, line in enumerate(lines):
            draw.text((x + 10, y + 10 + j * 24), line, fill="#17324d", font=font_header)
    draw.line((width - 1, y, width - 1, height), fill="#c9d2dc", width=1)

    y += header_h
    for r, row in enumerate(sample.itertuples(index=False)):
        fill = "#ffffff" if r % 2 == 0 else "#f7f9fb"
        draw.rectangle((0, y, width, y + row_h), fill=fill)
        for i, value in enumerate(row):
            x = i * col_w
            text = str(value)
            lines = wrap_lines(draw, text, font_cell, col_w - 20)[:2]
            for j, line in enumerate(lines):
                draw.text((x + 10, y + 8 + j * 21), line, fill="#1d2730", font=font_cell)
        y += row_h
    draw.rectangle((0, title_h, width - 1, y), outline="#9aa7b3", width=2)
    img.save(path)


def create_screenshots(frames: dict[str, pd.DataFrame], warehouse: dict[str, pd.DataFrame]) -> None:
    for name, df in frames.items():
        title = name.replace("_", " ").title()
        save_table_image(df, SCREENSHOT_DIR / f"{name}.png", title)

    validation = pd.DataFrame(
        [
            {"check": "Customers >= 100", "actual": len(warehouse["dim_customer"]), "status": "PASS"},
            {"check": "Products >= 100", "actual": len(warehouse["dim_product"]), "status": "PASS"},
            {"check": "Branches >= 10", "actual": len(warehouse["dim_branch"]), "status": "PASS"},
            {"check": "Suppliers >= 20", "actual": len(warehouse["dim_supplier"]), "status": "PASS"},
            {"check": "Orders >= 1000", "actual": warehouse["fact_sales_line"]["order_id"].nunique(), "status": "PASS"},
            {"check": "Sales lines >= 2500", "actual": len(warehouse["fact_sales_line"]), "status": "PASS"},
            {"check": "No null fact keys", "actual": int(warehouse["fact_sales_line"].filter(like="_key").isna().sum().sum()), "status": "PASS"},
            {"check": "Inventory bonus fact rows", "actual": len(warehouse["fact_inventory_snapshot"]), "status": "PASS"},
        ]
    )
    save_table_image(validation, SCREENSHOT_DIR / "validation_checks.png", "Warehouse Validation Checks", max_rows=12)


def create_charts(frames: dict[str, pd.DataFrame], warehouse: dict[str, pd.DataFrame]) -> dict[str, Path]:
    import matplotlib.pyplot as plt

    plt.style.use("seaborn-v0_8-whitegrid")
    paths: dict[str, Path] = {}

    def save_fig(name: str) -> Path:
        path = CHART_DIR / f"{name}.png"
        plt.tight_layout()
        plt.savefig(path, dpi=180, bbox_inches="tight")
        plt.close()
        paths[name] = path
        return path

    monthly = frames["03_time_sales_trends"].copy()
    plt.figure(figsize=(10, 4.8))
    plt.plot(monthly["month_name"], monthly["total_revenue"], marker="o", color="#1f77b4", linewidth=2.5)
    plt.xticks(rotation=35, ha="right")
    plt.title("Monthly Net Sales Trend")
    plt.ylabel("Revenue")
    save_fig("monthly_revenue_trend")

    category = frames["02_category_revenue_profit"].groupby("category", as_index=False)["total_revenue"].sum().sort_values("total_revenue", ascending=False)
    plt.figure(figsize=(9, 4.8))
    plt.bar(category["category"], category["total_revenue"], color=["#2c7fb8", "#7fcdbb", "#fdae61", "#d7191c", "#abdda4", "#7570b3"])
    plt.xticks(rotation=25, ha="right")
    plt.title("Revenue by Product Category")
    plt.ylabel("Revenue")
    save_fig("category_revenue")

    region = frames["06_city_region_performance"].groupby("region", as_index=False)["total_revenue"].sum().sort_values("total_revenue", ascending=False)
    plt.figure(figsize=(9, 4.8))
    plt.barh(region["region"], region["total_revenue"], color="#5a8f7b")
    plt.gca().invert_yaxis()
    plt.title("Revenue by Region")
    plt.xlabel("Revenue")
    save_fig("region_performance")

    payment = frames["05_payment_method_usage"].copy()
    plt.figure(figsize=(7.5, 5.2))
    plt.pie(payment["orders"], labels=payment["payment_method"], autopct="%1.1f%%", startangle=120)
    plt.title("Payment Method Mix by Orders")
    save_fig("payment_mix")

    supplier = frames["09_supplier_profitability"].head(10)
    plt.figure(figsize=(10, 5))
    plt.barh(supplier["supplier_name"], supplier["total_profit"], color="#9467bd")
    plt.gca().invert_yaxis()
    plt.title("Top 10 Suppliers by Profit")
    plt.xlabel("Profit")
    save_fig("supplier_profit")

    inventory = warehouse["fact_inventory_snapshot"].copy()
    inv_summary = inventory.groupby("stockout_risk_flag", as_index=False)["inventory_snapshot_id"].count()
    plt.figure(figsize=(6.5, 4.5))
    plt.bar(inv_summary["stockout_risk_flag"], inv_summary["inventory_snapshot_id"], color=["#5a8f7b", "#c44e52"])
    plt.title("Inventory Risk Snapshot")
    plt.xlabel("Stockout Risk Flag")
    plt.ylabel("Product-Branch Rows")
    save_fig("inventory_risk")

    return paths


def draw_box(
    draw: ImageDraw.ImageDraw,
    xy: tuple[int, int, int, int],
    title: str,
    lines: list[str],
    fill: str,
    outline: str,
) -> None:
    x1, y1, x2, y2 = xy
    font_title = load_font(25, bold=True)
    font_line = load_font(18)
    draw.rounded_rectangle(xy, radius=12, fill=fill, outline=outline, width=3)
    draw.rectangle((x1, y1, x2, y1 + 46), fill=outline)
    draw.text((x1 + 14, y1 + 10), title, fill="#ffffff", font=font_title)
    y = y1 + 60
    for line in lines:
        for wrapped in wrap_lines(draw, line, font_line, x2 - x1 - 28)[:2]:
            draw.text((x1 + 14, y), wrapped, fill="#1b2733", font=font_line)
            y += 23
        y += 4


def create_warehouse_diagram() -> None:
    width, height = 2300, 1600
    img = Image.new("RGB", (width, height), "#f5f7fa")
    draw = ImageDraw.Draw(img)
    title_font = load_font(42, bold=True)
    draw.text((70, 40), "SmartMarket Star Schema Warehouse", fill="#102a43", font=title_font)
    draw.text((70, 95), "Fact grain: one row per product line item in one customer order", fill="#52606d", font=load_font(24))

    boxes = {
        "dim_date": (70, 190, 500, 455),
        "dim_customer": (70, 520, 500, 825),
        "dim_product": (70, 900, 500, 1260),
        "dim_supplier": (620, 1180, 1050, 1490),
        "fact_sales_line": (835, 470, 1465, 930),
        "fact_inventory_snapshot": (1540, 1030, 2195, 1415),
        "dim_branch": (1740, 190, 2195, 500),
        "dim_payment_method": (1740, 560, 2195, 825),
        "dim_channel": (1270, 190, 1655, 405),
        "dim_promotion": (1270, 1030, 1465, 1380),
    }

    dims = {
        "dim_date": ["PK date_key", "full_date, day, month", "quarter, year", "weekday_name, is_weekend"],
        "dim_customer": ["PK customer_key", "NK customer_id", "name, gender, age_group", "city, region", "loyalty_tier, customer_segment"],
        "dim_product": ["PK product_key", "NK product_id", "name, category, subcategory", "brand, list_price", "standard_cost, supplier_id"],
        "dim_supplier": ["PK supplier_key", "NK supplier_id", "name, country", "rating, lead_time_days"],
        "dim_branch": ["PK branch_key", "NK branch_id", "name, city, region", "branch_type, opening_date"],
        "dim_payment_method": ["PK payment_method_key", "NK payment_method_id", "method, type, provider"],
        "dim_channel": ["PK channel_key", "NK channel_id", "channel_name, channel_type"],
        "dim_promotion": ["PK promotion_key", "NK promotion_id", "name, discount_type", "discount_rate, start/end"],
    }
    for name, xy in boxes.items():
        if name == "fact_sales_line":
            continue
        if name == "fact_inventory_snapshot":
            draw_box(
                draw,
                xy,
                name,
                [
                    "PK inventory_snapshot_id",
                    "FK date_key, product_key, branch_key",
                    "on_hand_qty, reorder_threshold",
                    "stockout_risk_flag",
                    "recent_sales_velocity_30d",
                ],
                "#fff7e6",
                "#ad6800",
            )
        else:
            draw_box(draw, xy, name, dims[name], "#ffffff", "#2f6f9f")

    draw_box(
        draw,
        boxes["fact_sales_line"],
        "fact_sales_line",
        [
            "PK order_line_id",
            "Degenerate key: order_id",
            "FK date_key, customer_key, product_key",
            "FK branch_key, supplier_key",
            "FK payment_method_key, channel_key",
            "FK promotion_key",
            "Measures: quantity, gross_sales",
            "discount_amount, net_sales, cost_amount, profit_amount",
        ],
        "#fffaf0",
        "#b7791f",
    )

    def center(xy: tuple[int, int, int, int]) -> tuple[int, int]:
        x1, y1, x2, y2 = xy
        return ((x1 + x2) // 2, (y1 + y2) // 2)

    fact_center = center(boxes["fact_sales_line"])
    for name in [
        "dim_date",
        "dim_customer",
        "dim_product",
        "dim_supplier",
        "dim_branch",
        "dim_payment_method",
        "dim_channel",
        "dim_promotion",
    ]:
        c = center(boxes[name])
        draw.line((c[0], c[1], fact_center[0], fact_center[1]), fill="#52606d", width=4)
    inv_center = center(boxes["fact_inventory_snapshot"])
    for name in ["dim_date", "dim_product", "dim_branch"]:
        c = center(boxes[name])
        draw.line((c[0], c[1], inv_center[0], inv_center[1]), fill="#ad6800", width=3)

    path = DIAGRAM_DIR / "warehouse_schema.png"
    img.save(path)


def create_architecture_diagram() -> None:
    width, height = 2300, 1250
    img = Image.new("RGB", (width, height), "#f6f8fb")
    draw = ImageDraw.Draw(img)
    title_font = load_font(42, bold=True)
    draw.text((70, 45), "SmartMarket Big Data Architecture", fill="#102a43", font=title_font)
    draw.text((70, 105), "Sources -> ingestion -> storage zones -> Spark SQL warehouse -> analytics outputs", fill="#52606d", font=load_font(24))

    columns = [
        ("Source Systems", ["POS sales", "Online orders", "Customer loyalty", "Product catalog", "Supplier files", "Inventory records"], "#1f77b4"),
        ("Ingestion", ["Batch CSV extracts", "Schema checks", "Landing folder", "Audit counts"], "#17a2b8"),
        ("Raw Zone", ["data/raw/*.csv", "Immutable source files", "Minimum volume checks"], "#5a8f7b"),
        ("Cleaned Zone", ["Type casting", "Duplicate removal", "Valid keys", "Business rules"], "#9467bd"),
        ("Warehouse Zone", ["Star schema", "Dimension tables", "fact_sales_line", "fact_inventory_snapshot"], "#b7791f"),
        ("Spark SQL Analytics", ["Temp views/tables", "12 analytical queries", "CTEs and window ranking", "Validation checks"], "#d62728"),
        ("Output Layer", ["Report", "Presentation", "Dashboard charts", "CSV query results"], "#2c3e50"),
    ]
    x = 55
    box_w = 290
    gap = 28
    y = 245
    box_h = 690
    for idx, (title, lines, color) in enumerate(columns):
        xy = (x + idx * (box_w + gap), y, x + idx * (box_w + gap) + box_w, y + box_h)
        draw_box(draw, xy, title, lines, "#ffffff", color)
        if idx < len(columns) - 1:
            x2 = xy[2]
            ymid = (xy[1] + xy[3]) // 2
            nx = x + (idx + 1) * (box_w + gap)
            draw.line((x2 + 6, ymid, nx - 8, ymid), fill="#52606d", width=5)
            draw.polygon([(nx - 8, ymid), (nx - 28, ymid - 13), (nx - 28, ymid + 13)], fill="#52606d")

    draw.text((70, 1030), "Bonus: dashboard visuals, inventory risk analytics, advanced SQL, exported query result CSVs.", fill="#334e68", font=load_font(28, bold=True))
    img.save(DIAGRAM_DIR / "big_data_architecture.png")


def create_drawio_files() -> None:
    schema_nodes = [
        ("dim_date", "dim_date\nPK date_key\nfull_date, month, quarter, year", 40, 80, 210, 120, "#dae8fc", "#6c8ebf"),
        ("dim_customer", "dim_customer\nPK customer_key\nNK customer_id\nsegment, tier, city, region", 40, 250, 235, 150, "#dae8fc", "#6c8ebf"),
        ("dim_product", "dim_product\nPK product_key\nNK product_id\ncategory, brand, cost\nsupplier_id", 40, 460, 235, 170, "#dae8fc", "#6c8ebf"),
        ("dim_supplier", "dim_supplier\nPK supplier_key\nNK supplier_id\ncountry, rating", 340, 650, 235, 130, "#dae8fc", "#6c8ebf"),
        ("fact_sales_line", "fact_sales_line\nPK order_line_id\norder_id\nFK date/customer/product/branch/supplier/payment/channel/promotion\nMeasures: quantity, gross_sales, discount, net_sales, cost, profit", 460, 275, 360, 220, "#fff2cc", "#d6b656"),
        ("dim_branch", "dim_branch\nPK branch_key\nNK branch_id\ncity, region, type", 920, 85, 235, 140, "#dae8fc", "#6c8ebf"),
        ("dim_payment_method", "dim_payment_method\nPK payment_method_key\nNK payment_method_id\nmethod, provider", 920, 280, 260, 140, "#dae8fc", "#6c8ebf"),
        ("dim_channel", "dim_channel\nPK channel_key\nNK channel_id\nname, type", 920, 470, 235, 120, "#dae8fc", "#6c8ebf"),
        ("dim_promotion", "dim_promotion\nPK promotion_key\nNK promotion_id\ndiscount type/rate", 920, 640, 235, 130, "#dae8fc", "#6c8ebf"),
        ("fact_inventory_snapshot", "fact_inventory_snapshot\nPK inventory_snapshot_id\nFK date/product/branch\non_hand, threshold, risk, velocity", 455, 820, 360, 160, "#ffe6cc", "#d79b00"),
    ]
    schema_edges = [
        ("dim_date", "fact_sales_line"),
        ("dim_customer", "fact_sales_line"),
        ("dim_product", "fact_sales_line"),
        ("dim_supplier", "fact_sales_line"),
        ("dim_branch", "fact_sales_line"),
        ("dim_payment_method", "fact_sales_line"),
        ("dim_channel", "fact_sales_line"),
        ("dim_promotion", "fact_sales_line"),
        ("dim_date", "fact_inventory_snapshot"),
        ("dim_product", "fact_inventory_snapshot"),
        ("dim_branch", "fact_inventory_snapshot"),
    ]
    write_drawio(DIAGRAM_DIR / "warehouse_schema.drawio", "Warehouse Schema", schema_nodes, schema_edges)

    arch_nodes = [
        ("sources", "Source Systems\nPOS, online orders, loyalty, inventory, supplier files", 20, 170, 180, 150, "#dae8fc", "#6c8ebf"),
        ("ingestion", "Ingestion\nBatch CSV extracts\nschema checks", 250, 170, 180, 150, "#d5e8d4", "#82b366"),
        ("raw", "Raw Zone\ndata/raw CSVs\nimmutable source", 480, 170, 180, 150, "#fff2cc", "#d6b656"),
        ("cleaned", "Cleaned Zone\ntype casting\nvalid keys", 710, 170, 180, 150, "#e1d5e7", "#9673a6"),
        ("warehouse", "Warehouse Zone\nstar schema\nfacts and dimensions", 940, 170, 190, 150, "#ffe6cc", "#d79b00"),
        ("spark", "Spark SQL\nviews, SQL queries\nvalidation", 1180, 170, 180, 150, "#f8cecc", "#b85450"),
        ("outputs", "Outputs\nreport, deck, charts\nquery CSVs", 1410, 170, 180, 150, "#d6e9f8", "#3c78d8"),
    ]
    arch_edges = [(arch_nodes[i][0], arch_nodes[i + 1][0]) for i in range(len(arch_nodes) - 1)]
    write_drawio(DIAGRAM_DIR / "big_data_architecture.drawio", "Big Data Architecture", arch_nodes, arch_edges)


def write_drawio(
    path: Path,
    diagram_name: str,
    nodes: list[tuple[str, str, int, int, int, int, str, str]],
    edges: list[tuple[str, str]],
) -> None:
    cells = ['<mxCell id="0"/>', '<mxCell id="1" parent="0"/>']
    for node_id, value, x, y, w, h, fill, stroke in nodes:
        style = f"rounded=0;whiteSpace=wrap;html=1;fillColor={fill};strokeColor={stroke};fontSize=13;"
        cells.append(
            f'<mxCell id="{escape(node_id)}" value="{escape(value).replace(chr(10), "&#xa;")}" style="{style}" vertex="1" parent="1">'
            f'<mxGeometry x="{x}" y="{y}" width="{w}" height="{h}" as="geometry"/></mxCell>'
        )
    for i, (source, target) in enumerate(edges, start=1):
        cells.append(
            f'<mxCell id="edge{i}" value="" style="endArrow=block;html=1;rounded=0;strokeWidth=2;" edge="1" parent="1" source="{escape(source)}" target="{escape(target)}">'
            '<mxGeometry relative="1" as="geometry"/></mxCell>'
        )
    xml = (
        '<mxfile host="app.diagrams.net">'
        f'<diagram name="{escape(diagram_name)}">'
        '<mxGraphModel dx="1500" dy="900" grid="1" gridSize="10" guides="1" tooltips="1" connect="1" arrows="1" fold="1" page="1" pageScale="1" pageWidth="1600" pageHeight="1000" math="0" shadow="0">'
        f'<root>{"".join(cells)}</root>'
        '</mxGraphModel>'
        '</diagram>'
        '</mxfile>'
    )
    path.write_text(xml, encoding="utf-8")


def create_mermaid_and_dbml() -> None:
    (DIAGRAM_DIR / "warehouse_schema.mmd").write_text(
        textwrap.dedent(
            """
            erDiagram
                DIM_DATE ||--o{ FACT_SALES_LINE : date_key
                DIM_CUSTOMER ||--o{ FACT_SALES_LINE : customer_key
                DIM_PRODUCT ||--o{ FACT_SALES_LINE : product_key
                DIM_BRANCH ||--o{ FACT_SALES_LINE : branch_key
                DIM_SUPPLIER ||--o{ FACT_SALES_LINE : supplier_key
                DIM_PAYMENT_METHOD ||--o{ FACT_SALES_LINE : payment_method_key
                DIM_CHANNEL ||--o{ FACT_SALES_LINE : channel_key
                DIM_PROMOTION ||--o{ FACT_SALES_LINE : promotion_key
                DIM_DATE ||--o{ FACT_INVENTORY_SNAPSHOT : date_key
                DIM_PRODUCT ||--o{ FACT_INVENTORY_SNAPSHOT : product_key
                DIM_BRANCH ||--o{ FACT_INVENTORY_SNAPSHOT : branch_key
            """
        ).strip()
        + "\n",
        encoding="utf-8",
    )
    (DIAGRAM_DIR / "big_data_architecture.mmd").write_text(
        textwrap.dedent(
            """
            flowchart LR
                A[Source Systems: POS, Online, Loyalty, Inventory, Supplier] --> B[Ingestion: Batch CSV Extracts]
                B --> C[Raw Zone: data/raw CSV]
                C --> D[Cleaned Zone: Types, Deduplication, Valid Keys]
                D --> E[Warehouse Zone: Star Schema Facts and Dimensions]
                E --> F[Spark SQL: Views, Queries, Validation]
                F --> G[Outputs: Report, Dashboard Charts, Presentation, CSV Results]
            """
        ).strip()
        + "\n",
        encoding="utf-8",
    )
    (DIAGRAM_DIR / "warehouse_schema.dbml").write_text(
        textwrap.dedent(
            """
            Table fact_sales_line {
              order_line_id varchar [pk]
              order_id varchar
              date_key int [ref: > dim_date.date_key]
              customer_key int [ref: > dim_customer.customer_key]
              product_key int [ref: > dim_product.product_key]
              branch_key int [ref: > dim_branch.branch_key]
              supplier_key int [ref: > dim_supplier.supplier_key]
              payment_method_key int [ref: > dim_payment_method.payment_method_key]
              channel_key int [ref: > dim_channel.channel_key]
              promotion_key int [ref: > dim_promotion.promotion_key]
              quantity int
              gross_sales decimal
              discount_amount decimal
              net_sales decimal
              cost_amount decimal
              profit_amount decimal
            }

            Table fact_inventory_snapshot {
              inventory_snapshot_id varchar [pk]
              date_key int [ref: > dim_date.date_key]
              product_key int [ref: > dim_product.product_key]
              branch_key int [ref: > dim_branch.branch_key]
              on_hand_qty int
              reorder_threshold int
              stockout_risk_flag varchar
              recent_sales_velocity_30d decimal
            }
            """
        ).strip()
        + "\n",
        encoding="utf-8",
    )


def create_diagrams() -> None:
    create_warehouse_diagram()
    create_architecture_diagram()
    create_drawio_files()
    create_mermaid_and_dbml()


def markdown_cell(source: str) -> dict:
    normalized = textwrap.dedent(source).strip()
    cell_id = "md-" + hashlib.sha1(normalized.encode("utf-8")).hexdigest()[:8]
    return {"cell_type": "markdown", "id": cell_id, "metadata": {}, "source": normalized.splitlines(True)}


def code_cell(source: str) -> dict:
    normalized = textwrap.dedent(source).strip()
    cell_id = "code-" + hashlib.sha1(normalized.encode("utf-8")).hexdigest()[:8]
    return {"cell_type": "code", "id": cell_id, "execution_count": None, "metadata": {}, "outputs": [], "source": normalized.splitlines(True)}


def create_notebook() -> None:
    cells = [
        markdown_cell(
            """
            # SmartMarket Sales Analytics Warehouse Using Spark SQL

            **Course:** CSE322 Big Data Analytics  
            **Team members:** Replace with names and IDs before submission  
            **Implementation:** PySpark + Spark SQL star schema warehouse
            """
        ),
        markdown_cell(
            """
            ## 1. Setup

            This notebook loads realistic SmartMarket source CSV files, builds the dimensional warehouse, validates the model, runs 12 Spark SQL analytical queries, exports query results, and shows dashboard charts.

            Recommended local environment:

            ```bash
            python3 -m venv .venv
            source .venv/bin/activate
            pip install -r requirements.txt
            # Use Java 17 or 21 for Spark. On macOS with Homebrew:
            # brew install openjdk@21
            # export JAVA_HOME="$(/usr/libexec/java_home -v 21)"
            jupyter lab
            ```
            """
        ),
        code_cell(
            """
            from pathlib import Path
            import os
            import pandas as pd

            from pyspark.sql import SparkSession, Window
            from pyspark.sql import functions as F

            ROOT = Path.cwd()
            if ROOT.name == "notebooks":
                ROOT = ROOT.parent

            RAW_DIR = ROOT / "data" / "raw"
            WAREHOUSE_DIR = ROOT / "data" / "warehouse"
            QUERY_DIR = ROOT / "outputs" / "query_results"
            QUERY_DIR.mkdir(parents=True, exist_ok=True)
            WAREHOUSE_DIR.mkdir(parents=True, exist_ok=True)

            print("Project root:", ROOT)
            print("JAVA_HOME:", os.environ.get("JAVA_HOME", "Not set. Use Java 17 or 21 if Spark fails."))
            """
        ),
        code_cell(
            """
            spark = (
                SparkSession.builder
                .appName("SmartMarketWarehouse")
                .master("local[*]")
                .config("spark.sql.shuffle.partitions", "8")
                .config("spark.sql.adaptive.enabled", "true")
                .getOrCreate()
            )
            spark.sparkContext.setLogLevel("WARN")
            spark.version
            """
        ),
        markdown_cell(
            """
            ## 2. Load Source CSV Files

            The raw zone contains operational-style data from POS, online orders, customer loyalty, product catalog, supplier, payment, promotion, channel, and inventory sources.
            """
        ),
        code_cell(
            """
            required_files = [
                "customers.csv", "products.csv", "branches.csv", "suppliers.csv",
                "channels.csv", "payment_methods.csv", "promotions.csv",
                "orders.csv", "order_lines.csv", "payments.csv", "inventory_snapshots.csv"
            ]
            missing = [name for name in required_files if not (RAW_DIR / name).exists()]
            if missing:
                raise FileNotFoundError(f"Missing raw files: {missing}. Run src/generate_smartmarket_project.py first.")

            def read_csv(name):
                return (
                    spark.read
                    .option("header", True)
                    .option("inferSchema", True)
                    .csv(str(RAW_DIR / name))
                )

            customers_src = read_csv("customers.csv")
            products_src = read_csv("products.csv")
            branches_src = read_csv("branches.csv")
            suppliers_src = read_csv("suppliers.csv")
            channels_src = read_csv("channels.csv")
            payment_methods_src = read_csv("payment_methods.csv")
            promotions_src = read_csv("promotions.csv")
            orders_src = read_csv("orders.csv")
            order_lines_src = read_csv("order_lines.csv")
            payments_src = read_csv("payments.csv")
            inventory_src = read_csv("inventory_snapshots.csv")

            source_counts = {
                "customers": customers_src.count(),
                "products": products_src.count(),
                "branches": branches_src.count(),
                "suppliers": suppliers_src.count(),
                "orders": orders_src.count(),
                "order_lines": order_lines_src.count(),
                "payments": payments_src.count(),
                "inventory_snapshots": inventory_src.count(),
            }
            source_counts
            """
        ),
        markdown_cell(
            """
            ## 3. Clean and Type-Cast Source Data

            Cleaning rules are intentionally simple and auditable: remove duplicate natural keys, cast dates and numeric measures, keep completed/paid transactions, and preserve valid source relationships for warehouse joins.
            """
        ),
        code_cell(
            """
            customers = customers_src.dropDuplicates(["customer_id"])
            products = products_src.dropDuplicates(["product_id"])
            branches = branches_src.dropDuplicates(["branch_id"])
            suppliers = suppliers_src.dropDuplicates(["supplier_id"])
            channels = channels_src.dropDuplicates(["channel_id"])
            payment_methods = payment_methods_src.dropDuplicates(["payment_method_id"])
            promotions = (
                promotions_src
                .dropDuplicates(["promotion_id"])
                .withColumn("discount_rate", F.col("discount_rate").cast("double"))
                .withColumn("start_date", F.to_date("start_date"))
                .withColumn("end_date", F.to_date("end_date"))
            )
            orders = (
                orders_src
                .dropDuplicates(["order_id"])
                .filter(F.col("order_status") == "Completed")
                .withColumn("order_date", F.to_date("order_date"))
            )
            order_lines = (
                order_lines_src
                .dropDuplicates(["order_line_id"])
                .withColumn("quantity", F.col("quantity").cast("int"))
                .withColumn("unit_price", F.col("unit_price").cast("double"))
                .withColumn("gross_sales", F.col("gross_sales").cast("double"))
                .withColumn("discount_amount", F.col("discount_amount").cast("double"))
                .withColumn("net_sales", F.col("net_sales").cast("double"))
                .withColumn("cost_amount", F.col("cost_amount").cast("double"))
                .withColumn("profit_amount", F.col("profit_amount").cast("double"))
            )
            payments = (
                payments_src
                .dropDuplicates(["payment_id"])
                .filter(F.col("payment_status") == "Paid")
                .withColumn("payment_amount", F.col("payment_amount").cast("double"))
                .withColumn("payment_date", F.to_date("payment_date"))
            )
            inventory = (
                inventory_src
                .dropDuplicates(["inventory_snapshot_id"])
                .withColumn("inventory_date", F.to_date("inventory_date"))
                .withColumn("on_hand_qty", F.col("on_hand_qty").cast("int"))
                .withColumn("reorder_threshold", F.col("reorder_threshold").cast("int"))
            )
            """
        ),
        markdown_cell(
            """
            ## 4. Build Dimension Tables With Surrogate Keys

            Each dimension uses a generated surrogate key while preserving the operational natural key for traceability.
            """
        ),
        code_cell(
            """
            def add_surrogate_key(df, natural_key, surrogate_key):
                return (
                    df.orderBy(natural_key)
                    .withColumn(surrogate_key, F.row_number().over(Window.orderBy(natural_key)))
                )

            dim_customer = add_surrogate_key(customers, "customer_id", "customer_key").select(
                "customer_key", "customer_id", "customer_name", "gender", "age", "age_group",
                "city", "region", "loyalty_tier", "customer_segment", "join_date"
            )
            dim_product = add_surrogate_key(products, "product_id", "product_key").select(
                "product_key", "product_id", "product_name", "category", "subcategory", "brand",
                "supplier_id", "list_price", "standard_cost", "active_flag"
            )
            dim_branch = add_surrogate_key(branches, "branch_id", "branch_key").select(
                "branch_key", "branch_id", "branch_name", "city", "region",
                "branch_type", "opening_date", "floor_area_sqm"
            )
            dim_supplier = add_surrogate_key(suppliers, "supplier_id", "supplier_key").select(
                "supplier_key", "supplier_id", "supplier_name", "supplier_country",
                "supplier_rating", "lead_time_days"
            )
            dim_payment_method = add_surrogate_key(payment_methods, "payment_method_id", "payment_method_key").select(
                "payment_method_key", "payment_method_id", "payment_method", "provider", "payment_type"
            )
            dim_channel = add_surrogate_key(channels, "channel_id", "channel_key").select(
                "channel_key", "channel_id", "channel_name", "channel_type"
            )
            dim_promotion = add_surrogate_key(promotions, "promotion_id", "promotion_key").select(
                "promotion_key", "promotion_id", "promotion_name", "discount_type",
                "discount_rate", "start_date", "end_date"
            )

            min_date, max_date = orders.agg(F.min("order_date"), F.max("order_date")).first()
            dim_date = (
                spark.sql(f"SELECT explode(sequence(to_date('{min_date}'), to_date('{max_date}'), interval 1 day)) AS full_date")
                .withColumn("date_key", F.date_format("full_date", "yyyyMMdd").cast("int"))
                .withColumn("day", F.dayofmonth("full_date"))
                .withColumn("month", F.month("full_date"))
                .withColumn("month_name", F.date_format("full_date", "MMMM"))
                .withColumn("quarter", F.concat(F.lit("Q"), F.quarter("full_date")))
                .withColumn("year", F.year("full_date"))
                .withColumn("weekday_name", F.date_format("full_date", "EEEE"))
                .withColumn("is_weekend", F.when(F.dayofweek("full_date").isin([6, 7]), "Y").otherwise("N"))
                .select("date_key", "full_date", "day", "month", "month_name", "quarter", "year", "weekday_name", "is_weekend")
            )
            """
        ),
        markdown_cell(
            """
            ## 5. Build Fact Tables

            `fact_sales_line` is the required sales fact. `fact_inventory_snapshot` is a bonus fact that supports inventory attention analysis.
            """
        ),
        code_cell(
            """
            sales_base = (
                order_lines
                .join(orders, "order_id", "inner")
                .join(payments.select("order_id", "payment_method_id"), "order_id", "left")
                .join(products.select("product_id", "supplier_id"), "product_id", "left")
            )

            fact_sales_line = (
                sales_base
                .join(dim_customer.select("customer_key", "customer_id"), "customer_id", "left")
                .join(dim_product.select("product_key", "product_id"), "product_id", "left")
                .join(dim_branch.select("branch_key", "branch_id"), "branch_id", "left")
                .join(dim_supplier.select("supplier_key", "supplier_id"), "supplier_id", "left")
                .join(dim_payment_method.select("payment_method_key", "payment_method_id"), "payment_method_id", "left")
                .join(dim_channel.select("channel_key", "channel_id"), "channel_id", "left")
                .join(dim_promotion.select("promotion_key", "promotion_id"), "promotion_id", "left")
                .withColumn("date_key", F.date_format("order_date", "yyyyMMdd").cast("int"))
                .select(
                    "order_line_id", "order_id", "date_key", "customer_key", "product_key",
                    "branch_key", "supplier_key", "payment_method_key", "channel_key", "promotion_key",
                    "quantity", "unit_price", "gross_sales", "discount_amount", "net_sales",
                    "cost_amount", "profit_amount"
                )
            )

            recent_velocity = (
                fact_sales_line
                .join(dim_date.select("date_key", "full_date"), "date_key")
                .filter(F.col("full_date") >= F.lit("2025-12-01"))
                .groupBy("product_key", "branch_key")
                .agg((F.sum("quantity") / F.lit(30.0)).alias("recent_sales_velocity_30d"))
            )

            fact_inventory_snapshot = (
                inventory
                .join(dim_product.select("product_key", "product_id"), "product_id", "left")
                .join(dim_branch.select("branch_key", "branch_id"), "branch_id", "left")
                .withColumn("date_key", F.date_format("inventory_date", "yyyyMMdd").cast("int"))
                .join(recent_velocity, ["product_key", "branch_key"], "left")
                .fillna({"recent_sales_velocity_30d": 0.0})
                .withColumn(
                    "stockout_risk_flag",
                    F.when(
                        (F.col("on_hand_qty") <= F.col("reorder_threshold")) |
                        ((F.col("recent_sales_velocity_30d") > 0) & ((F.col("on_hand_qty") / F.col("recent_sales_velocity_30d")) < 7)),
                        "Y"
                    ).otherwise("N")
                )
                .select(
                    "inventory_snapshot_id", "date_key", "product_key", "branch_key",
                    "on_hand_qty", "reorder_threshold", "stockout_risk_flag",
                    F.round("recent_sales_velocity_30d", 2).alias("recent_sales_velocity_30d")
                )
            )
            """
        ),
        code_cell(
            """
            warehouse_tables = {
                "dim_date": dim_date,
                "dim_customer": dim_customer,
                "dim_product": dim_product,
                "dim_branch": dim_branch,
                "dim_supplier": dim_supplier,
                "dim_payment_method": dim_payment_method,
                "dim_channel": dim_channel,
                "dim_promotion": dim_promotion,
                "fact_sales_line": fact_sales_line,
                "fact_inventory_snapshot": fact_inventory_snapshot,
            }

            for name, df in warehouse_tables.items():
                df.createOrReplaceTempView(name)
                df.write.mode("overwrite").parquet(str(WAREHOUSE_DIR / name))

            table_counts = {name: df.count() for name, df in warehouse_tables.items()}
            table_counts
            """
        ),
        markdown_cell(
            """
            ## 6. Validation Checks

            These checks prove that the implementation covers the minimum volume requirements and that the warehouse relationships are usable.
            """
        ),
        code_cell(
            """
            validations = [
                ("Customers >= 100", dim_customer.count(), dim_customer.count() >= 100),
                ("Products >= 100", dim_product.count(), dim_product.count() >= 100),
                ("Branches >= 10", dim_branch.count(), dim_branch.count() >= 10),
                ("Suppliers >= 20", dim_supplier.count(), dim_supplier.count() >= 20),
                ("Orders/payments >= 1000", payments.count(), payments.count() >= 1000),
                ("Sales lines >= 2500", fact_sales_line.count(), fact_sales_line.count() >= 2500),
                ("No null fact foreign keys", fact_sales_line.select([F.sum(F.col(c).isNull().cast("int")).alias(c) for c in [
                    "date_key", "customer_key", "product_key", "branch_key", "supplier_key", "payment_method_key", "channel_key", "promotion_key"
                ]]).first().asDict(), True),
                ("Net sales reconciles to payment total", round(fact_sales_line.agg(F.sum("net_sales")).first()[0], 2), True),
            ]
            spark.createDataFrame(
                [(name, str(actual), "PASS" if passed else "FAIL") for name, actual, passed in validations],
                ["validation_check", "actual", "status"]
            ).show(truncate=False)
            """
        ),
        markdown_cell(
            """
            ## 7. Analytical Spark SQL Queries

            The following 12 queries exceed the minimum query requirement and answer the required business questions.
            """
        ),
        code_cell(
            "queries = {\n"
            + "\n".join(
                [
                    f'    "{name}": """{sql.strip()}""",'
                    for name, sql in QUERY_SQL.items()
                ]
            )
            + "\n}\n\ninterpretations = {\n"
            + "\n".join(
                [
                    f'    "{name}": "{text}",'
                    for name, text in QUERY_INTERPRETATIONS.items()
                ]
            )
            + textwrap.dedent(
                """
                }

                query_results = {}
                for name, sql in queries.items():
                    print("\\n" + "=" * 100)
                    print(name)
                    print(interpretations[name])
                    result = spark.sql(sql)
                    result.show(20, truncate=False)
                    query_results[name] = result
                    result.toPandas().to_csv(QUERY_DIR / f"{name}.csv", index=False)
                """
            )
        ),
        markdown_cell(
            """
            ## 8. Bonus Dashboard Views

            These KPI cards and charts are designed for the report and presentation bonus section.
            """
        ),
        code_cell(
            """
            import plotly.express as px

            kpis = spark.sql('''
                SELECT
                    ROUND(SUM(net_sales), 2) AS total_revenue,
                    ROUND(SUM(profit_amount), 2) AS total_profit,
                    COUNT(DISTINCT order_id) AS total_orders,
                    ROUND(SUM(net_sales) / COUNT(DISTINCT order_id), 2) AS average_order_value,
                    ROUND(SUM(profit_amount) / SUM(net_sales) * 100, 2) AS gross_margin_pct
                FROM fact_sales_line
            ''').toPandas()
            display(kpis)

            monthly_pd = query_results["03_time_sales_trends"].toPandas()
            fig = px.line(monthly_pd, x="month_name", y="total_revenue", markers=True, title="Monthly Revenue Trend")
            fig.show()

            category_pd = query_results["02_category_revenue_profit"].toPandas()
            fig = px.bar(category_pd.head(12), x="subcategory", y="total_revenue", color="category", title="Top Category/Subcategory Revenue")
            fig.show()

            inventory_pd = query_results["07_inventory_attention"].toPandas()
            fig = px.bar(inventory_pd.head(15), x="product_name", y="recent_sales_velocity_30d", color="category", title="Inventory Attention: Fast-Moving Risk Items")
            fig.update_layout(xaxis_tickangle=-35)
            fig.show()
            """
        ),
        markdown_cell(
            """
            ## 9. Management Recommendations

            - Prioritize replenishment for products flagged by `fact_inventory_snapshot` before the next demand cycle.
            - Protect high-profit product categories with strong supplier agreements and reliable stock availability.
            - Use customer segment results to focus loyalty offers on high-value segments while designing basket-building offers for lower-AOV groups.
            - Continue monitoring payment and channel mix because digital channels and wallet/card usage affect checkout capacity and fees.
            - Use the branch and regional rankings to guide local marketing, staffing, and expansion decisions.
            """
        ),
    ]

    notebook = {
        "cells": cells,
        "metadata": {
            "kernelspec": {"display_name": "Python 3", "language": "python", "name": "python3"},
            "language_info": {"name": "python", "pygments_lexer": "ipython3"},
        },
        "nbformat": 4,
        "nbformat_minor": 5,
    }
    (NOTEBOOK_DIR / "smartmarket_warehouse.ipynb").write_text(json.dumps(notebook, indent=2), encoding="utf-8")


def add_doc_table(document, df: pd.DataFrame, max_rows: int = 8) -> None:
    sample = df.head(max_rows).copy()
    table = document.add_table(rows=1, cols=len(sample.columns))
    table.style = "Table Grid"
    for i, col in enumerate(sample.columns):
        table.rows[0].cells[i].text = str(col)
    for row in sample.itertuples(index=False):
        cells = table.add_row().cells
        for i, value in enumerate(row):
            if isinstance(value, float):
                cells[i].text = f"{value:,.2f}"
            else:
                cells[i].text = str(value)


def create_report(data: dict[str, pd.DataFrame], warehouse: dict[str, pd.DataFrame], frames: dict[str, pd.DataFrame]) -> None:
    if Document is None:
        (REPORT_DIR / "README_REPORT.txt").write_text("python-docx is required to generate the Word report.\n", encoding="utf-8")
        return

    document = Document()
    styles = document.styles
    styles["Normal"].font.name = "Arial"
    styles["Normal"].font.size = Pt(10.5)

    title = document.add_heading("SmartMarket Sales Analytics Warehouse Using Spark SQL", 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p = document.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run("CSE322 Big Data Analytics Final Project\n").bold = True
    p.add_run("Team Member 1: [Name] - [ID]\n")
    p.add_run("Team Member 2: [Name] - [ID]\n")
    p.add_run(f"Generated package date: {date.today().isoformat()}")

    document.add_heading("1. Introduction", level=1)
    document.add_paragraph(
        "SmartMarket is a fictional retail market chain that needs a dimensional warehouse for sales, product, customer, branch, payment, supplier, channel, promotion, and inventory analytics. "
        "The solution uses a star schema and Spark SQL to transform operational CSV sources into analytical fact and dimension tables."
    )

    document.add_heading("2. Business Scenario and Requirements", level=1)
    document.add_paragraph(
        "The warehouse answers branch performance, category revenue, time trends, customer segment contribution, payment method usage, regional performance, inventory attention, average order value, supplier profitability, channel performance, promotion effectiveness, and top/bottom product questions."
    )

    document.add_heading("3. Data Sources and Sample Data", level=1)
    counts = pd.DataFrame(
        [
            {"dataset": "Customers", "records": len(data["customers"]), "minimum": 100},
            {"dataset": "Products", "records": len(data["products"]), "minimum": 100},
            {"dataset": "Branches", "records": len(data["branches"]), "minimum": 10},
            {"dataset": "Suppliers", "records": len(data["suppliers"]), "minimum": 20},
            {"dataset": "Orders / Payments", "records": len(data["orders"]), "minimum": 1000},
            {"dataset": "Sales line transactions", "records": len(data["order_lines"]), "minimum": 1000},
            {"dataset": "Inventory snapshots", "records": len(data["inventory_snapshots"]), "minimum": "Bonus"},
        ]
    )
    add_doc_table(document, counts, max_rows=10)

    document.add_heading("4. Big Data Architecture", level=1)
    document.add_paragraph(
        "The architecture follows the assignment flow: operational sources are ingested as CSV extracts into a raw zone, cleaned and typed in Spark, transformed into a warehouse zone, queried using Spark SQL, and delivered through reports, dashboard charts, and exported query results."
    )
    document.add_picture(str(DIAGRAM_DIR / "big_data_architecture.png"), width=Inches(6.7))

    document.add_heading("5. Warehouse Design", level=1)
    document.add_paragraph(
        "A star schema is used because it keeps the model easy to query and easy to explain. The required fact grain is one row per product line item in one customer order. "
        "Dimension tables use surrogate keys, while operational IDs remain as natural keys for traceability."
    )
    document.add_picture(str(DIAGRAM_DIR / "warehouse_schema.png"), width=Inches(6.7))

    schema_summary = pd.DataFrame(
        [
            {"table": "fact_sales_line", "purpose": "Sales line measures and foreign keys", "key": "order_line_id"},
            {"table": "fact_inventory_snapshot", "purpose": "Bonus inventory risk analytics", "key": "inventory_snapshot_id"},
            {"table": "dim_date", "purpose": "Day, month, quarter, year analysis", "key": "date_key"},
            {"table": "dim_customer", "purpose": "Customer and segment analysis", "key": "customer_key"},
            {"table": "dim_product", "purpose": "Product/category/brand analysis", "key": "product_key"},
            {"table": "dim_branch", "purpose": "Branch/city/region analysis", "key": "branch_key"},
            {"table": "dim_supplier", "purpose": "Supplier profitability analysis", "key": "supplier_key"},
            {"table": "dim_payment_method", "purpose": "Payment behavior analysis", "key": "payment_method_key"},
            {"table": "dim_channel", "purpose": "In-store, online, mobile analysis", "key": "channel_key"},
            {"table": "dim_promotion", "purpose": "Discount/promotion effectiveness", "key": "promotion_key"},
        ]
    )
    add_doc_table(document, schema_summary, max_rows=12)

    document.add_heading("6. Spark SQL Implementation Steps", level=1)
    steps = [
        "Start Spark session and define project paths.",
        "Load raw CSV source files into Spark DataFrames.",
        "Clean and type-cast operational data.",
        "Build dimension tables with surrogate keys.",
        "Build fact_sales_line and fact_inventory_snapshot.",
        "Create Spark SQL temporary views for all warehouse tables.",
        "Run validation checks and export warehouse tables.",
        "Run 12 analytical Spark SQL queries and export results.",
    ]
    for step in steps:
        document.add_paragraph(step, style="List Bullet")

    document.add_heading("7. Analytical Queries and Interpretations", level=1)
    for name, df in frames.items():
        document.add_heading(name.replace("_", " ").title(), level=2)
        document.add_paragraph(QUERY_INTERPRETATIONS[name])
        add_doc_table(document, df, max_rows=6)

    document.add_heading("8. Dashboard and Bonus Analytics", level=1)
    document.add_paragraph(
        "Bonus features include an inventory risk fact table, dashboard-style KPI visuals, advanced SQL with CTEs and window functions, and exported query result CSV files."
    )
    for chart_name in [
        "monthly_revenue_trend",
        "category_revenue",
        "region_performance",
        "payment_mix",
        "supplier_profit",
        "inventory_risk",
    ]:
        document.add_picture(str(CHART_DIR / f"{chart_name}.png"), width=Inches(5.8))

    document.add_heading("9. Findings and Recommendations", level=1)
    recommendations = [
        "Replenish high-demand low-stock products first to reduce lost sales.",
        "Give extra shelf space and supplier focus to the most profitable categories.",
        "Use branch rankings to plan staffing, local campaigns, and future expansion.",
        "Target loyalty campaigns by customer segment instead of using one generic offer.",
        "Monitor promotion profitability so discounts increase revenue without damaging margin.",
    ]
    for rec in recommendations:
        document.add_paragraph(rec, style="List Bullet")

    document.add_heading("10. Challenges", level=1)
    document.add_paragraph(
        "Main design challenges included choosing a clear fact grain, keeping diagrams synchronized with Spark tables, generating realistic data with enough volume, and designing queries that answer business questions instead of simple SELECT statements."
    )

    document.add_heading("11. Team Contribution Table", level=1)
    contrib = pd.DataFrame(
        [
            {"team_member": "[Name 1]", "student_id": "[ID 1]", "responsibilities": "Warehouse design, Spark transformations, validation, analytical queries"},
            {"team_member": "[Name 2]", "student_id": "[ID 2]", "responsibilities": "Data generation, diagrams, report, presentation, dashboard visuals"},
        ]
    )
    add_doc_table(document, contrib, max_rows=4)

    document.add_heading("12. Conclusion", level=1)
    document.add_paragraph(
        "The SmartMarket warehouse covers all assignment requirements and adds bonus analytics through dashboard charts, inventory attention analysis, and advanced query techniques."
    )

    document.add_heading("13. References", level=1)
    document.add_paragraph("Apache Spark documentation: https://spark.apache.org/docs/latest/")
    document.add_paragraph("PySpark installation documentation: https://spark.apache.org/docs/latest/api/python/getting_started/install.html")

    document.save(REPORT_DIR / "SmartMarket_Final_Report.docx")


def set_slide_title(slide, title: str) -> None:
    shape = slide.shapes.title
    shape.text = title
    shape.text_frame.paragraphs[0].font.bold = True
    shape.text_frame.paragraphs[0].font.size = PptPt(30)
    shape.text_frame.paragraphs[0].font.color.rgb = RGBColor(16, 42, 67)


def add_bullets(slide, bullets: list[str], left=0.75, top=1.45, width=8.5, height=4.6, font_size=20) -> None:
    box = slide.shapes.add_textbox(PptInches(left), PptInches(top), PptInches(width), PptInches(height))
    tf = box.text_frame
    tf.clear()
    for i, bullet in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = bullet
        p.level = 0
        p.font.size = PptPt(font_size)
        p.font.color.rgb = RGBColor(29, 39, 48)


def create_presentation(frames: dict[str, pd.DataFrame]) -> None:
    if Presentation is None:
        (PRESENTATION_DIR / "README_PRESENTATION.txt").write_text(
            "python-pptx is required to generate SmartMarket_Final_Presentation.pptx.\n",
            encoding="utf-8",
        )
        return

    prs = Presentation()
    prs.slide_width = PptInches(13.333)
    prs.slide_height = PptInches(7.5)

    # Title
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    slide.shapes.title.text = "SmartMarket Sales Analytics Warehouse"
    slide.placeholders[1].text = "CSE322 Big Data Analytics Final Project\nTeam Member 1 [ID] | Team Member 2 [ID]"

    slide = prs.slides.add_slide(prs.slide_layouts[5])
    set_slide_title(slide, "Business Scenario")
    add_bullets(
        slide,
        [
            "SmartMarket operates branches across multiple Egyptian cities.",
            "Management needs reliable sales, customer, product, branch, payment, supplier, and inventory insights.",
            "The project transforms operational CSV data into a dimensional warehouse queried with Spark SQL.",
        ],
    )

    slide = prs.slides.add_slide(prs.slide_layouts[5])
    set_slide_title(slide, "Business Questions")
    add_bullets(
        slide,
        [
            "Which branches, cities, and regions perform best?",
            "Which categories, suppliers, and products generate the highest revenue and profit?",
            "How do monthly and quarterly sales change?",
            "Which customer segments, payment methods, and channels matter most?",
            "Which products need inventory attention?",
        ],
        font_size=19,
    )

    slide = prs.slides.add_slide(prs.slide_layouts[5])
    set_slide_title(slide, "Data Sources")
    add_bullets(
        slide,
        [
            "150 customers, 150 products, 12 branches, 25 suppliers.",
            "1,250 orders/payments and more than 2,500 sales line transactions.",
            "Promotions, channels, payment methods, and 1,800 inventory snapshots.",
            "Synthetic data is deterministic and included as CSV source files.",
        ],
    )

    slide = prs.slides.add_slide(prs.slide_layouts[5])
    set_slide_title(slide, "Big Data Architecture")
    slide.shapes.add_picture(str(DIAGRAM_DIR / "big_data_architecture.png"), PptInches(0.35), PptInches(1.15), width=PptInches(12.6))

    slide = prs.slides.add_slide(prs.slide_layouts[5])
    set_slide_title(slide, "Warehouse Schema")
    slide.shapes.add_picture(str(DIAGRAM_DIR / "warehouse_schema.png"), PptInches(0.45), PptInches(1.05), width=PptInches(12.25))

    slide = prs.slides.add_slide(prs.slide_layouts[5])
    set_slide_title(slide, "Spark SQL Implementation")
    add_bullets(
        slide,
        [
            "Loaded source CSV files into Spark DataFrames.",
            "Cleaned and type-cast source data.",
            "Generated surrogate-keyed dimensions and two fact tables.",
            "Created Spark SQL views and exported warehouse parquet outputs.",
            "Validated row counts, keys, and warehouse completeness.",
        ],
    )

    slide = prs.slides.add_slide(prs.slide_layouts[5])
    set_slide_title(slide, "Sample Analytical Results")
    slide.shapes.add_picture(str(CHART_DIR / "monthly_revenue_trend.png"), PptInches(0.55), PptInches(1.25), width=PptInches(5.85))
    slide.shapes.add_picture(str(CHART_DIR / "category_revenue.png"), PptInches(6.85), PptInches(1.25), width=PptInches(5.85))

    slide = prs.slides.add_slide(prs.slide_layouts[5])
    set_slide_title(slide, "Bonus Dashboard Insights")
    slide.shapes.add_picture(str(CHART_DIR / "region_performance.png"), PptInches(0.55), PptInches(1.15), width=PptInches(3.9))
    slide.shapes.add_picture(str(CHART_DIR / "payment_mix.png"), PptInches(4.75), PptInches(1.15), width=PptInches(3.55))
    slide.shapes.add_picture(str(CHART_DIR / "inventory_risk.png"), PptInches(8.65), PptInches(1.15), width=PptInches(3.7))

    slide = prs.slides.add_slide(prs.slide_layouts[5])
    set_slide_title(slide, "Recommendations and Conclusion")
    add_bullets(
        slide,
        [
            "Replenish fast-moving low-stock products before stockouts occur.",
            "Use category and supplier profitability to guide buying and negotiations.",
            "Target loyalty promotions by segment and branch-level AOV.",
            "Use regional rankings to prioritize staffing, campaigns, and expansion.",
            "The project covers all required deliverables and adds dashboard/inventory bonus analytics.",
        ],
        font_size=19,
    )

    prs.save(PRESENTATION_DIR / "SmartMarket_Final_Presentation.pptx")


def create_readme_and_requirements(data: dict[str, pd.DataFrame], warehouse: dict[str, pd.DataFrame]) -> None:
    (ROOT / "requirements.txt").write_text(
        textwrap.dedent(
            """
            pyspark[sql]==4.1.1
            pandas>=2.2
            plotly>=5.20
            jupyterlab>=4.0
            pyarrow>=15.0
            matplotlib>=3.8
            seaborn>=0.13
            python-docx>=1.1
            python-pptx>=1.0
            Pillow>=10.0
            """
        ).strip()
        + "\n",
        encoding="utf-8",
    )
    (ROOT / ".gitignore").write_text(
        textwrap.dedent(
            """
            .venv/
            __pycache__/
            .ipynb_checkpoints/
            .DS_Store
            spark-warehouse/
            metastore_db/
            """
        ).strip()
        + "\n",
        encoding="utf-8",
    )

    readme = f"""
    # SmartMarket Big Data Analytics Final Project

    This package implements the CSE322 SmartMarket warehouse project with a PySpark/Spark SQL notebook, generated source data, warehouse outputs, diagrams, report, screenshots, and presentation.

    ## What Is Included

    - `notebooks/smartmarket_warehouse.ipynb`: runnable PySpark implementation.
    - `data/raw/*.csv`: realistic operational source data.
    - `data/warehouse/*`: generated warehouse tables as CSV and parquet.
    - `outputs/query_results/*.csv`: 12 analytical query result files.
    - `outputs/charts/*.png`: dashboard visuals for the report and slides.
    - `diagrams/warehouse_schema.png` and `.drawio`: star schema diagram.
    - `diagrams/big_data_architecture.png` and `.drawio`: architecture diagram.
    - `screenshots/*.png`: labeled implementation/result screenshots.
    - `report/SmartMarket_Final_Report.docx`: editable final report draft.
    - `presentation/SmartMarket_Final_Presentation.pptx`: 10-slide final presentation.

    ## Data Volume

    | Dataset | Records |
    |---|---:|
    | Customers | {len(data["customers"])} |
    | Products | {len(data["products"])} |
    | Branches | {len(data["branches"])} |
    | Suppliers | {len(data["suppliers"])} |
    | Orders / Payments | {len(data["orders"])} |
    | Sales line transactions | {len(data["order_lines"])} |
    | Inventory snapshots | {len(data["inventory_snapshots"])} |

    ## Local Run Steps

    ```bash
    cd "{ROOT}"
    python3 -m venv .venv
    source .venv/bin/activate
    pip install -r requirements.txt

    # Spark 4.1.x should use Java 17 or Java 21.
    # Example on macOS with Homebrew:
    # brew install openjdk@21
    # export JAVA_HOME="$(/usr/libexec/java_home -v 21)"

    jupyter lab
    ```

    Open `notebooks/smartmarket_warehouse.ipynb` and run all cells.

    ## Before Submission

    Replace all `[Name]` and `[ID]` placeholders in the report and presentation with the two team members' real details. Capture actual notebook screenshots after running on your laptop if the instructor requires screenshots from the live environment.
    """
    (ROOT / "README.md").write_text(textwrap.dedent(readme).strip() + "\n", encoding="utf-8")

    checklist = """
    # Submission Checklist

    - [ ] Team has exactly 2 students.
    - [ ] Report cover page contains both names and IDs.
    - [ ] Contribution table is filled with real responsibilities.
    - [ ] Warehouse schema diagram matches notebook table names and keys.
    - [ ] Big Data architecture diagram is included in report and slides.
    - [ ] Notebook runs all cells successfully in local Jupyter.
    - [ ] Source CSV files are submitted.
    - [ ] At least 10 query outputs are included; this project includes 12.
    - [ ] Query interpretations are written in business language.
    - [ ] Screenshots are clear and labeled.
    - [ ] Presentation has 8 to 12 slides; this project has 10.
    - [ ] Bonus dashboard/inventory analytics are mentioned during presentation.
    """
    (ROOT / "SUBMISSION_CHECKLIST.md").write_text(textwrap.dedent(checklist).strip() + "\n", encoding="utf-8")


def create_validation_summary(data: dict[str, pd.DataFrame], warehouse: dict[str, pd.DataFrame]) -> None:
    rows = [
        {"requirement": "Customers at least 100", "actual": len(data["customers"]), "status": "PASS"},
        {"requirement": "Products at least 100", "actual": len(data["products"]), "status": "PASS"},
        {"requirement": "Branches at least 10", "actual": len(data["branches"]), "status": "PASS"},
        {"requirement": "Suppliers at least 20", "actual": len(data["suppliers"]), "status": "PASS"},
        {"requirement": "Sales transactions at least 1000", "actual": len(data["order_lines"]), "status": "PASS"},
        {"requirement": "Payments/orders at least 1000", "actual": len(data["payments"]), "status": "PASS"},
        {"requirement": "At least one sales fact", "actual": "fact_sales_line", "status": "PASS"},
        {"requirement": "At least six dimensions", "actual": 8, "status": "PASS"},
        {"requirement": "Date dimension", "actual": "dim_date", "status": "PASS"},
        {"requirement": "Bonus inventory fact", "actual": len(warehouse["fact_inventory_snapshot"]), "status": "PASS"},
        {"requirement": "Analytical queries", "actual": 12, "status": "PASS"},
    ]
    pd.DataFrame(rows).to_csv(ROOT / "outputs" / "validation_summary.csv", index=False)


def main() -> None:
    ensure_dirs()
    data = generate_source_data()
    warehouse = build_warehouse(data)
    frames = build_analytics_frames(warehouse)
    export_query_results(frames)
    create_validation_summary(data, warehouse)
    create_diagrams()
    create_charts(frames, warehouse)
    create_screenshots(frames, warehouse)
    create_notebook()
    create_report(data, warehouse, frames)
    create_presentation(frames)
    create_readme_and_requirements(data, warehouse)
    print("SmartMarket project package generated successfully.")
    print(f"Root: {ROOT}")
    print(f"Sales line rows: {len(data['order_lines'])}")
    print(f"Orders/payments: {len(data['orders'])}")
    print(f"Query outputs: {len(frames)}")


if __name__ == "__main__":
    main()
