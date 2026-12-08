from collections import Counter, defaultdict
from decimal import Decimal
from pathlib import Path
from statistics import mean

from openpyxl import load_workbook


def number(value):
    return Decimal(str(value)).quantize(Decimal("0.01"))


def most_frequent(values):
    counts = Counter(values)
    return min(counts, key=lambda value: (-counts[value], value))


def main():
    path = Path(__file__).with_name("Excel with copilot (Answer Sheet).xlsx")
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        data = workbook["DATA SET TABLE"].iter_rows(values_only=True)
        headers = next(data)
        rows = [dict(zip(headers, row)) for row in data if row[0]]
    finally:
        workbook.close()

    assert len(rows) == 350
    assert len({row["Order ID"] for row in rows}) == len(rows)
    categories = ("Region", "Category")
    numerics = ("Units Sold", "Unit Price")
    missing = {key: sum(row[key] in (None, "") for row in rows)
               for key in categories + numerics}
    print("Missing values:", missing)
    defaults = {key: most_frequent(row[key] for row in rows if row[key] not in (None, ""))
                for key in categories}
    defaults.update({key: mean(number(row[key]) for row in rows if row[key] not in (None, ""))
                     for key in numerics})
    print("Fill values:", defaults)

    revenues = defaultdict(Decimal)
    profits = defaultdict(list)
    order_totals = {}
    for row in rows:
        region, category = (row[key] if row[key] not in (None, "") else defaults[key]
                            for key in categories)
        units, price = (number(row[key]) if row[key] not in (None, "") else defaults[key]
                        for key in numerics)
        revenue = units * price
        profit = (price - number(row["Unit Cost"])) * units
        order_totals[row["Order ID"]] = revenue
        revenues[category, region] += revenue
        profits[region].append(profit)

    print(f"ORD0123 revenue: {order_totals['ORD0123']:,.2f}")
    region_names = sorted(profits)
    print("Average profit by region:")
    for region in region_names:
        print(f"  {region}: {mean(profits[region]):,.2f}")
    print("Category / " + " / ".join(region_names))
    for category in sorted({key[0] for key in revenues}):
        print(category + " / " + " / ".join(f"{revenues[category, region]:,.2f}" for region in region_names))
    total_revenue = sum(order_totals.values())
    total_profit = sum(sum(values) for values in profits.values())
    assert abs(sum(revenues.values()) - total_revenue) < Decimal("0.000001")
    print(f"Total revenue: {total_revenue:,.2f}")
    print(f"Total profit: {total_profit:,.2f}")
    print(f"Weighted margin: {total_profit / total_revenue:.2%}")


if __name__ == "__main__":
    main()
