"""Creates fictional orders for the fictional company "Northfield Trading"."""
import csv, random, datetime as dt
from pathlib import Path
random.seed(2026); D = Path(__file__).parent / "data"; D.mkdir(exist_ok=True)
PRODUCTS = [  # name, category, price, unit cost, popularity
    ("Steel Water Bottle", "Kitchen", 18.0, 9.2, 10), ("Bamboo Cutting Board", "Kitchen", 24.0, 12.9, 6),
    ("Glass Food Container Set", "Kitchen", 32.0, 18.4, 7), ("LED Desk Lamp", "Home", 39.0, 21.5, 7),
    ("Cotton Throw Blanket", "Home", 45.0, 26.0, 5), ("Wall Clock", "Home", 28.0, 15.1, 4),
    ("Laptop Stand", "Office", 36.0, 19.0, 9), ("Notebook Pack of 5", "Office", 14.0, 6.1, 11),
    ("Desk Organizer", "Office", 22.0, 11.4, 6), ("Canvas Tote Bag", "Travel", 16.0, 7.3, 9),
    ("Packing Cube Set", "Travel", 29.0, 14.8, 5), ("Travel Backpack", "Travel", 64.0, 37.5, 5)]
REGIONS = [("North", 30), ("South", 22), ("East", 28), ("West", 20)]
PEOPLE = {"North": ["A. Carter", "J. Mills"], "South": ["R. Stone"], "East": ["L. Brooks", "J. Mills"], "West": ["T. Hayes"]}
SEASON = {12: 1.30, 1: .82, 2: .85, 3: .95, 4: 1.0, 5: 1.02, 6: .98, 7: .93, 8: 1.05, 9: 1.08, 10: 1.12, 11: 1.34}

if __name__ == "__main__":
    rows = []; day = dt.date(2025, 12, 1); k = 0
    while day < dt.date(2026, 12, 1):
        trend = 1 + 0.22 * k / 365; n = random.gauss(4.0 * SEASON[day.month] * trend * (0.6 if day.weekday() == 6 else 1.05), 1.2)
        for _ in range(max(0, round(n))):
            p = random.choices(PRODUCTS, [q[4] * (1.6 if q[1] == "Travel" and day.month in (6, 7) else 1) for q in PRODUCTS])[0]
            r = random.choices([a for a, _ in REGIONS], [b for _, b in REGIONS])[0]
            rows.append([day.isoformat(), p[0], p[1], r, random.choice(PEOPLE[r]), random.choices([2, 4, 6, 10, 15, 24], [14, 24, 25, 20, 11, 6])[0],
                         p[2], random.choices([0, .05, .10, .15], [62, 20, 13, 5])[0], p[3]])
        day += dt.timedelta(1); k += 1
    with open(D / "orders.csv", "w", newline="", encoding="utf8") as f:
        w = csv.writer(f); w.writerow("order_id,date,product,category,region,salesperson,qty,unit_price,discount,unit_cost".split(","))
        for i, r in enumerate(rows, 1): w.writerow([f"NT-{10000+i}"] + r)
    print(len(rows), "orders")
