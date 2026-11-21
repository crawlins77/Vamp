"""Generate synthetic mySugr and MacroFactor exports for testing the dashboard.

Everything here is made up. The files copy the column layout of the real
exports so the dashboard's parsers can be tested without real health data.

Usage: python3 generate_synthetic.py [output_dir]
Writes:
  <output_dir>/mySugr-synthetic.csv          (mySugr CSV export layout)
  <output_dir>/MacroFactor-synthetic.xlsx    (MacroFactor xlsx: Quick Export + Food Log sheets)
"""
import csv
import math
import os
import random
import sys
from datetime import datetime, timedelta

from openpyxl import Workbook

SEED = 7
START = datetime(2026, 10, 23)
DAYS = 30

# ---------------------------------------------------------------- column layouts
MICROS = ['Alcohol (g)', 'B12, Cobalamin (mcg)', 'B1, Thiamine (mg)', 'B2, Riboflavin (mg)', 'B3, Niacin (mg)',
          'B5, Pantothenic Acid (mg)', 'B6, Pyridoxine (mg)', 'Caffeine (mg)', 'Calcium (mg)', 'Cholesterol (mg)',
          'Choline (mg)', 'Copper (mg)', 'Cysteine (g)', 'Monounsaturated Fat (g)', 'Polyunsaturated Fat (g)',
          'Saturated Fat (g)', 'Trans Fat (g)', 'Fiber (g)', 'Folate (mcg)', 'Histidine (g)', 'Iron (mg)',
          'Isoleucine (g)', 'Leucine (g)', 'Lysine (g)', 'Magnesium (mg)', 'Manganese (mg)', 'Methionine (g)',
          'Omega-3 ALA (g)', 'Omega-3 DHA (g)', 'Omega-3 EPA (g)', 'Omega-3 (g)', 'Omega-6 (g)',
          'Phenylalanine (g)', 'Phosphorus (mg)', 'Potassium (mg)', 'Selenium (mcg)', 'Sodium (mg)', 'Starch (g)',
          'Sugars (g)', 'Sugars Added (g)', 'Threonine (g)', 'Tryptophan (g)', 'Tyrosine (g)', 'Valine (g)',
          'Vitamin A (mcg)', 'Vitamin C (mg)', 'Vitamin D (mcg)', 'Vitamin E (mg)', 'Vitamin K (mcg)', 'Water (g)',
          'Zinc (mg)']
FOOD_LOG_COLS = ['Date', 'Time', 'Food Name', 'Serving Size', 'Serving Qty', 'Serving Weight (g)',
                 'Calories (kcal)', 'Fat (g)', 'Carbs (g)', 'Protein (g)'] + MICROS
QUICK_COLS = ['Date', 'Expenditure', 'Trend Weight (lb)', 'Weight (lb)', 'Calories (kcal)', 'Protein (g)', 'Fat (g)',
              'Carbs (g)', 'Target Calories (kcal)', 'Target Protein (g)', 'Target Fat (g)', 'Target Carbs (g)',
              'Steps'] + MICROS
MYSUGR_COLS = ['Date', 'Time', 'Tags', 'Blood Glucose Measurement (mg/dL)', 'Insulin Injection Units (pen)',
               'Basal Injection Units', 'Insulin Injection Units (pump)', 'Insulin (Meal)', 'Insulin (Correction)',
               'Temporary Basal Percentage', 'Temporary Basal Duration (minutes)',
               'Meal Carbohydrates (Grams, Factor 1)', 'Meal Descriptions', 'Activity Duration (minutes)',
               'Activity Intensity (1: Cozy, 2: Medium, 3: Intense)', 'Activity Description', 'Steps', 'Note',
               'Location', 'Blood Pressure', 'Body Weight (kg)', 'HbA1c (mmol/mol)', 'Ketones', 'Food Type',
               'Medication']

# ---------------------------------------------------------------- food catalog
# name: (serving size, grams, kcal, fat, carbs, protein, fiber, sugars, added sugars, sodium)
FOODS = {
    'Coffee, With Cream': ('cup', 240, 45, 4, 1, 1, 0, 1, 0, 10),
    'Fried Eggs, Whole Egg': ('large', 46, 90, 7, 0.4, 6, 0, 0.2, 0, 95),
    'English Muffin, Whole Wheat': ('whole - 3 1/2" diameter', 66, 134, 1, 27, 6, 4.4, 1, 0.6, 240),
    'Greek Yogurt, Plain Nonfat': ('container', 170, 100, 0.7, 6, 17, 0, 6, 0, 60),
    'Blueberries': ('cup', 148, 84, 0.5, 21, 1, 3.6, 15, 0, 1),
    'Granola': ('1/2 cup', 61, 270, 12, 37, 6, 4, 13, 11, 15),
    'Pancakes, Buttermilk': ('6" pancake', 77, 175, 7, 22, 5, 1, 4, 3, 400),
    'Maple Syrup': ('tbsp', 20, 52, 0, 13.4, 0, 0, 12, 12, 2),
    'Orange Juice': ('cup', 248, 112, 0.5, 26, 2, 0.5, 21, 0, 2),
    'Oatmeal, Cooked': ('cup', 234, 166, 3.6, 28, 6, 4, 0.6, 0, 9),
    'Banana': ('medium', 118, 105, 0.4, 27, 1.3, 3.1, 14, 0, 1),
    'Brown Sugar': ('tsp', 4.6, 17, 0, 4.5, 0, 0, 4.5, 4.5, 1),
    'Bacon, Pan Fried': ('slice', 8, 43, 3.3, 0.1, 3, 0, 0, 0, 137),
    'Avocado': ('1/2 fruit', 68, 114, 10.5, 6, 1.3, 4.6, 0.2, 0, 5),
    'Turkey Sandwich, Wheat Bread': ('sandwich', 180, 330, 10, 34, 24, 4, 5, 3, 1100),
    'Apple': ('medium', 182, 95, 0.3, 25, 0.5, 4.4, 19, 0, 2),
    'Caesar Salad, With Chicken': ('bowl', 300, 420, 26, 14, 34, 3, 3, 1, 900),
    'Burrito Bowl, White Rice and Black Beans': ('bowl', 450, 640, 18, 88, 32, 14, 4, 0, 1300),
    'Pho, Beef With Rice Noodles': ('bowl', 650, 450, 9, 62, 30, 2, 5, 2, 1800),
    'Pizza, Pepperoni': ('slice', 107, 300, 12, 35, 13, 2, 4, 1, 680),
    'Cola': ('12 fl oz can', 368, 140, 0, 39, 0, 0, 39, 39, 45),
    'Salmon, Grilled': ('fillet', 154, 280, 12.5, 0, 39, 0, 0, 0, 90),
    'Broccoli, Roasted': ('cup', 90, 60, 3.5, 6, 2.5, 2.4, 1.5, 0, 35),
    'Quinoa, Cooked': ('cup', 185, 222, 3.6, 39, 8, 5.2, 1.6, 0, 13),
    'Spaghetti With Meat Sauce': ('cup', 250, 330, 10, 44, 16, 3, 7, 3, 600),
    'Garlic Bread': ('slice', 50, 170, 8, 20, 4, 1, 1.5, 1, 270),
    'Chicken Teriyaki': ('cup', 140, 230, 6, 14, 28, 0.5, 11, 10, 1500),
    'White Rice, Cooked': ('cup', 158, 205, 0.4, 45, 4.3, 0.6, 0.1, 0, 2),
    'Sirloin Steak, Grilled': ('6 oz', 170, 340, 15, 0, 48, 0, 0, 0, 110),
    'Side Salad, With Vinaigrette': ('bowl', 120, 90, 7, 6, 1.5, 2, 3, 2, 180),
    'Baked Potato, Plain': ('medium', 173, 161, 0.2, 37, 4.3, 3.8, 2, 0, 17),
    'Vegetable Stir Fry With Tofu': ('cup', 220, 210, 11, 14, 14, 4, 6, 3, 650),
    'Brown Rice, Cooked': ('cup', 195, 218, 1.6, 46, 4.5, 3.5, 0.7, 0, 2),
    'Cheeseburger': ('burger', 220, 540, 28, 40, 30, 2, 8, 5, 1000),
    'French Fries': ('medium order', 117, 365, 17, 48, 4, 4.4, 0.3, 0, 250),
    'Peanut Butter': ('tbsp', 16, 94, 8, 3.5, 3.6, 0.8, 1.5, 1, 70),
    'Chocolate Chip Cookies': ('cookie', 30, 140, 7, 19, 1.5, 0.6, 10, 10, 95),
    'Milk, 2%': ('cup', 244, 122, 4.8, 12, 8, 0, 12, 0, 115),
    'Ice Cream, Vanilla': ('cup', 132, 275, 15, 31, 4.6, 0.9, 28, 22, 106),
    'Almonds': ('1 oz', 28, 164, 14, 6, 6, 3.5, 1.2, 0, 0),
}

# meal templates: (label, [(food, qty)])
BREAKFASTS = [
    ('eggs', [('Coffee, With Cream', 1), ('Fried Eggs, Whole Egg', 2), ('English Muffin, Whole Wheat', 1)]),
    ('yogurt', [('Coffee, With Cream', 1), ('Greek Yogurt, Plain Nonfat', 1), ('Blueberries', 0.5), ('Granola', 0.5)]),
    ('pancakes', [('Coffee, With Cream', 1), ('Pancakes, Buttermilk', 3), ('Maple Syrup', 3), ('Orange Juice', 1)]),
    ('oatmeal', [('Coffee, With Cream', 1), ('Oatmeal, Cooked', 1), ('Banana', 1), ('Brown Sugar', 2)]),
    ('lowcarb', [('Coffee, With Cream', 1), ('Fried Eggs, Whole Egg', 2), ('Bacon, Pan Fried', 3), ('Avocado', 1)]),
]
LUNCHES = [
    ('sandwich', [('Turkey Sandwich, Wheat Bread', 1), ('Apple', 1)]),
    ('salad', [('Caesar Salad, With Chicken', 1)]),
    ('burrito', [('Burrito Bowl, White Rice and Black Beans', 1)]),
    ('pho', [('Pho, Beef With Rice Noodles', 1)]),
    ('pizza', [('Pizza, Pepperoni', 2), ('Cola', 1)]),
]
DINNERS = [
    ('salmon', [('Salmon, Grilled', 1), ('Broccoli, Roasted', 1), ('Quinoa, Cooked', 0.75)]),
    ('spaghetti', [('Spaghetti With Meat Sauce', 2), ('Garlic Bread', 2)]),
    ('teriyaki', [('Chicken Teriyaki', 1.5), ('White Rice, Cooked', 1.5)]),
    ('steak', [('Sirloin Steak, Grilled', 1), ('Side Salad, With Vinaigrette', 1), ('Baked Potato, Plain', 0.5)]),
    ('stirfry', [('Vegetable Stir Fry With Tofu', 1.5), ('Brown Rice, Cooked', 0.75)]),
    ('burger', [('Cheeseburger', 1), ('French Fries', 1), ('Cola', 1)]),
]
SNACKS = [
    ('apple_pb', [('Apple', 1), ('Peanut Butter', 1)]),
    ('cookies', [('Chocolate Chip Cookies', 3), ('Milk, 2%', 1)]),
    ('icecream', [('Ice Cream, Vanilla', 1.5)]),
    ('almonds', [('Almonds', 1)]),
]

# Planted examples: these meals are always followed by an after-meal reading,
# and the glucose model makes them spike. (day index, slot, template label)
PLANTED = {
    (2, 'breakfast'): 'pancakes', (2, 'dinner'): 'salmon',
    (4, 'lunch'): 'pizza',
    (6, 'dinner'): 'spaghetti',
    (9, 'dinner'): 'teriyaki',
    (11, 'breakfast'): 'pancakes',
    (13, 'dinner'): 'burger',
    (15, 'snack'): 'icecream',
    (16, 'lunch'): 'pizza',
    (18, 'dinner'): 'spaghetti',
    (19, 'breakfast'): 'oatmeal',
}
SPIKE_LABELS = {'pancakes', 'pizza', 'spaghetti', 'teriyaki', 'burger', 'icecream'}


def meal_totals(items):
    t = {'kcal': 0, 'fat': 0, 'carbs': 0, 'protein': 0, 'fiber': 0, 'sugars': 0}
    for food, qty in items:
        _, _, kcal, fat, carbs, protein, fiber, sugars, _, _ = FOODS[food]
        t['kcal'] += kcal * qty; t['fat'] += fat * qty; t['carbs'] += carbs * qty
        t['protein'] += protein * qty; t['fiber'] += fiber * qty; t['sugars'] += sugars * qty
    return t


def response_amplitude(tot):
    """Peak mg/dL rise for a meal: driven by net carbs, faster for sugars, blunted by fat and fiber."""
    net = max(tot['carbs'] - tot['fiber'], 0)
    sugar_boost = 1 + 0.35 * (tot['sugars'] / max(tot['carbs'], 1))
    blunt = 1 / (1 + tot['fat'] / 90)
    return 1.15 * net * sugar_boost * blunt


def curve(minutes):
    """Shape of a meal response: rises, peaks near 60 min, fades by about 3.5 hours."""
    if minutes <= 0:
        return 0.0
    tau = 60.0
    return (minutes / tau) * math.exp(1 - minutes / tau)


def main(out_dir):
    rng = random.Random(SEED)
    os.makedirs(out_dir, exist_ok=True)
    meals = []  # (datetime, slot, label, items, totals)

    for d in range(DAYS):
        day = START + timedelta(days=d)
        slots = [('breakfast', 7 * 60 + rng.randint(10, 75), BREAKFASTS),
                 ('lunch', 12 * 60 + rng.randint(0, 70), LUNCHES),
                 ('dinner', 18 * 60 + 25 + rng.randint(0, 80), DINNERS)]
        if rng.random() < 0.55 or (d, 'snack') in PLANTED:
            slots.append(('snack', 20 * 60 + 30 + rng.randint(0, 50), SNACKS))
        for slot, minute, options in slots:
            label = PLANTED.get((d, slot))
            if label is None:
                # keep the random days mostly moderate so planted spikes stand out
                pool = [o for o in options if o[0] not in SPIKE_LABELS] if rng.random() < 0.8 else options
                label, items = rng.choice(pool)
            items = dict(options)[label]
            when = day + timedelta(minutes=minute)
            meals.append((when, slot, label, items, meal_totals(items)))

    def glucose_at(t, baseline):
        g = baseline
        for when, _, _, _, tot in meals:
            mins = (t - when).total_seconds() / 60
            if 0 < mins < 300:
                g += response_amplitude(tot) * curve(mins)
        return g

    # ---- readings
    readings = []  # (datetime, mg/dL, tag, note)
    notes_pool = ['Walked 30 min after', 'Busy day at work', 'Had a headache']
    for d in range(DAYS):
        day = START + timedelta(days=d)
        baseline = 104 + rng.uniform(-5, 7)
        fasting_t = day + timedelta(minutes=6 * 60 + 40 + rng.randint(0, 35))
        note = ''
        bump = 0
        if d == 8:  # a high with no food before it: poor sleep
            bump, note = 82, 'Slept poorly, about 4 hours'
        readings.append((fasting_t, glucose_at(fasting_t, baseline) + bump + rng.uniform(-6, 6), 'Fasting', note))

        todays = [m for m in meals if m[0].date() == day.date()]
        for when, slot, label, items, tot in todays:
            planted = (d, slot) in PLANTED
            if planted or rng.random() < 0.35:
                after = when + timedelta(minutes=rng.randint(55, 115))
                note = rng.choice(notes_pool) if rng.random() < 0.2 else ''
                readings.append((after, glucose_at(after, baseline) + rng.uniform(-8, 8), 'After meal', note))
            if slot == 'dinner' and rng.random() < 0.3:
                before = when - timedelta(minutes=rng.randint(5, 20))
                readings.append((before, glucose_at(before, baseline) + rng.uniform(-6, 6), 'Before meal', ''))
        if rng.random() < 0.5:
            bed = day + timedelta(minutes=22 * 60 + 15 + rng.randint(0, 50))
            readings.append((bed, glucose_at(bed, baseline) + rng.uniform(-6, 6), 'Bedtime', ''))

    readings.sort(key=lambda r: r[0])

    # ---- mySugr CSV
    with open(os.path.join(out_dir, 'mySugr-synthetic.csv'), 'w', newline='') as f:
        w = csv.writer(f, quoting=csv.QUOTE_ALL)
        w.writerow(MYSUGR_COLS)
        for t, mg, tag, note in readings:
            row = {c: '' for c in MYSUGR_COLS}
            row['Date'] = t.strftime('%b %-d, %Y')
            row['Time'] = t.strftime('%-I:%M:%S %p')
            row['Tags'] = tag
            row['Blood Glucose Measurement (mg/dL)'] = str(int(round(mg)))
            row['Note'] = note
            w.writerow([row[c] for c in MYSUGR_COLS])

    # ---- MacroFactor xlsx
    wb = Workbook()
    qs = wb.active
    qs.title = 'Quick Export'
    qs.append(QUICK_COLS)
    fl = wb.create_sheet('Food Log')
    fl.append(FOOD_LOG_COLS)
    weight = 214.0
    for d in range(DAYS):
        day = START + timedelta(days=d)
        todays = sorted([m for m in meals if m[0].date() == day.date()], key=lambda m: m[0])
        totals = {'kcal': 0, 'fat': 0, 'carbs': 0, 'protein': 0, 'fiber': 0, 'sugars': 0}
        for when, _, _, items, tot in todays:
            for k in totals:
                totals[k] += tot[k]
            for food, qty in items:
                size, grams, kcal, fat, carbs, protein, fiber, sugars, added, sodium = FOODS[food]
                row = {c: None for c in FOOD_LOG_COLS}
                row.update({
                    'Date': when.strftime('%Y-%m-%d'), 'Time': when.strftime('%H:%M'), 'Food Name': food,
                    'Serving Size': size, 'Serving Qty': qty, 'Serving Weight (g)': grams,
                    'Calories (kcal)': round(kcal * qty), 'Fat (g)': round(fat * qty, 1),
                    'Carbs (g)': round(carbs * qty, 1), 'Protein (g)': round(protein * qty, 1),
                    'Fiber (g)': round(fiber * qty, 1), 'Sugars (g)': round(sugars * qty, 1),
                    'Sugars Added (g)': round(added * qty, 1), 'Sodium (mg)': round(sodium * qty, 1),
                })
                fl.append([row[c] for c in FOOD_LOG_COLS])
        weight += rng.uniform(-0.5, 0.4)
        q = {c: None for c in QUICK_COLS}
        q.update({'Date': day, 'Expenditure': 2230 + rng.randint(-20, 20), 'Trend Weight (lb)': round(weight, 2),
                  'Calories (kcal)': round(totals['kcal']), 'Protein (g)': round(totals['protein']),
                  'Fat (g)': round(totals['fat']), 'Carbs (g)': round(totals['carbs']),
                  'Target Calories (kcal)': 1817, 'Target Protein (g)': 114, 'Target Fat (g)': 68,
                  'Target Carbs (g)': 187, 'Steps': rng.randint(3500, 11000),
                  'Fiber (g)': round(totals['fiber'], 1), 'Sugars (g)': round(totals['sugars'], 1)})
        qs.append([q[c] for c in QUICK_COLS])
    wb.save(os.path.join(out_dir, 'MacroFactor-synthetic.xlsx'))
    write_other_apps(out_dir, meals)

    highs = sum(1 for r in readings if r[1] > 180)
    print(f'{len(readings)} readings ({highs} over 180), {len(meals)} meals, '
          f'{START:%b %d} to {START + timedelta(days=DAYS - 1):%b %d %Y}')


SLOT_NAMES = {'breakfast': 'Breakfast', 'lunch': 'Lunch', 'dinner': 'Dinner', 'snack': 'Snacks'}


def food_numbers(food, qty):
    size, grams, kcal, fat, carbs, protein, fiber, sugars, added, sodium = FOODS[food]
    return {'size': size, 'grams': grams * qty, 'kcal': kcal * qty, 'fat': fat * qty, 'carbs': carbs * qty,
            'protein': protein * qty, 'fiber': fiber * qty, 'sugars': sugars * qty, 'sodium': sodium * qty}


def write_other_apps(out_dir, meals):
    """The same synthetic meals in the export layouts of other food trackers (best-known layouts)."""
    # Cronometer: servings export, one row per food, with an optional logged time
    with open(os.path.join(out_dir, 'Cronometer-synthetic.csv'), 'w', newline='') as f:
        w = csv.writer(f)
        w.writerow(['Day', 'Time', 'Group', 'Food Name', 'Amount', 'Energy (kcal)', 'Carbs (g)', 'Fiber (g)',
                    'Net Carbs (g)', 'Sugars (g)', 'Fat (g)', 'Protein (g)', 'Sodium (mg)', 'Category'])
        for when, slot, _, items, _ in meals:
            for food, qty in items:
                n = food_numbers(food, qty)
                w.writerow([when.strftime('%Y-%m-%d'), when.strftime('%-I:%M %p'), SLOT_NAMES[slot], food,
                            f"{qty:g} {n['size']}", round(n['kcal'], 1), round(n['carbs'], 1), round(n['fiber'], 1),
                            round(n['carbs'] - n['fiber'], 1), round(n['sugars'], 1), round(n['fat'], 1),
                            round(n['protein'], 1), round(n['sodium'], 1), ''])
    # MyFitnessPal: nutrition summary export, one row per meal with totals and no food names or times
    with open(os.path.join(out_dir, 'MyFitnessPal-synthetic.csv'), 'w', newline='') as f:
        w = csv.writer(f)
        w.writerow(['Date', 'Meal', 'Calories', 'Fat (g)', 'Saturated Fat', 'Polyunsaturated Fat',
                    'Monounsaturated Fat', 'Trans Fat', 'Cholesterol', 'Sodium (mg)', 'Potassium',
                    'Carbohydrates (g)', 'Fiber', 'Sugar', 'Protein (g)', 'Vitamin A', 'Vitamin C', 'Calcium',
                    'Iron', 'Note'])
        for when, slot, _, items, _ in meals:
            t = {k: sum(food_numbers(fd, q)[k] for fd, q in items) for k in ('kcal', 'fat', 'sodium', 'carbs', 'fiber', 'sugars', 'protein')}
            w.writerow([when.strftime('%Y-%m-%d'), SLOT_NAMES[slot], round(t['kcal']), round(t['fat'], 1), '', '', '', '',
                        '', round(t['sodium']), '', round(t['carbs'], 1), round(t['fiber'], 1), round(t['sugars'], 1),
                        round(t['protein'], 1), '', '', '', '', ''])
    # Lose It!: food log export, one row per food, grouped by meal type, no times
    with open(os.path.join(out_dir, 'LoseIt-synthetic.csv'), 'w', newline='') as f:
        w = csv.writer(f)
        w.writerow(['Date', 'Name', 'Type', 'Quantity', 'Units', 'Calories', 'Fat (g)', 'Protein (g)',
                    'Carbohydrates (g)', 'Saturated Fat (g)', 'Sugars (g)', 'Fiber (g)', 'Cholesterol (mg)',
                    'Sodium (mg)'])
        for when, slot, _, items, _ in meals:
            for food, qty in items:
                n = food_numbers(food, qty)
                w.writerow([when.strftime('%m/%d/%Y'), food, SLOT_NAMES[slot], f'{qty:g}', n['size'], round(n['kcal']),
                            round(n['fat'], 1), round(n['protein'], 1), round(n['carbs'], 1), '', round(n['sugars'], 1),
                            round(n['fiber'], 1), '', round(n['sodium'])])


if __name__ == '__main__':
    main(sys.argv[1] if len(sys.argv) > 1 else os.path.join(os.path.dirname(os.path.abspath(__file__)), 'synthetic'))
