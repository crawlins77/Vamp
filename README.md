# Vamp

Vamp is a private, browser-only dashboard that looks for foods linked to high blood sugar readings. It is built for people who check blood sugar with finger sticks and do not use a continuous glucose monitor (CGM).

It takes a blood sugar export and a food log, lines each reading up with the meals eaten before it, and shows which foods tend to come before spikes.

## What it does

- **Reads blood sugar exports** from mySugr (CSV or PDF). mmol/L values are converted to mg/dL.
- **Reads food logs** from MacroFactor (XLSX or CSV) and from other food apps that export CSV: Cronometer, MyFitnessPal and Lose It!. Each export is detected automatically.
- **Groups food into meals** (items eaten within 20 minutes of each other) and works out which meals came before each reading.
- **Flags spikes** above a limit you choose (default 180 mg/dL), and sorts them into tiers: high, medium (above 140) and low (below 70).
- **Shows a timeline** of readings and meals, and a scatter chart of carbs eaten against the reading that followed.
- **Ranks foods** by how often they appear before a spike, with their average reading and carbs.
- **Notifications drawer** with spike summaries, mark-as-read and dismiss.
- **Stacked cards** for readings between 140 and 180 (yellow) and above the spike limit (red). Each stack can be expanded to show every card, and collapsed again with a badge.

## Privacy

Vamp is a single HTML page. It reads your files in the browser and does not upload them anywhere. Nothing is saved between visits, apart from a few notification settings in the browser's local storage.

Do not commit real health data to this repo. Use the synthetic files in `synthetic/` for testing.

## Files

| File | What it is |
| --- | --- |
| `index.html` | The dashboard. Open it in a browser. It loads two libraries from cdnjs: SheetJS (xlsx) and GSAP. |
| `wireframe.html` | An early low-fidelity layout. Kept for reference. |
| `generate_synthetic.py` | Creates made-up blood sugar and food data, with planted high-glucose meals, for testing. Needs Python and openpyxl. |
| `synthetic/` | Sample exports made by the generator: mySugr CSV, and MacroFactor, Cronometer, MyFitnessPal and Lose It! food exports. |

## Running it

1. Open `index.html` in a modern browser.
2. Upload a blood sugar export and a food log, or use the built-in samples.
3. Adjust the spike limit if you want to.

To make new test data:

```
python3 generate_synthetic.py
```

## Status

- Tested with a simulated browser (jsdom). That run covers parsing, the drawer and the stacks.
- Not yet checked in a real browser, and the mySugr PDF reader is untested.
- The Cronometer, MyFitnessPal and Lose It! column names come from memory and still need checking against real exports.

## Licence

MIT. See [LICENSE](LICENSE).
