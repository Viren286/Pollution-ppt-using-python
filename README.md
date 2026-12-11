# Pollution Presentation Generator

A Python script that builds a complete, themed PowerPoint deck on pollution: charts, stat boxes and all.

## Run it

```bash
pip install -r requirements.txt
python Final.py
```

It draws four charts with matplotlib/seaborn (pollution types, a pollution index trend, a regional comparison and a source breakdown) and saves them in a `charts/` folder next to the script. It then assembles the slides with `python-pptx` and saves **`Pollution_Presentation.pptx` in your Downloads folder**. An example output is included as `Pollution Presentation.pptx`.

## Customising

- **Colours:** edit the theme constants at the top of `Final.py` (`BG_DARK`, `TEAL`, `GOLD`, …) and `CHART_COLORS`.
- **Chart data:** the numbers used for the charts are illustrative values written into the script, not a cited dataset. Swap in real figures (for example from WHO or CPCB air-quality data) before using the deck for anything factual.
