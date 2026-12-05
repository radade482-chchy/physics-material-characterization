#!/usr/bin/env python3
"""Weather data visualization script.

This script generates a multi‑panel figure showing wind, precipitation,
temperature, histograms by weather type, and a summary table.
It uses a synthetic dataset for demonstration – replace the generated
DataFrame with your real ``weather_data_100``.
"""

import matplotlib.pyplot as plt
import pandas as pd
import numpy as np
from matplotlib import table as tbl  # ✅ correct table import

# ---------------------------------------------------------------------------
# Example data (replace with your actual weather_data_100 DataFrame)
# ---------------------------------------------------------------------------
np.random.seed(0)
dates = pd.date_range('2025-01-01', periods=100)
weather_data_100 = pd.DataFrame({
    "date": dates,
    "wind": np.random.uniform(0, 10, size=100),
    "precipitation": np.random.uniform(0, 20, size=100),
    "temp_max": np.random.uniform(25, 35, size=100),
    "temp_min": np.random.uniform(15, 25, size=100),
    "weather": np.random.choice(["sunny", "rain", "cloudy"], size=100),
})

# ---------------------------------------------------------------------------
# Helper variables
# ---------------------------------------------------------------------------
weather_types = weather_data_100["weather"].unique()
# Dummy table data – replace with your own summary values if needed
table_data = np.random.randint(0, 100, size=(3, 3))
row_labels = ["Jan", "Feb", "Mar"]
col_labels = ["Avg Temp", "Rainfall", "Wind"]

# ---------------------------------------------------------------------------
# Figure layout (8×5 grid) – each subplot is addressed via ``subplot2grid``
# ---------------------------------------------------------------------------
fig = plt.figure(figsize=(20, 15))
ax_wind = plt.subplot2grid((8, 5), (2, 0), rowspan=2, colspan=3)
ax_prec = plt.subplot2grid((8, 5), (4, 0), rowspan=2, colspan=3)
ax_temp = plt.subplot2grid((8, 5), (6, 0), rowspan=2, colspan=3)
ax_prec_hist = plt.subplot2grid((8, 5), (2, 3), rowspan=1, colspan=1)
ax_wind_hist = plt.subplot2grid((8, 5), (2, 4), rowspan=1, colspan=1)
ax_table = plt.subplot2grid((8, 5), (6, 3), rowspan=2, colspan=2)

# ---------------------------------------------------------------------------
# Line / scatter plots
# ---------------------------------------------------------------------------
ax_wind.plot("date", "wind", data=weather_data_100, color="tab:blue")
ax_wind.set_title("Wind by date")
ax_wind.tick_params(labelbottom=False)  # hide x‑axis labels – shared x‑axis later

ax_prec.plot("date", "precipitation", data=weather_data_100, color="tab:green")
ax_prec.set_title("Precipitation by date")
ax_prec.tick_params(labelbottom=False)

ax_temp.scatter("date", "temp_max", data=weather_data_100, label="Temp max", s=10, color="tab:red")
ax_temp.scatter("date", "temp_min", data=weather_data_100, label="Temp min", s=10, color="tab:orange")
ax_temp.set_title("Temperature range")
ax_temp.legend()
ax_temp.tick_params(labelbottom=False)

# ---------------------------------------------------------------------------
# Histograms stacked by weather type
# ---------------------------------------------------------------------------
precip_by_weather = [
    weather_data_100[weather_data_100["weather"] == w]["precipitation"]
    for w in weather_types
]
ax_prec_hist.hist(precip_by_weather, stacked=True, label=weather_types, bins=15)
ax_prec_hist.set_title("Precipitation by Weather")
ax_prec_hist.legend(fontsize="small")

wind_by_weather = [
    weather_data_100[weather_data_100["weather"] == w]["wind"]
    for w in weather_types
]
ax_wind_hist.hist(wind_by_weather, stacked=True, label=weather_types, bins=15)
ax_wind_hist.set_title("Wind by Weather")
ax_wind_hist.legend(fontsize="small")

# ---------------------------------------------------------------------------
# Summary table
# ---------------------------------------------------------------------------
the_table = tbl.table(
    ax_table,
    cellText=table_data,
    rowLabels=row_labels,
    colLabels=col_labels,
    loc="center",
    cellLoc="center",
)
ax_table.axis("off")  # hide axes – the table provides its own grid

# ---------------------------------------------------------------------------
# Save / show figure
# ---------------------------------------------------------------------------
output_path = "graph.png"
fig.savefig(output_path, dpi=300, bbox_inches="tight")
print(f"Figure saved to {output_path}")
plt.show()
