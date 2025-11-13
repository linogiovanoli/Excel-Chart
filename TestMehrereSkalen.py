import streamlit as st
import plotly.graph_objects as go
import pandas as pd
import numpy as np

# Beispiel-Daten
np.random.seed(42)
time = pd.date_range("2025-01-01", periods=50, freq="D")

y1a = np.random.normal(10, 2, 50)
y1b = np.random.normal(1000, 300, 50)
y1c = np.random.normal(0.5, 0.1, 50)
y2 = np.random.normal(30, 5, 50)

fig = go.Figure()

# Linke Skalen (Y1)
fig.add_trace(go.Scatter(x=time, y=y1a, name="Sensor A", yaxis="y1"))
fig.add_trace(go.Scatter(x=time, y=y1b, name="Sensor B", yaxis="y2"))
fig.add_trace(go.Scatter(x=time, y=y1c, name="Sensor C", yaxis="y3"))

# Rechte Skala (Y2)
fig.add_trace(go.Scatter(x=time, y=y2, name="Referenz", yaxis="y4", line=dict(dash='dot', color='black')))

# Achsen definieren
fig.update_layout(
    xaxis=dict(domain=[0.1, 0.85]),  # Platz für Achsen
    yaxis=dict(title="Sensor A", position=0.05),
    yaxis2=dict(title="Sensor B", anchor="free", overlaying="y", position=0.15),
    yaxis3=dict(title="Sensor C", anchor="free", overlaying="y", position=0.25),
    yaxis4=dict(title="Referenz", anchor="x", overlaying="y", side="right", position=0.95),
    title="Mehrere Y-Achsen mit Zeitachse",
    legend=dict(x=0.5, y=-0.2, orientation="h"),
)

st.plotly_chart(fig, use_container_width=True)
