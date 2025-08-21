import numpy as np
import dash
from dash import dcc, html
import plotly.graph_objects as go
from plot_config import modebar_config

# Generate synthetic 20k rows per trace
N = 20000
x = np.linspace(0, 100, N)

def make_trace(seed: int, name: str, color: str) -> go.Scattergl:
    rng = np.random.default_rng(seed)
    y = np.sin(x / 6.0) + 0.2 * rng.standard_normal(N)
    return go.Scattergl(
        x=x,
        y=y,
        mode="lines",
        name=name,
        line=dict(color=color, width=2),
        uid=name,  # stable uid for restyling
    )

fig = go.Figure()
fig.add_traces([
    make_trace(0, "trace_A", "#1f77b4"),
    make_trace(1, "trace_B", "#ff7f0e"),
    make_trace(2, "trace_C", "#2ca02c"),
])
fig.update_layout(
    template="plotly_white",
    hovermode="x unified",
    uirevision="keep",
    xaxis=dict(title="X", rangeslider=dict(visible=True)),
    yaxis=dict(title="Y"),
)

app = dash.Dash(__name__)
app.layout = html.Div([
    html.H3("Synthetic 20k-point Scattergl Performance Test"),
    dcc.Graph(figure=fig, config=modebar_config(filename_prefix="synthetic-20k-test")),
])

if __name__ == "__main__":
    app.run_server(debug=True)

