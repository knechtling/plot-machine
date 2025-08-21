# plot_config.py
import plotly.io as pio


def modebar_config(filename_prefix="plot", width: int = 1920, height: int = 1080, scale: float = 2.0):
    return {
        "displaylogo": False,
        "toImageButtonOptions": {      # default CTRL-S / camera button → Hi-Res PNG
            "format": "png",
            "filename": filename_prefix,
            "height": int(height),
            "width": int(width),
            "scale": float(scale)       # pixel density multiplier
        },
        "modeBarButtonsToRemove": [],   # keep built-in toImage button
    }

