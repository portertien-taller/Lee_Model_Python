# Lee Model Python Port + Streamlit Frontend

`lee_model.py` is a validated, standalone Python port of the Excel/VBA Lee-model
DPF simulator (`radpf005` in RADPFV5.16, Xenon-only path). It has no Excel/COM
dependency, so it can be called directly from Python, including from
optimizers.

Validated against live Excel output at three independent design points:
matched to 5-6 significant figures at one, 10+ significant figures at another,
and correctly reproduced the "transit too slow" abort at a third. See the
module docstring and inline `QUIRK`/`BUG` comments in `lee_model.py` for full
details on what was preserved from the original VBA and what was fixed.

## Setup

```bash
pip install -r requirements.txt
```

## Run the app

```bash
streamlit run app.py
```

Two tabs:

- **Single Point** - input panel for all design dimensions (a, b/a, z0, r0,
  V0, C0, L0, P0) and calibration constants (massf/CURRF/massfr/currfr),
  a Run button, a row-17-style summary panel, and Fig 1-8 equivalent charts
  (current/voltage, axial trajectory, radial trajectories, radial speeds,
  plasma temperature, instantaneous radiated powers, cumulative energies,
  full-run overview).
- **Optuna Sweep** - runs a real TPE-based optimizer directly against
  `lee_model.py` to search for EUV-productive designs. Set search ranges for
  the design dimensions, pick an objective (Q_EUV, EUV efficiency, or
  Ipinch), and run up to ~2000 trials.

## Using the engine directly (e.g. in your own scripts)

```python
from lee_model import run_lee_xe

result = run_lee_xe(
    aCm=3.2626, baRatio=3.4, z0Cm=2.3168, p0Torr=6.25, v0kV=31.375,
    c0uF=60.0, l0nH=110.0, r0Mohm=2.3,
    fm=0.0635, fc=0.7, fmr=0.16, fcr=0.7,
    mw=131.0, zn=54.0, dissociation=1.0,
)
print(result["status"], result["ipeak"], result["qeuv_J"])
```
