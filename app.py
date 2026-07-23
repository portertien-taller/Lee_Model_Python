"""
Streamlit front end for lee_model.py (validated Python port of the RADPFV5.16
Excel/VBA Lee-model DPF simulator, Xenon-only path).

Two tabs:
  1. Single Point   - mirrors the Excel sheet: input panel for all design
                      dimensions + calibration constants, a run button, a
                      row-17-style summary panel, and Fig 1-8 equivalent
                      charts (current/voltage, axial trajectory, radial
                      trajectories, radial speeds, plasma temperature,
                      instantaneous radiated powers, cumulative energies).
  2. Optuna Sweep   - runs a real optimizer (TPE by default) directly against
                      the pure-Python physics engine (no Excel/COM needed) to
                      search for EUV-productive designs.

Run with:  streamlit run app.py
"""

import streamlit as st
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import pandas as pd

from lee_model import run_lee_xe

st.set_page_config(page_title="Lee Model DPF Simulator", layout="wide")

# Defaults = the real, live-Excel-sheet calibration/geometry confirmed during
# validation (test point 1: matched Excel to 5-6 significant figures).
DEFAULTS = dict(
    aCm=3.2626, baRatio=3.4, z0Cm=2.3168, p0Torr=6.25, v0kV=31.375,
    c0uF=60.0, l0nH=110.0, r0Mohm=2.3,
    fm=0.0635, fc=0.7, fmr=0.16, fcr=0.7,
    mw=131.0, zn=54.0, dissociation=1.0,
)

st.title("Lee Model DPF Simulator (Xenon)")
st.caption(
    "Python port of RADPFV5.16's radpf005 macro. Validated against live Excel "
    "output to 5-10+ significant figures at multiple design points. "
    "No Excel/COM dependency."
)

tab_single, tab_sweep = st.tabs(["Single Point", "Optuna Sweep"])

# =============================================================================
# TAB 1: SINGLE POINT
# =============================================================================
with tab_single:
    st.sidebar.header("Design Inputs")
    st.sidebar.subheader("Geometry")
    aCm = st.sidebar.number_input("Anode radius a (cm)", value=DEFAULTS["aCm"], format="%.4f")
    baRatio = st.sidebar.number_input("b/a ratio (cathode/anode)", value=DEFAULTS["baRatio"], format="%.4f")
    z0Cm = st.sidebar.number_input("Anode length z0 (cm)", value=DEFAULTS["z0Cm"], format="%.4f")
    r0Mohm = st.sidebar.number_input("Stray resistance r0 (mOhm)", value=DEFAULTS["r0Mohm"], format="%.4f")

    st.sidebar.subheader("Electrical")
    v0kV = st.sidebar.number_input("Charge voltage V0 (kV)", value=DEFAULTS["v0kV"], format="%.4f")
    c0uF = st.sidebar.number_input("Bank capacitance C0 (uF)", value=DEFAULTS["c0uF"], format="%.4f")
    l0nH = st.sidebar.number_input("Stray inductance L0 (nH)", value=DEFAULTS["l0nH"], format="%.4f")

    st.sidebar.subheader("Gas Fill")
    p0Torr = st.sidebar.number_input("Fill pressure P0 (Torr)", value=DEFAULTS["p0Torr"], format="%.4f")
    mw = st.sidebar.number_input("Molecular weight (Xe=131)", value=DEFAULTS["mw"], format="%.2f")
    zn = st.sidebar.number_input("Atomic number Z (Xe=54)", value=DEFAULTS["zn"], format="%.2f")
    dissociation = st.sidebar.number_input("Dissociation number", value=DEFAULTS["dissociation"], format="%.2f")

    st.sidebar.subheader("Calibration constants")
    fm = st.sidebar.number_input("massf (axial mass factor)", value=DEFAULTS["fm"], format="%.4f")
    fc = st.sidebar.number_input("CURRF (axial current factor)", value=DEFAULTS["fc"], format="%.4f")
    fmr = st.sidebar.number_input("massfr (radial mass factor)", value=DEFAULTS["fmr"], format="%.4f")
    fcr = st.sidebar.number_input("currfr (radial current factor)", value=DEFAULTS["fcr"], format="%.4f")

    run_clicked = st.button("Run", type="primary")

    if "result" not in st.session_state:
        st.session_state.result = None

    if run_clicked:
        st.session_state.result = run_lee_xe(
            aCm=aCm, baRatio=baRatio, z0Cm=z0Cm, p0Torr=p0Torr, v0kV=v0kV,
            c0uF=c0uF, l0nH=l0nH, r0Mohm=r0Mohm,
            fm=fm, fc=fc, fmr=fmr, fcr=fcr,
            mw=mw, zn=zn, dissociation=dissociation, record_series=True,
        )

    r = st.session_state.result
    if r is None:
        st.info("Set your design inputs in the sidebar and click Run.")
    else:
        status = r["status"]
        if status == "OK":
            st.success(f"Status: {status}")
        elif status.startswith("SKIP"):
            st.warning(f"Status: {status}")
        else:
            st.error(f"Status: {status}")

        # ---- Row-17-style summary panel ----
        st.subheader("Summary (row-17 equivalent)")
        cols = st.columns(6)
        cols[0].metric("Ipeak (kA)", f"{r['ipeak']:.2f}")
        cols[1].metric("Ipinch (kA)", f"{r['ipinch']:.2f}")
        cols[2].metric("Tpinch min (MK)", f"{r['tpinchmin_MK']:.3f}")
        cols[3].metric("Tpinch max (MK)", f"{r['tpinch_MK']:.3f}")
        cols[4].metric("Pinch duration (ns)", f"{r['tdur_ns']:.2f}")
        cols[5].metric("Speed factor SF", f"{r['sf']:.3f}")
        cols2 = st.columns(6)
        cols2[0].metric("a_min (cm)", f"{r['amin_cm']:.4f}")
        cols2[1].metric("z_max (cm)", f"{r['zmax_cm']:.4f}")
        cols2[2].metric("Q_line (J)", f"{r['qln_J']:.2f}")
        cols2[3].metric("Q_EUV (J)", f"{r['qeuv_J']:.2f}")
        cols2[4].metric("E0 stored (J)", f"{r['e0_J']:.1f}")
        if r['e0_J'] > 0:
            cols2[5].metric("EUV efficiency", f"{100*r['qeuv_J']/r['e0_J']:.3f}%")

        s = r.get("series")
        if s is not None:
            st.subheader("Charts (Fig 1-8 equivalent)")

            def concat(field, phases):
                out = []
                for p in phases:
                    out.extend(s[p].get(field, []))
                return out

            all_phases = ["phase1", "phase2", "phase3", "phase4", "phase5"]

            # Fig 1: Current & Voltage vs time, full run
            t_all = concat("t_us", all_phases)
            i_all = concat("i_kA", all_phases)
            v_all = concat("v_kV", all_phases)
            fig1 = make_subplots(specs=[[{"secondary_y": True}]])
            fig1.add_trace(go.Scatter(x=t_all, y=i_all, name="Current (kA)", line=dict(color="royalblue")), secondary_y=False)
            fig1.add_trace(go.Scatter(x=t_all, y=v_all, name="Voltage (kV)", line=dict(color="firebrick")), secondary_y=True)
            fig1.update_layout(title="Fig 1: Discharge Current & Voltage vs Time", xaxis_title="t (us)")
            fig1.update_yaxes(title_text="Current (kA)", secondary_y=False)
            fig1.update_yaxes(title_text="Voltage (kV)", secondary_y=True)
            st.plotly_chart(fig1, use_container_width=True)

            c1, c2 = st.columns(2)
            with c1:
                # Fig 2: Axial trajectory (phase1 + phase5)
                fig2 = go.Figure()
                fig2.add_trace(go.Scatter(x=s["phase1"]["t_us"], y=s["phase1"]["z_cm"], name="axial z (cm), rundown"))
                if s["phase5"]["t_us"]:
                    fig2.add_trace(go.Scatter(x=s["phase5"]["t_us"], y=s["phase5"]["z_cm"], name="axial z (cm), expansion"))
                fig2.update_layout(title="Fig 2: Axial Trajectory vs Time", xaxis_title="t (us)", yaxis_title="z (cm)")
                st.plotly_chart(fig2, use_container_width=True)

            with c2:
                # Fig 3: Radial trajectories (phase 2/3/4)
                fig3 = go.Figure()
                fig3.add_trace(go.Scatter(x=s["phase2"]["t_us"], y=s["phase2"]["ks_mm"], name="shock front ks (mm)"))
                kp_t = s["phase2"]["t_us"] + s["phase3"]["t_us"] + s["phase4"]["t_us"]
                kp_v = s["phase2"]["kp_mm"] + s["phase3"]["kp_mm"] + s["phase4"]["kp_mm"]
                zf_t = s["phase2"]["t_us"] + s["phase3"]["t_us"] + s["phase4"]["t_us"]
                zf_v = s["phase2"]["zf_mm"] + s["phase3"]["zf_mm"] + s["phase4"]["zf_mm"]
                fig3.add_trace(go.Scatter(x=kp_t, y=kp_v, name="piston kp (mm)"))
                fig3.add_trace(go.Scatter(x=zf_t, y=zf_v, name="elongation zf (mm)"))
                fig3.update_layout(title="Fig 3: Radial Trajectories vs Time", xaxis_title="t (us)", yaxis_title="radius / length (mm)")
                st.plotly_chart(fig3, use_container_width=True)

            c3, c4 = st.columns(2)
            with c3:
                # Fig 4: Radial speeds
                fig4 = go.Figure()
                vp_t = s["phase2"]["t_us"] + s["phase3"]["t_us"] + s["phase4"]["t_us"]
                vp_v = s["phase2"]["vp_kms"] + s["phase3"]["vp_kms"] + s["phase4"]["vp_kms"]
                vz_v = s["phase2"]["vz_kms"] + s["phase3"]["vz_kms"] + s["phase4"]["vz_kms"]
                fig4.add_trace(go.Scatter(x=s["phase2"]["t_us"], y=s["phase2"]["vs_kms"], name="shock speed vs (km/s)"))
                fig4.add_trace(go.Scatter(x=vp_t, y=vp_v, name="piston speed vp (km/s)"))
                fig4.add_trace(go.Scatter(x=vp_t, y=vz_v, name="elongation speed vz (km/s)"))
                fig4.update_layout(title="Fig 4: Radial Speeds vs Time", xaxis_title="t (us)", yaxis_title="speed (km/s)")
                st.plotly_chart(fig4, use_container_width=True)

            with c4:
                # Fig 5: Plasma temperature (phase 4)
                fig5 = go.Figure()
                fig5.add_trace(go.Scatter(x=s["phase4"]["t_us"], y=s["phase4"]["TM_MK"], name="TM (MK)", line=dict(color="darkorange")))
                fig5.update_layout(title="Fig 5: Plasma Temperature vs Time (pinch phase)", xaxis_title="t (us)", yaxis_title="T (MK)")
                st.plotly_chart(fig5, use_container_width=True)

            c5, c6 = st.columns(2)
            with c5:
                # Fig 6: Instantaneous radiated powers. These terms span 3-4
                # orders of magnitude (line radiation dominates a Xe pinch by
                # ~1000x over Joule heating), so a linear axis hides all but
                # the largest curve - plot magnitudes on a log axis instead.
                fig6 = go.Figure()
                for field, label in [("pj_MW", "Joule heating"), ("pbr_MW", "Bremsstrahlung"),
                                       ("prec_MW", "Recombination"), ("pln_MW", "Line rad."),
                                       ("prad_MW", "Total P_rad (absorption-corrected)")]:
                    fig6.add_trace(go.Scatter(x=s["phase4"]["t_us"], y=[abs(v) for v in s["phase4"][field]], name=label))
                fig6.update_layout(title="Fig 6: Instantaneous Power Magnitudes vs Time (pinch phase, log scale)",
                                    xaxis_title="t (us)", yaxis_title="|Power| (MW)")
                fig6.update_yaxes(type="log")
                st.plotly_chart(fig6, use_container_width=True)

            with c6:
                # Fig 7: Cumulative energies
                fig7 = go.Figure()
                for field, label in [("qj_J", "Joule heat (Q_J)"), ("qbr_J", "Bremsstrahlung (Q_BR)"),
                                       ("qrec_J", "Recombination (Q_REC)"), ("qln_J", "Line rad. (Q_LN)"),
                                       ("qeuv_J", "EUV window (Q_EUV)")]:
                    fig7.add_trace(go.Scatter(x=s["phase4"]["t_us"], y=s["phase4"][field], name=label))
                fig7.update_layout(title="Fig 7: Cumulative Energies vs Time (pinch phase)", xaxis_title="t (us)", yaxis_title="Energy (J)")
                st.plotly_chart(fig7, use_container_width=True)

            # Fig 8: Full-run overview (current + pinch radius, dual axis)
            fig8 = make_subplots(specs=[[{"secondary_y": True}]])
            fig8.add_trace(go.Scatter(x=t_all, y=i_all, name="Current (kA)", line=dict(color="royalblue")), secondary_y=False)
            fig8.add_trace(go.Scatter(x=s["phase2"]["t_us"] + s["phase3"]["t_us"] + s["phase4"]["t_us"],
                                        y=s["phase2"]["kp_mm"] + s["phase3"]["kp_mm"] + s["phase4"]["kp_mm"],
                                        name="Pinch radius (mm)", line=dict(color="seagreen")), secondary_y=True)
            fig8.update_layout(title="Fig 8: Full-Run Overview (Current & Pinch Radius)", xaxis_title="t (us)")
            fig8.update_yaxes(title_text="Current (kA)", secondary_y=False)
            fig8.update_yaxes(title_text="Pinch radius (mm)", secondary_y=True)
            st.plotly_chart(fig8, use_container_width=True)

# =============================================================================
# TAB 2: OPTUNA SWEEP
# =============================================================================
with tab_sweep:
    st.write(
        "Search for EUV-productive designs directly against the validated "
        "Python physics engine - no Excel/COM required, so this can run "
        "thousands of trials per minute."
    )

    try:
        import optuna
        OPTUNA_OK = True
    except ImportError:
        OPTUNA_OK = False
        st.error("optuna is not installed. Run: pip install optuna")

    st.subheader("Fixed parameters")
    fc1, fc2, fc3 = st.columns(3)
    with fc1:
        s_c0uF = st.number_input("C0 (uF)", value=DEFAULTS["c0uF"], key="s_c0")
        s_l0nH = st.number_input("L0 (nH)", value=DEFAULTS["l0nH"], key="s_l0")
    with fc2:
        s_mw = st.number_input("MW (Xe=131)", value=DEFAULTS["mw"], key="s_mw")
        s_zn = st.number_input("Z (Xe=54)", value=DEFAULTS["zn"], key="s_zn")
    with fc3:
        s_diss = st.number_input("Dissociation #", value=DEFAULTS["dissociation"], key="s_diss")

    st.subheader("Calibration constants (usually held fixed to the sheet's fitted values)")
    cc1, cc2, cc3, cc4 = st.columns(4)
    s_fm = cc1.number_input("massf", value=DEFAULTS["fm"], key="s_fm", format="%.4f")
    s_fc = cc2.number_input("CURRF", value=DEFAULTS["fc"], key="s_fc", format="%.4f")
    s_fmr = cc3.number_input("massfr", value=DEFAULTS["fmr"], key="s_fmr", format="%.4f")
    s_fcr = cc4.number_input("currfr", value=DEFAULTS["fcr"], key="s_fcr", format="%.4f")

    st.subheader("Search ranges (design dimensions to sweep)")
    ranges = {}
    labels = {
        "aCm": "Anode radius a (cm)", "baRatio": "b/a ratio", "z0Cm": "Anode length z0 (cm)",
        "r0Mohm": "Stray resistance r0 (mOhm)", "v0kV": "Charge voltage V0 (kV)",
        "p0Torr": "Fill pressure P0 (Torr)",
    }
    for key, label in labels.items():
        lo, hi = st.columns(2)
        default_lo = DEFAULTS[key] * 0.5
        default_hi = DEFAULTS[key] * 1.5
        vlo = lo.number_input(f"{label} - min", value=float(round(default_lo, 4)), key=f"lo_{key}")
        vhi = hi.number_input(f"{label} - max", value=float(round(default_hi, 4)), key=f"hi_{key}")
        ranges[key] = (vlo, vhi)

    objective_choice = st.selectbox(
        "Objective (maximize)",
        ["Q_EUV (J)", "Q_EUV / E0 (EUV efficiency)", "Ipinch (kA)"],
    )
    n_trials = st.slider("Number of trials", 10, 2000, 200, step=10)

    if st.button("Run Optuna Sweep", type="primary"):
        if not OPTUNA_OK:
            st.stop()

        def objective(trial):
            params = {}
            for key, (lo, hi) in ranges.items():
                params[key] = trial.suggest_float(key, lo, hi)
            res = run_lee_xe(
                aCm=params["aCm"], baRatio=params["baRatio"], z0Cm=params["z0Cm"],
                p0Torr=params["p0Torr"], v0kV=params["v0kV"], c0uF=s_c0uF, l0nH=s_l0nH,
                r0Mohm=params["r0Mohm"], fm=s_fm, fc=s_fc, fmr=s_fmr, fcr=s_fcr,
                mw=s_mw, zn=s_zn, dissociation=s_diss, record_series=False,
            )
            trial.set_user_attr("status", res["status"])
            if res["status"] != "OK":
                return -1.0  # penalize invalid designs, keep them out of the way
            if objective_choice == "Q_EUV (J)":
                return res["qeuv_J"]
            elif objective_choice == "Q_EUV / E0 (EUV efficiency)":
                return res["qeuv_J"] / res["e0_J"] if res["e0_J"] > 0 else -1.0
            else:
                return res["ipinch"]

        optuna.logging.set_verbosity(optuna.logging.WARNING)
        study = optuna.create_study(direction="maximize", sampler=optuna.samplers.TPESampler(seed=42))
        progress = st.progress(0, text="Running sweep...")
        for i in range(n_trials):
            study.optimize(objective, n_trials=1)
            if (i + 1) % max(1, n_trials // 100) == 0 or i == n_trials - 1:
                progress.progress((i + 1) / n_trials, text=f"Trial {i+1}/{n_trials}")
        progress.empty()

        st.session_state.study = study

    if "study" in st.session_state:
        study = st.session_state.study
        st.subheader("Results")

        best = study.best_trial
        st.success(
            f"Best trial #{best.number}: objective = {best.value:.4f} | "
            + ", ".join(f"{k}={v:.4f}" for k, v in best.params.items())
        )

        df = study.trials_dataframe()
        st.dataframe(df.sort_values("value", ascending=False).head(20), use_container_width=True)

        fig_conv = go.Figure()
        fig_conv.add_trace(go.Scatter(
            x=list(range(len(study.trials))),
            y=[t.value if t.value is not None else None for t in study.trials],
            mode="markers", name="trial value",
        ))
        running_best = []
        best_so_far = -1e18
        for t in study.trials:
            v = t.value if t.value is not None else -1e18
            best_so_far = max(best_so_far, v)
            running_best.append(best_so_far)
        fig_conv.add_trace(go.Scatter(x=list(range(len(study.trials))), y=running_best, mode="lines", name="best so far"))
        fig_conv.update_layout(title="Optimization Progress", xaxis_title="trial", yaxis_title="objective")
        st.plotly_chart(fig_conv, use_container_width=True)
