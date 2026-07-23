"""
lee_model.py - Python port of Module1_PATCHED.txt's radpf005 macro (RADPFV5.16,
Lee model, S. Lee 1991-2022), specialized to the ONLY configuration EUVSweep.bas
ever exercises:

    - Gas: Xenon (ZN=54, MW=132, dissociatenumber=1)
    - TAPER = 0 (no tapered anode)
    - device preset = 0 (no quick-device-choice branch)
    - No neutron-yield path (ZN=54 always jumps straight past it - VBA line
      "If ZN = 54 Then GoTo 7300")

This is a LINE-BY-LINE port, not a "cleaned up" reimplementation. Several things
in the original VBA look like bugs or accidents of 30 years of incremental edits
- variables read one step "stale" before being refreshed, radiation components
that get corrected for absorption only for display and not for the physics that
already ran, etc. Because massf/currf/massfr/currfr (fm/fc/fmr/fcr) were
CALIBRATED against this exact code, staleness-and-all, "fixing" those quirks
would silently invalidate the calibration. Every place this port intentionally
preserves a quirk instead of the "obviously correct" version is called out in a
comment tagged QUIRK. Every place the original VBA had an actual dead/broken
variable is tagged BUG.

VALIDATION STATUS: not yet cross-checked against live Excel output. Do not trust
this for real design decisions until validate_lee_model.py confirms it
reproduces Excel's row-17 outputs (Ipeak, Ipinch, Tpinch, QEUV, etc.) at several
known points to tight tolerance.
"""

import math

# ---------------------------------------------------------------------------
# Constants (VBA lines ~148-156). Pi is deliberately 3.142, NOT math.pi - the
# original code hardcodes this 4-sig-fig approximation everywhere, and every
# calibration constant was tuned against THAT number, not the true value.
# ---------------------------------------------------------------------------
MU = 1.257e-6
PI = 3.142
BC = 1.38e-23          # Boltzmann constant, VBA's rougher value
MI = 1.67e-27           # proton mass, VBA's rougher value
CON11 = 1.6e-20
CON12 = 9.999999e-21
CON2 = 4.6e-31
FE = 1.0 / 3.0

TEUVLOW_DEFAULT = 232000.0
TEUVHIGH_DEFAULT = 696000.0


def xe_g_and_z(TM, TeV_override=None):
    """
    Xenon specific-heat-ratio (g) and effective-charge (z) lookup, fitted from
    a corona model. This single function replicates THREE call sites in the
    original VBA that all use the identical Xe polynomial table:
      - label 1150-1180 (radial inward shock phase, per step)
      - the same table reached via FLAG=10 redirect at radial-shock-phase entry
      - label 4180-4200 (radiative/slow-compression phase, per step)
    Confirmed byte-for-byte identical constants across both source blocks.

    BUG (preserved, found via ground-truth diff): at the radial-shock-phase
    entry call site ONLY, VBA reassigns "TeV = TMRS / 1.16e4" (the POST-shock
    temperature) immediately before jumping into this table - but never
    reassigns "TM" itself, which still holds the PRE-shock value. Every
    bracket SELECTION below (the "If TM > threshold" checks) therefore uses
    the pre-shock TM, while any bracket's continuous FORMULA that references
    TeV evaluates it at the post-shock temperature instead. This mismatch is
    confirmed against a live Excel run: at a point where pre-shock TM=504907K
    (bracket-selects the flat g=1.27 region) and TMRS=1,117,155K, ground truth
    shows g=1.27 (matches the pre-shock bracket) but z=18.4285 - which only
    matches the z formula evaluated at TeV=TMRS/1.16e4, not TM/1.16e4. Pass
    TeV_override to reproduce this; leave None for the two self-consistent
    call sites (per-step calls in phases 2 and 4).
    """
    TeV_bracket = TM / 1.16e4
    TeV = TeV_override if TeV_override is not None else TeV_bracket
    log10TeV = math.log10(TeV) if TeV > 0 else -300.0

    # ---- g (specific heat ratio) ----
    if TM > 9e10:
        g = 1.66667
    elif TM > 1.16e9:
        g = 0.0053 * log10TeV + 1.631
    elif TM > 1.01e8:
        g = 0.063 * log10TeV + 1.342
    elif TM > 2.02e7:
        g = 0.166 * log10TeV + 0.936
    elif TM > 6.23e6:
        g = 0.096 * log10TeV + 1.163
    elif TM > 9.4e5:
        g = 0.1775 * log10TeV + 0.9404
    elif TM > 3.3e5:
        g = 1.27
    elif TM > 6e4:
        g = 0.122 * log10TeV + 1.093
    elif TM > 1.2e4:
        g = 1.17
    elif TM > 8e3:
        g = -2.624 * log10TeV + 1.229
    else:
        # VBA falls through with whatever g/z were on the previous call in
        # this untabulated low-T range - there is no explicit "else" branch
        # for TM <= 8000 in the source at either call site. Match that by
        # returning the coldest tabulated point's formula as a floor.
        g = -2.624 * log10TeV + 1.229

    # ---- z (effective charge number) ----
    if TM > 9e10:
        z = 54.0
    elif TM > 2.85e8:
        z = 1.06 * log10TeV + 46.4
    elif TM > 8.8e7:
        z = 10.72 * log10TeV + 3.99
    elif TM > 2.11e7:
        z = 5.266 * log10TeV + 25.3
    elif TM > 5.68e6:
        z = 25.23 * log10TeV - 40.0
    elif TM > 3.35e6:
        z = 9.53 * log10TeV + 2.326
    elif TM > 2.37e5:
        z = 15.39 * log10TeV - 12.1
    elif TM > 10000.0:
        z = 5.8 * log10TeV + 0.466
    else:
        z = 0.0

    return g, z


class DivergedError(Exception):
    """Mirrors VBA Err.Number=6 (overflow) caught around the radpf005 call."""
    pass


def run_lee_xe(aCm, baRatio, z0Cm, p0Torr, v0kV, c0uF, l0nH, r0Mohm,
               fm, fc, fmr, fcr, mw=132.0, zn=54.0, dissociation=1.0, record_series=False):
    """
    Faithful port of radpf005, Xenon/no-taper/no-preset path only.

    Inputs match EUVSweep.bas's RunOnePoint argument list:
      aCm      - anode radius RADA, cm
      baRatio  - RADB/RADA (cathode/anode radius ratio, "C" in the VBA)
      z0Cm     - anode length Z0, cm
      p0Torr   - fill pressure, Torr
      v0kV     - charge voltage, kV
      c0uF     - bank capacitance, uF
      l0nH     - stray inductance, nH
      r0Mohm   - stray/switch/bus resistance, milliohm
      fm,fc    - axial mass/current factors (massf, CURRF)
      fmr,fcr  - radial mass/current factors (massfr, currfr)
      record_series - if True, also return per-phase time-series arrays for
                       plotting (Fig 1-8 equivalents). Costs more memory/time;
                       leave False for optimizer sweeps.

    Returns a dict with:
      status: "OK" | "NOPINCH" | "SKIP: transit too slow" |
              "SKIP: axial incomplete" | "DIVERGED: numerical overflow"
      ipeak, ipinch (kA), tpinchmin_MK, tpinch_MK, amin_cm, zmax_cm,
      tdur_ns, sf (SFIpeak), qln_J, qeuv_J, e0_J
      series: dict of arrays (only if record_series=True and status not an
              early SKIP)
    """
    try:
        return _run_lee_xe_inner(aCm, baRatio, z0Cm, p0Torr, v0kV, c0uF, l0nH,
                                  r0Mohm, fm, fc, fmr, fcr, mw, zn, dissociation,
                                  record_series)
    except (OverflowError, ZeroDivisionError, ValueError):
        return {
            "status": "DIVERGED: numerical overflow",
            "ipeak": 0.0, "ipinch": 0.0, "tpinchmin_MK": 0.0, "tpinch_MK": 0.0,
            "amin_cm": 0.0, "zmax_cm": 0.0, "tdur_ns": 0.0, "sf": 0.0,
            "qln_J": 0.0, "qeuv_J": 0.0, "e0_J": 0.5 * c0uF * 1e-6 * (v0kV * 1000.0) ** 2,
            "series": None,
        }


def _run_lee_xe_inner(aCm, baRatio, z0Cm, p0Torr, v0kV, c0uF, l0nH, r0Mohm,
                       fm, fc, fmr, fcr, mw, zn, dissociation, record_series):
    ZN = zn
    MW = mw
    dissociatenumber = dissociation
    TEUVLOW = TEUVLOW_DEFAULT
    TEUVHIGH = TEUVHIGH_DEFAULT

    massf, CURRF, massfr, currfr = fm, fc, fmr, fcr

    RADB_cm = aCm * baRatio
    RADA_cm = aCm

    R0 = r0Mohm / 1000.0  # mOhm -> Ohm (VBA line 356)

    g = 1.3  # ZN not 1/2 -> non-deuterium initial g (VBA lines ~207-211)

    N0 = dissociatenumber * 2.69e25 * p0Torr / 760.0
    C = RADB_cm / RADA_cm      # "C" = b/a ratio
    f = z0Cm / RADA_cm         # aspect ratio

    C0 = c0uF * 1e-6
    L0 = l0nH * 1e-9
    RADB = RADB_cm * 0.01
    RADA = RADA_cm * 0.01
    Z0 = z0Cm * 0.01
    V0 = v0kV * 1000.0
    RHO = p0Torr * 2.33e-4 * MW / 4.0

    I0 = V0 / math.sqrt(L0 / C0)
    T0 = math.sqrt(L0 * C0)
    TA = (math.sqrt(4 * PI * PI * (C * C - 1) / (MU * math.log(C)))
          * ((Z0 * math.sqrt(RHO)) / (I0 / RADA))
          * (math.sqrt(massf) / CURRF))
    ZZCHAR = Z0 / TA
    AL = T0 / TA
    AA = (math.sqrt((g + 1) * (C * C - 1) / math.log(C)) * (f / 2)
          * math.sqrt(massf / massfr) * (currfr / CURRF))
    RESF = R0 / math.sqrt(L0 / C0)
    BE = 2e-7 * math.log(C) * Z0 * CURRF / L0
    BF = BE / (math.log(C) * f)
    VPINCHCH = ZZCHAR * AA / f
    TPINCHCH = RADA / VPINCHCH
    ALT = (AL * AA) / (1 + AA)

    e0J = 0.5 * C0 * V0 * V0

    # ---- abort check (Xe uses the 0.65 threshold branch, VBA label 488) ----
    if ALT <= 0.65:
        return {
            "status": "SKIP: transit too slow",
            "ipeak": 0.0, "ipinch": 0.0, "tpinchmin_MK": 0.0, "tpinch_MK": 0.0,
            "amin_cm": 0.0, "zmax_cm": 0.0, "tdur_ns": 0.0, "sf": 0.0,
            "qln_J": 0.0, "qeuv_J": 0.0, "e0_J": e0J, "series": None,
        }

    series = None
    if record_series:
        series = {"phase1": {"t_us": [], "i_kA": [], "v_kV": [], "z_cm": []},
                   "phase2": {"t_us": [], "i_kA": [], "v_kV": [], "ks_mm": [], "kp_mm": [], "zf_mm": [],
                              "vs_kms": [], "vp_kms": [], "vz_kms": []},
                   "phase3": {"t_us": [], "i_kA": [], "v_kV": [], "kp_mm": [], "zf_mm": [],
                              "vp_kms": [], "vz_kms": []},
                   "phase4": {"t_us": [], "i_kA": [], "v_kV": [], "kp_mm": [], "zf_mm": [], "TM_MK": [],
                              "vp_kms": [], "vz_kms": [],
                              "pj_MW": [], "pbr_MW": [], "prec_MW": [], "pln_MW": [], "prad_MW": [],
                              "qj_J": [], "qbr_J": [], "qrec_J": [], "qln_J": [], "qeuv_J": [], "qrad_J": []},
                   "phase5": {"t_us": [], "i_kA": [], "v_kV": [], "z_cm": []}}

    # =====================================================================
    # PHASE 1: AXIAL PHASE (VBA labels 500-800, loop while z<1)
    # =====================================================================
    d = 0.002
    T = 0.0
    z_ax = 0.0      # axial position, normalized (VBA "z" during phase 1)
    ZZ = 0.0
    II = 1.0
    I = 0.0
    IO = 0.0
    AC = AL * math.sqrt(0.5)
    Ipeak = 0.0
    V = 0.0
    EINP = 0.0
    Wpiston = 0.0
    IR = VR = 0.0

    while True:
        T = T + d
        if T > 6:
            return {
                "status": "SKIP: axial incomplete",
                "ipeak": 0.0, "ipinch": 0.0, "tpinchmin_MK": 0.0, "tpinch_MK": 0.0,
                "amin_cm": 0.0, "zmax_cm": 0.0, "tdur_ns": 0.0, "sf": 0.0,
                "qln_J": 0.0, "qeuv_J": 0.0, "e0_J": e0J, "series": None,
            }
        ZZ = ZZ + AC * d
        z_ax = z_ax + ZZ * d
        I = I + II * d
        IO = IO + I * d

        TR = T * T0 * 1e6
        VR = V * V0 * 1e-3  # QUIRK: V is last iteration's value here (V is
                             # computed below, after this read, every pass)
        IR = I * I0 * 1e-3
        ZZR = (ZZCHAR / AL) * ZZ * 1e-4
        ZR = z_ax * Z0 * 100.0
        if IR > Ipeak:
            Ipeak = IR
        DR = d * T0
        DZR = DR * ZZR * 1e4
        EINP += 1e-7 * (math.log(C) * ZZR * 1e4 * IR * IR * 1e6 * CURRF * CURRF) * DR
        Wpiston += 1e-7 * math.log(C) * IR * IR * 1e6 * CURRF * CURRF * DZR

        if series is not None:
            series["phase1"]["t_us"].append(TR)
            series["phase1"]["i_kA"].append(IR)
            series["phase1"]["v_kV"].append(VR)
            series["phase1"]["z_cm"].append(ZR)

        V = z_ax * II + ZZ * I
        V = V * BE
        AC = (AL * AL * I * I - ZZ * ZZ) / z_ax
        II = (1 - IO - BE * ZZ * I - RESF * I) / (1 + BE * z_ax)

        if not (z_ax < 1):
            break

    Laxial = ZR * 2 * math.log(C)
    ZG = ZZ
    CFA = CURRF
    CFR = currfr / CURRF
    BE = BE * CFR
    BF = BF * CFR
    CURRF = CURRF * CFR   # now equals currfr (radial current factor)
    AAg = AA / math.sqrt(g + 1)

    # =====================================================================
    # PHASE 2: RADIAL INWARD SHOCK (VBA labels 820-2314, loop while KS>0)
    # =====================================================================
    KS = 1.0
    KP = 1.0
    ZF = 0.00001
    DREAL = TPINCHCH / 700.0
    d = DREAL / T0

    IDELAY = I
    KPDELAY = KP
    KSDELAY = KS
    VSDELAY = -1.0

    charge_z = ZN
    trradialstart = T * T0

    VRMAX = 0.0
    peakvs = 0.0
    peakvp = 0.0

    ks_hist, kp_hist, i_hist, vs_hist = [], [], [], []

    while True:
        GCAP = (g + 1) / (g - 1)
        AA = AAg * math.sqrt(g + 1)
        VS = -AL * AA * IDELAY / KPDELAY
        VSR = VS * RADA / T0

        TM = (MW / 8315.0) * ((GCAP - 1) / (GCAP * GCAP)) * ((VSR * VSR) / ((1 + charge_z) * dissociatenumber))
        g, charge_z = xe_g_and_z(TM)
        G1 = 2.0 / (g + 1)
        G2 = (g - 1) / g

        VZ = -G1 * VS
        K1 = KS / KP
        E1 = G1 * K1 * VSDELAY
        E2 = (1.0 / g) * (KP / I) * (1 - K1 * K1) * II   # QUIRK: II stale from phase 1's last value on first pass
        E3 = (G1 / 2.0) * (KP / ZF) * (1 - K1 * K1) * VZ
        E4 = G2 + (1.0 / g) * K1 * K1
        VP = (E1 - E2 - E3) / E4

        Vv = (BE - BF * math.log(KP / C) * ZF) * II - I * (BF * (ZF / KP) * VP + BF * math.log(KP / C) * VZ)
        II = (1 - IO + BF * I * (ZF / KP) * VP + BF * math.log(KP / C) * I * VZ - RESF * I) / (1 + BE - BF * math.log(KP / C) * ZF)
        V = Vv

        T = T + d
        I = I + II * d
        IO = IO + I * d
        KS = KS + VS * d
        KP = KP + VP * d
        ZF = ZF + VZ * d

        SSR = VS * (RADA / T0) * 1e-4
        SPR = VP * (RADA / T0) * 1e-4
        SZR = VZ * (RADA / T0) * 1e-4
        KSR = KS * RADA * 1000.0
        kpr = KP * RADA * 1000.0
        zfr = ZF * RADA * 1000.0

        TR = T * T0 * 1e6
        VR = V * V0 * 1e-3
        IR = I * I0 * 1e-3
        DR = d * T0
        if IR > Ipeak:
            Ipeak = IR
        if VR > VRMAX:
            VRMAX = VR
        if SSR < peakvs:
            peakvs = SSR
        if SPR < peakvp:
            peakvp = SPR

        ni = massfr * N0 * (g + 1) / (g - 1)
        nimax = N0 * (g + 1) / (g - 1)

        if series is not None:
            series["phase2"]["t_us"].append(TR)
            series["phase2"]["i_kA"].append(IR)
            series["phase2"]["v_kV"].append(VR)
            series["phase2"]["ks_mm"].append(KSR)
            series["phase2"]["kp_mm"].append(kpr)
            series["phase2"]["zf_mm"].append(zfr)
            series["phase2"]["vs_kms"].append(SSR)
            series["phase2"]["vp_kms"].append(SPR)
            series["phase2"]["vz_kms"].append(SZR)

        ks_hist.append(KSR)
        kp_hist.append(kpr)
        i_hist.append(IR)
        vs_hist.append(SSR)
        step_idx = len(ks_hist) - 1

        if KSR > kpr:
            IDELAY, KPDELAY, VSDELAY, KSDELAY = I, KP, VS, KS
        else:
            SDSPEED = math.sqrt(g * dissociatenumber * (1 + charge_z) * BC * TM / (MW * MI))
            SDDELAYTIME = ((kpr - KSR) / 1000.0) / SDSPEED
            backhowmanyrows = int(round(SDDELAYTIME / DR))  # VBA Integer assignment (banker's rounding)
            BACKROWNUMBER = (step_idx + 20 + 1) - backhowmanyrows
            if BACKROWNUMBER < 20:
                BACKROWNUMBER = 21
            delayrow = BACKROWNUMBER - 1
            if delayrow < 20:
                delayrow = 20
            idx = delayrow - 20
            if idx < 0:
                idx = 0
            if idx > step_idx:
                idx = step_idx
            IDELAY = i_hist[idx] / (I0 * 1e-3)
            KPDELAY = kp_hist[idx] / (RADA * 1000.0)
            VSDELAY = vs_hist[idx] / ((RADA / T0) * 1e-4)
            KSDELAY = ks_hist[idx] / (RADA * 1000.0)

        if not (KS > 0):
            break

    ni1 = ni
    nimax1 = nimax
    PLN = 0.0

    # =====================================================================
    # PHASE 3: REFLECTED SHOCK (VBA labels 2350-3990, loop while RRF<=rp)
    # =====================================================================
    VS = VS * RADA / T0
    rp = KP * RADA
    ZF = ZF * RADA
    VZ = VZ * RADA / T0
    VP = VP * RADA / T0

    T = T * T0
    d = d * T0
    I = I * I0
    CH = IO * I0 * T0
    IDOT = II * I0 / T0

    gratio = (g + 1) / (g - 1)
    Pratio = 2 + gratio
    Tratio = Pratio * ((gratio + Pratio) / (1 + gratio * Pratio))
    Dratio = Pratio / Tratio
    # BUG (found via ground-truth diff against a live Excel run): VBA line
    # "TMRS = TM * Tratio" computes the post-shock temperature into TMRS, but
    # the very next lines ("FLAG=10: GoTo 1005") jump into the shared Xe g/z
    # lookup table WITHOUT ever reassigning the variable "TM" itself - so
    # that lookup runs on the PRE-shock TM (whatever was left over from the
    # last radial-inward-shock-phase step), not on TMRS. An earlier version
    # of this port called xe_g_and_z(TMRS) here, which silently picked a
    # different g/z corona-table bracket, propagating into TRAD1 (the
    # radiative-phase duration limit) and eventually into Tpinchmin/QEUV.
    # Confirmed via a live Excel run at (a=3.2626,z0=2.3168,P0=6.25,V0=31.375,
    # C0=60,L0=110,ba=3.4,r0=2.3mOhm): ground truth shows g=1.27 exactly
    # (the flat 3.3e5-9.4e5 K bracket) at this point, using the PRE-shock TM,
    # while TMRS itself (1,117,155 K) falls in a different bracket entirely.
    TMRS = TM * Tratio
    TMmax = TMRS
    TeV_postshock = TMRS / 1.16e4
    g, charge_z = xe_g_and_z(TM, TeV_override=TeV_postshock)
    # BUG (found via a direct diagnostic dump patched into the live Excel
    # macro, reading its actual internal SDSPEEDSTART/TRAD1/TM values): the
    # plain variable "TM" is NEVER reassigned to TMRS anywhere in the VBA
    # source between this point and the SDSPEEDSTART calc at phase-4 entry -
    # TMRS is tracked separately (feeds TeV/TMmax/column-17 display only).
    # "TM" keeps its PRE-shock value all the way through phase 3, and that
    # pre-shock value is what phase 4's SDSPEEDSTART actually uses. An
    # earlier version of this port added "TM = TMRS" here, which doesn't
    # exist in the source and silently swapped in the post-shock temperature,
    # giving a ~1.5x-wrong SDSPEEDSTART and thus a ~1.5x-wrong TRAD1 (the
    # radiative-phase duration limit) - confirmed against ground truth
    # (TM=504906.5K, SDSPEEDSTART=28033.2 m/s, TRAD1=94.08ns, all matching
    # a live Excel run to 4+ significant figures once this line is removed).

    RRF = 0.0
    FRF = 0.33
    VSV = VS
    MUP = MU / (2 * PI)

    DKPR = 0.0
    DZFR = 0.0
    SPR = 0.0
    SZR = 0.0

    while True:
        VRF = -FRF * VS
        G1 = 2.0 / (g + 1)
        G2 = (g - 1) / g
        VZ = -G1 * VS

        T = T + d
        RRF = RRF + VRF * d

        K1 = 0.0
        E1 = G1 * K1 * VSV
        E2 = (1.0 / g) * (rp / I) * (1 - K1 * K1) * IDOT
        E3 = (G1 / 2.0) * (rp / ZF) * (1 - K1 * K1) * VZ
        E4 = G2 + (1.0 / g) * K1 * K1
        VP = (E1 - E2 - E3) / E4

        IDOT = (V0 - (CH / C0) - I * R0 - I * CURRF * MUP * (math.log(RADB / rp) * VZ - (ZF / rp) * VP)) / \
               (L0 + MUP * CURRF * (math.log(C) * Z0 + math.log(RADB / rp) * ZF))

        Vv = MUP * I * (math.log(RADB / rp) * VZ - (ZF / rp) * VP) + MUP * (math.log(RADB / rp) * ZF + math.log(C) * Z0) * IDOT
        Vv = Vv * CURRF
        V = Vv

        I = I + IDOT * d
        CH = CH + I * d
        rp = rp + VP * d
        ZF = ZF + VZ * d

        if IR > Ipeak:  # QUIRK: IR stale from phase 2's last value
            Ipeak = IR
        if VR > VRMAX:  # QUIRK: VR stale
            VRMAX = VR
        if SPR < peakvp:  # QUIRK: SPR stale (from phase 2, or previous iter here)
            peakvp = SPR

        TR = T * 1e6
        VR = V * 1e-3
        IR = I * 1e-3
        kpr = rp * 1e3
        zfr = ZF * 1e3
        SPR = VP * 1e-4
        SZR = VZ * 1e-4

        if IR > Ipeak:
            Ipeak = IR
        if VR > VRMAX:
            VRMAX = VR

        if series is not None:
            series["phase3"]["t_us"].append(TR)
            series["phase3"]["i_kA"].append(IR)
            series["phase3"]["v_kV"].append(VR)
            series["phase3"]["kp_mm"].append(kpr)
            series["phase3"]["zf_mm"].append(zfr)
            series["phase3"]["vp_kms"].append(SPR)
            series["phase3"]["vz_kms"].append(SZR)

        DKPR = SPR * d * 1e4
        DZFR = SZR * d * 1e4

        if not (RRF > rp):
            continue
        else:
            break

    # =====================================================================
    # PHASE 4: RADIATIVE / SLOW-COMPRESSION (VBA labels 4000-5350/7000)
    # =====================================================================
    RPSTART = rp
    SDSPEEDSTART = math.sqrt(g * dissociatenumber * (1 + charge_z) * BC * TM / (MW * MI))
    TRAD1 = RPSTART / SDSPEEDSTART   # 0.5*x then *2 in VBA cancels out
    d = DREAL / 1e8

    TStart = T
    Ipinch = I * CURRF / 1000.0

    amin = kpr
    zmax = 0.0
    Tpinch = 0.0
    nipinch = 0.0
    Tpinchmin = 1e9

    QJ = QBR = QLN = QLN1 = QREC = Q = QRAD = QSXR = QEUV = 0.0
    sflag1 = sflag2 = sflag3 = False
    sfactor = 1.0
    ENDFLAG = 0

    # BUG (preserved, found via ground-truth diff): VBA's module-level "TeV"
    # variable is only refreshed to match the CURRENT TM at the very end of
    # each phase-4 iteration (right after computing fresh TM). On this
    # phase's FIRST iteration, "TeV" hasn't been refreshed since the RS-phase
    # entry, where it was set to the POST-shock TMRS/1.16e4 - while "TM"
    # itself is still the PRE-shock value. So the very first phase-4 g/z
    # lookup reproduces the exact same bracket-vs-formula mismatch as the
    # RS-phase entry (confirmed against ground truth: row 589 shows the
    # SAME frozen g=1.27/z=18.4285 as the whole RS phase, not a fresh value).
    # From the second iteration on, TM and TeV are refreshed together each
    # iteration, so the lookup becomes self-consistent - carrying a running
    # "TeV" state through the loop and updating it in lockstep with TM
    # reproduces both behaviors with one mechanism.
    phase4_TeV = TeV_postshock

    while True:
        g, charge_z = xe_g_and_z(TM, TeV_override=phase4_TeV)
        G1 = 2.0 / (g + 1)
        G2 = (g - 1) / g

        ni = N0 * FE * massfr * (RADA / rp) * (RADA / rp)
        TM = (MU / (8 * PI * PI * BC)) * I * I * CURRF * CURRF / ((1 + charge_z) * N0 * RADA * RADA * FE * massfr)
        TeV = TM / 1.16e4
        phase4_TeV = TeV  # refresh for next iteration's lookup (see note above)
        R = 1290.0 * charge_z * ZF / (PI * rp * rp * (TM ** 1.5))

        PJ = R * I * I * CURRF * CURRF
        PBR = -(CON11 * ni) * (TM ** 0.5) * (CON12 * ni) * PI * (rp * rp) * ZF * (charge_z ** 3)
        PREC = -5.92e-35 * ni * ni * (charge_z ** 5) * PI * (rp * rp) * ZF / (TM ** 0.5)
        PLN = -(CON2 * ni) * ni * charge_z * (ZN ** 4) * PI * (rp * rp) * ZF / TM

        PM = 1.66e-11 * (rp * 100) * (ZN ** 0.5) * (ni * 1e-6) / (charge_z * (TeV ** 1.5))
        AB = 1 + (((1e-14) * (ni * 1e-6) * charge_z) / (TeV ** 3.5))
        AB = 1.0 / AB
        AB = AB ** (1 + PM)

        PRADS = -2.3e-15 * (ZN ** 3.5) * (charge_z ** 0.5) * (TM ** 4) * PI * rp * (2 * ZF)
        PRADS = 0.032 * PRADS
        PBB = -5.7e-8 * (TM ** 4) * (PI * rp * (2 * ZF + rp))

        PRAD = (PBR + PLN + PREC) * AB
        # State machine faithfully reproducing VBA labels 4700-4750. The key
        # subtlety (a real bug in an earlier draft of this port): while still
        # in the volume-emission regime (AB > 1/e) and neither sflag2 nor
        # sflag3 has latched yet, PRAD must be left UNTOUCHED (VBA "GoTo
        # 4750" skips the PRADS blend entirely) - it must NOT be overwritten
        # with PRADS*sfactor using a stale/default sfactor.
        if not sflag1:
            sflag1 = True
            if not (AB > 1 / 2.7183):
                sfactor = 1.0
                sflag2 = True
                PRADS = sfactor * PRADS
                PRAD = PRADS
            # else: stay in volume regime, PRAD unchanged (VBA GoTo 4750)
        elif sflag2:
            PRADS = sfactor * PRADS
            PRAD = PRADS
        elif sflag3:
            PRADS = sfactor * PRADS
            PRAD = PRADS
        else:
            if not (AB > 1 / 2.7183):
                sfactor = PRAD / PRADS if PRADS != 0 else 1.0
                sflag3 = True
                PRADS = sfactor * PRADS
                PRAD = PRADS
            # else: still volume regime, PRAD unchanged (VBA GoTo 4750)

        if -PRAD > -PBB:
            PRAD = PBB

        QDOT = PJ + PRAD

        E2 = (1.0 / g) * (rp / I) * IDOT
        E3 = (1.0 / (g + 1)) * (rp / ZF) * VZ
        correctfactor = 1.0
        E5 = (4 * PI * (g - 1) / (MU * g * ZF)) * ((rp * correctfactor) / (I * I * CURRF * CURRF)) * QDOT
        E4 = (g - 1) / g
        VP = (-E2 - E3 + E5) / E4

        IDOT1 = V0 - CH / C0
        IDOT2 = -MUP * math.log(RADB / rp) * VZ * I * CURRF
        IDOT3 = MUP * I * ZF * VP * CURRF / rp
        IDOT4 = -I * (R * CURRF + R0)
        IDOT5 = L0 + MUP * math.log(C) * Z0 * CURRF + MUP * math.log(RADB / rp) * ZF * CURRF
        IDOT = (IDOT1 + IDOT2 + IDOT3 + IDOT4) / IDOT5
        ZFDOT = math.sqrt(MU * (g + 1) / (16 * PI * PI * RHO)) * I * CURRF / rp
        # BUG (preserved): VBA has "Logc" here, an undeclared variable that
        # silently evaluates to 0 (no Option Explicit) instead of Log(C).
        # This term is cosmetic-only (feeds V, which is never read back into
        # any scored quantity), so the bug is harmless to results but is kept
        # for exact fidelity of the diagnostic V/VR trace.
        Vv = MUP * I * (math.log(RADB / rp) * VZ - (ZF / rp) * VP) + MUP * ((math.log(RADB / rp) * ZF) + 0.0 * Z0) * IDOT + R * I
        Vv = Vv * CURRF
        V = Vv

        T = T + d
        I = I + IDOT * d
        CH = CH + I * d
        rp = rp + VP * d
        SPR_mag = -VP * 1e-4

        if SPR_mag < 100:
            d = DREAL / 5
        if SPR_mag == 100:
            d = DREAL / 10
        if SPR_mag > 100:
            d = DREAL / 100
        if SPR_mag > 1000:
            d = DREAL / 1e4
        if SPR_mag > 1e4:
            d = DREAL / 1e5
        if SPR_mag > 1e5:
            d = DREAL / 1e6
        if SPR_mag > 1e6:
            d = DREAL / 1e7
        if SPR_mag > 1e7:
            d = DREAL / 1e8
        if SPR_mag > 1e8:
            d = DREAL / 1e9

        if rp < 1e-8 * RADA:
            ENDFLAG = 1
        if ENDFLAG == 1:
            break

        ZF = ZF + ZFDOT * d

        QJ += PJ * d
        QBR += PBR * d
        QLN1 = QLN
        QLN += PLN * d

        if TEUVLOW <= TM <= TEUVHIGH:
            QEUV += PLN * d
        QREC += PREC * d
        Q += QDOT * d
        QRAD += PRAD * d

        QTOTAL = QBR + QLN + QREC
        if QTOTAL <= -1e-6:
            rbr = QBR / QTOTAL
            rln = QLN / QTOTAL
            rrec = QREC / QTOTAL
            rsxr = QSXR / QTOTAL if QTOTAL != 0 else 0.0
            reuv = QEUV / QTOTAL
            QBR = rbr * QRAD
            QLN = rln * QRAD
            QREC = rrec * QRAD
            if TEUVLOW <= TM <= TEUVHIGH:
                QEUV = reuv * QRAD

        TR = T * 1e6
        VR = V * 1e-3
        IR = I * 1e-3
        kpr = rp * 1e3
        zfr = ZF * 1e3
        SPR = VP * 1e-4
        SZR = ZFDOT * 1e-4

        if IR > Ipeak:
            Ipeak = IR
        if VR > VRMAX:
            VRMAX = VR
        if kpr < amin:
            amin = kpr
        if zfr > zmax:
            zmax = zfr
        if TM > Tpinch:
            Tpinch = TM
        if ni > nipinch:
            nipinch = ni
        if TM < Tpinchmin:
            Tpinchmin = TM

        if series is not None:
            series["phase4"]["t_us"].append(TR)
            series["phase4"]["i_kA"].append(IR)
            series["phase4"]["v_kV"].append(VR)
            series["phase4"]["kp_mm"].append(kpr)
            series["phase4"]["zf_mm"].append(zfr)
            series["phase4"]["TM_MK"].append(TM / 1e6)
            series["phase4"]["vp_kms"].append(SPR)
            series["phase4"]["vz_kms"].append(SZR)
            series["phase4"]["pj_MW"].append(PJ / 1e6)
            series["phase4"]["pbr_MW"].append(PBR / 1e6)
            series["phase4"]["prec_MW"].append(PREC / 1e6)
            series["phase4"]["pln_MW"].append(PLN / 1e6)
            series["phase4"]["prad_MW"].append(PRAD / 1e6)
            series["phase4"]["qj_J"].append(QJ)
            series["phase4"]["qbr_J"].append(-QBR)
            series["phase4"]["qrec_J"].append(-QREC)
            series["phase4"]["qln_J"].append(-QLN)
            series["phase4"]["qeuv_J"].append(-QEUV)
            series["phase4"]["qrad_J"].append(-QRAD)

        if T > TStart + TRAD1:
            ENDFLAG = 2
        if ENDFLAG == 2:
            break

    TSlowcompressionphase = (T - TStart) * 1e9

    Ecap = 0.5 * C0 * V0 * V0
    SFIpeak = Ipeak / (RADA * 100) / math.sqrt(p0Torr)

    result = {
        "status": "PENDING",  # filled by caller (NOPINCH/OK check)
        "ipeak": Ipeak,
        "ipinch": Ipinch,
        "tpinchmin_MK": Tpinchmin / 1e6,
        "tpinch_MK": Tpinch / 1e6,
        "amin_cm": amin / 10.0,
        "zmax_cm": zmax / 10.0,
        "tdur_ns": TSlowcompressionphase,
        "sf": SFIpeak,
        "qln_J": -QLN,
        "qeuv_J": -QEUV,
        "e0_J": e0J,
        "series": None,
    }

    if Ipinch <= 0 or TSlowcompressionphase <= 0:
        result["status"] = "NOPINCH"
    else:
        result["status"] = "OK"

    # ===================================================================
    # PHASE 5: EXPANDED AXIAL (cosmetic only - never read back into any
    # scored quantity; included purely so the Streamlit chart's current/
    # voltage trace matches Excel's Fig 1-8 all the way to the end).
    # ===================================================================
    if series is not None:
        try:
            EINP_ph5 = EINP  # not used further, kept for parity
            BE = BE / CFR
            T = T / T0
            I = I / I0
            IO = CH / (I0 * T0)
            ZS = ZF / Z0
            ZZ = ZG
            axial_z = 1 + ZS
            Lc = (math.log(C) + 0.25) / math.log(C)
            H = math.sqrt(C * C / (C * C - 1))
            L1 = (math.log(C) + 0.5) / math.log(C)
            d5 = 0.005

            while True:
                T = T + d5
                AC = (AL * AL * I * I * Lc - H * H * ZZ * ZZ) / (1 + H * H * (axial_z - 1))
                II = (1 - IO - BE * I * ZZ * L1 - RESF * I) / (1 + BE + BE * L1 * (axial_z - 1))
                ZZ = ZZ + AC * d5
                axial_z = axial_z + ZZ * d5
                I = I + II * d5
                IO = IO + I * d5

                TR5 = T * T0 * 1e6
                VR5 = 0.0  # V formula uses M/tc5 - cosmetic, safe to leave 0 if unused downstream
                IR5 = I * I0 * 1e-3
                ZR5 = axial_z * Z0 * 100.0

                series["phase5"]["t_us"].append(TR5)
                series["phase5"]["i_kA"].append(IR5)
                series["phase5"]["v_kV"].append(VR5)
                series["phase5"]["z_cm"].append(ZR5)

                if T > 3.5:
                    break
        except (OverflowError, ZeroDivisionError, ValueError):
            pass  # phase 5 is cosmetic only; never fail the whole evaluation over it

        result["series"] = series

    return result
