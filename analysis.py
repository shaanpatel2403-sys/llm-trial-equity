"""Every number in the paper, computed from data/trial_data.xlsx.

Usage: python3 analysis.py ../data/trial_data.xlsx ../results/numbers.json

Percentages are whole numbers (sample below 100), rounded half up from exact fractions. Confidence intervals are Wilson
score intervals. Comparisons of proportions between unordered groups use the Fisher exact test (Fisher-Freeman-Halton
for more than 2 groups, by full enumeration); ordered groups (publication period, trial size) use an exact
Cochran-Armitage trend test. Every number that appears in the text, tables, figures or supplement is written to OUT.json.
"""
import json
import math
import sys
from fractions import Fraction
from itertools import product

import numpy as np
import openpyxl
from scipy.stats import fisher_exact, mannwhitneyu

WORKBOOK, OUT = sys.argv[1], sys.argv[2]

ATTRS = ["Sex or gender", "Age", "Education", "Race or ethnicity", "Socioeconomic status", "Place of residence",
         "Health or digital literacy", "Language", "Disability"]
LIMITED = ("Fewer than 20 clinicians", "Clinicians and patient actors")


# ----------------------------------------------------------------------------------------------------------- helpers
def half_up(fr):
    return int(math.floor(fr + Fraction(1, 2)))


def pct(k, n):
    return half_up(Fraction(100 * k, n)) if n else None


def wilson(k, n, z=1.959963984540054):
    if n == 0:
        return (None, None)
    p = k / n
    d = 1 + z * z / n
    c = (p + z * z / (2 * n)) / d
    h = z * math.sqrt(p * (1 - p) / n + z * z / (4 * n * n)) / d
    return (max(0.0, c - h), min(1.0, c + h))


def rnd(x):
    return int(math.floor(x + 0.5))


def prop(k, n):
    if n == 0:
        return {"k": 0, "n": 0, "pct": None, "lo": None, "hi": None}
    lo, hi = wilson(k, n)
    return {"k": k, "n": n, "pct": pct(k, n), "lo": rnd(100 * lo), "hi": rnd(100 * hi)}


def q(v):
    return [float(np.percentile(v, 25)), float(np.median(v)), float(np.percentile(v, 75))]


def exact_rx2(ks, ns):
    """Fisher-Freeman-Halton exact P for an r x 2 table: successes ks out of group sizes ns (full enumeration)."""
    K = sum(ks)
    N = sum(ns)
    denom = math.comb(N, K)
    obs = math.prod(math.comb(n, k) for n, k in zip(ns, ks))
    total = 0

    def rec(i, left, acc):
        nonlocal total
        if i == len(ns) - 1:
            if 0 <= left <= ns[i]:
                w = acc * math.comb(ns[i], left)
                if w <= obs:
                    total += w
            return
        rest = sum(ns[i + 1:])
        for k in range(max(0, left - rest), min(ns[i], left) + 1):
            rec(i + 1, left - k, acc * math.comb(ns[i], k))

    rec(0, K, 1)
    return total / denom


def exact_trend(ks, ns, scores=None):
    """Exact 2-sided Cochran-Armitage trend test for ordered groups (permutation distribution of sum(score * k))."""
    scores = scores or list(range(len(ns)))
    K = sum(ks)
    N = sum(ns)
    denom = math.comb(N, K)
    mean = K * sum(s * n for s, n in zip(scores, ns)) / N
    t_obs = abs(sum(s * k for s, k in zip(scores, ks)) - mean)
    total = 0

    def rec(i, left, acc, t):
        nonlocal total
        if i == len(ns) - 1:
            if 0 <= left <= ns[i]:
                if abs(t + scores[i] * left - mean) >= t_obs - 1e-9:
                    total += acc * math.comb(ns[i], left)
            return
        rest = sum(ns[i + 1:])
        for k in range(max(0, left - rest), min(ns[i], left) + 1):
            rec(i + 1, left - k, acc * math.comb(ns[i], k), t + scores[i] * k)

    rec(0, K, 1, 0)
    return total / denom


# -------------------------------------------------------------------------------------------------------------- data
ws = openpyxl.load_workbook(WORKBOOK)["Included"]
hdr = [c.value for c in ws[1]]
T = [dict(zip(hdr, [c.value for c in r])) for r in ws.iter_rows(min_row=2)]
T = [t for t in T if t["Study_ID"]]
N = len(T)

Y = lambda t, k: str(t.get(k)).strip() == "Yes"
col = lambda a: "Reported_" + a.replace(" ", "_").replace("-", "_")
live = lambda t: t["Live_clinical_care"] == "Yes"
pub = lambda t: t["Participant_population"] in ("Patients or public", "Both")
appl = lambda t: t["Applicability"] not in LIMITED
us = lambda t: t["Mainly_US_participants"] == "Yes"
has = lambda t, key, a: a in [x.strip() for x in str(t.get(key) or "").split(";")]
lang_stated = lambda t: str(t["Interaction_language"]).strip() != "Not stated"
num = lambda v: isinstance(v, (int, float)) and not isinstance(v, bool)
label = lambda t: f'{t["First_author"]} {t["Year"]}'

SUB = {"all": T, "live": [t for t in T if live(t)], "notlive": [t for t in T if not live(t)],
       "pub": [t for t in T if pub(t)], "hp": [t for t in T if not pub(t)], "appl": [t for t in T if appl(t)],
       "us": [t for t in T if us(t)], "nonus": [t for t in T if not us(t)],
       "publive": [t for t in T if pub(t) and live(t)], "pubnotlive": [t for t in T if pub(t) and not live(t)]}
R = {"n": N}
for s, S in SUB.items():
    R[f"n_{s}"] = len(S)
    R[f"share_{s}"] = prop(len(S), N)
years = [int(t["Year"]) for t in T]
R["years"] = [min(years), max(years)]
R["pop"] = {k: sum(t["Participant_population"] == k for t in T)
            for k in ("Patients or public", "Health professionals or trainees", "Both", "Clinicians and patient actors")}
assert sum(R["pop"].values()) == N
R["applicability"] = {k: sum(t["Applicability"] == k for t in T)
                      for k in ("Patients or public", "Health professionals or trainees, 20 or more") + LIMITED}
assert sum(R["applicability"].values()) == N
assert all(pub(t) == (t["Applicability"] == "Patients or public") for t in T)
R["n_few"] = R["applicability"]["Fewer than 20 clinicians"]
R["n_actors"] = R["applicability"]["Clinicians and patient actors"]
R["n_limited"] = R["n_few"] + R["n_actors"]
live_clin = [t for t in T if live(t) and not pub(t)]
assert all(t["Patients_described"] in ("Yes", "No") for t in live_clin)
R["live_clinician_trials"] = len(live_clin)
R["live_clinician_trials_patients_described"] = sum(t["Patients_described"] == "Yes" for t in live_clin)

# ------------------------------------------------------------------------------- trial-level indicators, every subset
IND = {
    "sd": lambda t: Y(t, "SD_analysis"),
    "em": lambda t: Y(t, "SD_effect_modification"),
    "it": lambda t: Y(t, "SD_effect_modification") and Y(t, "SD_interaction_test"),
    "presp": lambda t: Y(t, "SD_effect_modification") and Y(t, "SD_prespecified"),
    "sexstrat": lambda t: Y(t, "Sex_stratified_results"),
    "ob": lambda t: Y(t, "Output_bias_assessed"),
    "eq": lambda t: Y(t, "Equity_discussed"),
    "disc_only": lambda t: Y(t, "Equity_discussed") and not Y(t, "SD_analysis"),
    "neither": lambda t: (not Y(t, "Equity_discussed")) and not Y(t, "SD_analysis"),
    "lang": lang_stated,
    "lang_elig": lambda t: Y(t, "Language_eligibility"),
    "other_only": lambda t: Y(t, "Other_subgroups_only"),
    "wh": lambda t: Y(t, "Womens_health_trial"),
    "emdiff": lambda t: Y(t, "EM_difference_described"),
}
for a in ATTRS:
    IND["rep_" + a] = (lambda a: lambda t: Y(t, col(a)))(a)
    IND["an_" + a] = (lambda a: lambda t: has(t, "SD_attributes", a))(a)
    IND["em_" + a] = (lambda a: lambda t: has(t, "EM_attributes", a))(a)
for extra in ("Other sociodemographic", "Not specified"):
    IND["an_" + extra] = (lambda a: lambda t: has(t, "SD_attributes", a))(extra)
    IND["em_" + extra] = (lambda a: lambda t: has(t, "EM_attributes", a))(extra)
for name, f in IND.items():
    for s, S in SUB.items():
        R[f"{name}|{s}"] = prop(sum(1 for t in S if f(t)), len(S))

assert all(Y(t, "SD_effect_modification") for t in T if Y(t, "SD_interaction_test")), "interaction test outside EM"
assert all(Y(t, "SD_analysis") for t in T if Y(t, "SD_effect_modification")), "EM outside SD analysis"
assert [t["Study_ID"] for t in T if Y(t, "SD_prespecified")] == \
       [t["Study_ID"] for t in T if Y(t, "SD_prespecified") and Y(t, "SD_effect_modification")]
for a in ATTRS:
    assert all(has(t, "SD_attributes", a) for t in T if has(t, "EM_attributes", a)), a

# number of characteristics reported per trial (of the 9)
nrep = [sum(Y(t, col(a)) for a in ATTRS) for t in T]
R["nrep"] = {"q": q(nrep), "none": sum(x == 0 for x in nrep), "max": max(nrep)}
R["nrep_pub"] = {"q": q([sum(Y(t, col(a)) for a in ATTRS) for t in SUB["pub"]])}
R["rep_none"] = prop(sum(x == 0 for x in nrep), N)
R["rep_age_and_sex"] = prop(sum(Y(t, col("Age")) and Y(t, col("Sex or gender")) for t in T), N)

# ------------------------------------------------------------------------------------- Table 1: trial characteristics
def size_class(t):
    v = t["N_randomized"]
    if not num(v):
        return "Not reported"
    return "Fewer than 100" if v < 100 else ("100-499" if v < 500 else "500 or more")


def period(t):
    return "2023-2024" if int(t["Year"]) <= 2024 else str(t["Year"])


def popclass(t):
    return {"Patients or public": "Patients or caregivers", "Both": "Patients or caregivers",
            "Health professionals or trainees": "Health professionals or trainees",
            "Clinicians and patient actors": "Physicians and patient actors"}[t["Participant_population"]]


INCOME = {"HIC": "High income", "UMIC": "Upper-middle income", "LMIC": "Lower-middle income", "Mixed": "More than 1 income group"}
CHAR = [
    ("Year of publication", period, ["2023-2024", "2025", "2026"], "trend"),
    ("Location of participants", lambda t: t["Region"], ["United States", "China", "Europe", "Turkey", "Other"], "fisher"),
    ("Country income group", lambda t: INCOME[t["Income_setting"]],
     ["High income", "Upper-middle income", "Lower-middle income", "More than 1 income group"], "fisher"),
    ("Participants", popclass, ["Patients or caregivers", "Health professionals or trainees",
                                "Physicians and patient actors"], "fisher"),
    ("Setting", lambda t: "Live clinical care" if live(t) else "Other", ["Live clinical care", "Other"], "fisher"),
    ("Design", lambda t: t["Trial_design"], ["Parallel", "Crossover or within-subject", "Factorial", "Cluster"], "fisher"),
    ("Participants randomized, No.", size_class, ["Fewer than 100", "100-499", "500 or more", "Not reported"], "trend3"),
    ("Registration", lambda t: t["Registration"],
     ["Prospective, trial registry", "Retrospective or timing not established", "Preregistered outside a trial registry",
      "Not registered"], "fisher"),
]
OUTC = {"race": lambda t: Y(t, col("Race or ethnicity")), "sd": lambda t: Y(t, "SD_analysis"),
        "em": lambda t: Y(t, "SD_effect_modification"), "eq": lambda t: Y(t, "Equity_discussed"),
        "sex": lambda t: Y(t, col("Sex or gender"))}
R["table1"] = []
for name, f, levels, test in CHAR:
    assert all(f(t) in levels for t in T), (name, {f(t) for t in T} - set(levels))
    rows = []
    for lv in levels:
        S = [t for t in T if f(t) == lv]
        row = {"level": lv, "n": len(S), "pct": pct(len(S), N)}
        for o, g in OUTC.items():
            row[o] = prop(sum(1 for t in S if g(t)), len(S))
        rows.append(row)
    assert sum(r["n"] for r in rows) == N
    P = {}
    for o in OUTC:
        use = rows[:3] if test == "trend3" else rows          # trial size: the 3 ordered classes, not "not reported"
        ks, ns = [r[o]["k"] for r in use], [r[o]["n"] for r in use]
        P[o] = exact_trend(ks, ns) if test.startswith("trend") else exact_rx2(ks, ns)
    R["table1"].append({"name": name, "test": test, "rows": rows, "p": P})

# cross-checks of the enumeration against SciPy for the 2 x 2 comparisons
a, b = R["rep_Race or ethnicity|us"], R["rep_Race or ethnicity|nonus"]
R["race_us_p"] = float(fisher_exact([[a["k"], a["n"] - a["k"]], [b["k"], b["n"] - b["k"]]])[1])
assert abs(exact_rx2([a["k"], b["k"]], [a["n"], b["n"]]) - R["race_us_p"]) < 1e-9
for o in ("race", "sd", "em", "eq"):
    x, y_ = [r for r in R["table1"][4]["rows"]]
    assert abs(R["table1"][4]["p"][o] - float(fisher_exact([[x[o]["k"], x[o]["n"] - x[o]["k"]], [y_[o]["k"], y_[o]["n"] - y_[o]["k"]]])[1])) < 1e-9

# patients or public versus health professionals (2 x 2)
def two(o, s1, s2):
    A, B = SUB[s1], SUB[s2]
    ka, kb = sum(1 for t in A if OUTC[o](t)), sum(1 for t in B if OUTC[o](t))
    return float(fisher_exact([[ka, len(A) - ka], [kb, len(B) - kb]])[1])
R["p_race_pub_hp"] = two("race", "pub", "hp")
R["p_em_pub_hp"] = two("em", "pub", "hp")
R["p_em_live"] = two("em", "live", "notlive")
R["p_race_live"] = two("race", "live", "notlive")
R["p_sd_live"] = two("sd", "live", "notlive")

# publication period, further outcomes
per = {lv: [t for t in T if period(t) == lv] for lv in ("2023-2024", "2025", "2026")}
R["period"] = {lv: {"n": len(S), **{o: prop(sum(1 for t in S if g(t)), len(S)) for o, g in OUTC.items()}} for lv, S in per.items()}

# -------------------------------------------------------------------------------------------- race and ethnicity
src = [t["Race_ethnicity_source"] for t in T if Y(t, col("Race or ethnicity"))]
R["race_selfreport"] = prop(sum(s == "Self-report" for s in src), len(src))
RC = [t for t in T if Y(t, col("Race or ethnicity"))]
wus = [float(t["White_pct"]) for t in RC if us(t) and num(t["White_pct"])]
R["white_us"] = {"n": len(wus), "of": sum(1 for t in RC if us(t)), "q": q(wus), "min": min(wus), "max": max(wus),
                 "ge75": sum(x >= 75 for x in wus), "lt50": sum(x < 50 for x in wus)}
wall = [float(t["White_pct"]) for t in RC if num(t["White_pct"])]
R["white_all"] = {"n": len(wall), "q": q(wall)}
R["race_n_nonus"] = sum(1 for t in RC if not us(t))
R["race_us_pub"] = prop(sum(1 for t in SUB["us"] if pub(t) and Y(t, col("Race or ethnicity"))), sum(1 for t in SUB["us"] if pub(t)))

# ------------------------------------------------------------------------------------------------------- language
langs = {}
for t in T:
    for x in str(t["Interaction_language"]).split(";"):
        langs[x.strip()] = langs.get(x.strip(), 0) + 1
R["languages"] = dict(sorted(langs.items(), key=lambda kv: -kv[1]))
R["lang_english"] = prop(sum(1 for t in T if "English" in str(t["Interaction_language"])), N)
R["lang_chinese"] = prop(sum(1 for t in T if "Chinese" in str(t["Interaction_language"])), N)
R["lang_n_languages"] = len([k for k in langs if k != "Not stated"])
# each language is counted once for every trial that used it, so a trial that used 2 languages is counted under both
_lset = lambda t: {x.strip() for x in str(t["Interaction_language"]).split(";")} if lang_stated(t) else set()
R["lang_other"] = prop(sum(1 for t in T if _lset(t) - {"English", "Chinese"}), N)
R["lang_other_languages"] = sorted(set().union(*[_lset(t) for t in T]) - {"English", "Chinese"})
R["lang_two"] = sum(1 for t in T if len(_lset(t)) > 1)
R["lang_en_or_zh"] = prop(sum(1 for t in T if _lset(t) & {"English", "Chinese"}), sum(1 for t in T if lang_stated(t)))
# supplementary files
_ss = [str(t.get("Supplement_status") or "") for t in T]
R["supp_none"] = sum(1 for c in _ss if c == "None")
R["supp_not_retrieved"] = prop(sum(1 for c in _ss if c == "Not retrieved"), N)
R["supp_not_read"] = sum(1 for c in _ss if c == "Not read")

# ------------------------------------------------------------------- effect modification: what was done and found
EM = [t for t in T if Y(t, "SD_effect_modification")]
SD = [t for t in T if Y(t, "SD_analysis")]
assert all(t["EM_difference_described"] in ("Yes", "No") for t in EM)
assert all(t["EM_difference_described"] == "NA" for t in T if t not in EM)
R["it_of_em"] = prop(sum(Y(t, "SD_interaction_test") for t in EM), len(EM))
R["presp_of_em"] = prop(sum(Y(t, "SD_prespecified") for t in EM), len(EM))
R["em_of_sd"] = prop(len(EM), len(SD))
R["sd_not_em"] = len(SD) - len(EM)
R["em_diff"] = prop(sum(Y(t, "EM_difference_described") for t in EM), len(EM))
IT = [t for t in EM if Y(t, "SD_interaction_test")]
NOIT = [t for t in EM if not Y(t, "SD_interaction_test")]
R["em_diff_it"] = prop(sum(Y(t, "EM_difference_described") for t in IT), len(IT))
R["em_diff_noit"] = prop(sum(Y(t, "EM_difference_described") for t in NOIT), len(NOIT))
R["em_n_attrs"] = sorted(len([a for a in ATTRS if has(t, "EM_attributes", a)]) for t in EM)
R["em_pub"] = sum(1 for t in EM if pub(t))
R["em_hp"] = sum(1 for t in EM if not pub(t))
R["em_live"] = sum(1 for t in EM if live(t))
R["em_trials"] = [label(t) for t in EM]
R["em_ids"] = [t["Study_ID"] for t in EM]
R["em_diff_trials"] = [label(t) for t in EM if Y(t, "EM_difference_described")]
R["presp_trials"] = [label(t) for t in T if Y(t, "SD_prespecified")]
R["ob_trials"] = [label(t) for t in T if Y(t, "Output_bias_assessed")]
R["em_race_trials"] = [label(t) for t in EM if has(t, "EM_attributes", "Race or ethnicity")]
R["em_race_us"] = sum(1 for t in EM if has(t, "EM_attributes", "Race or ethnicity") and us(t))
# trials in which the only characteristic examined was the country of enrollment (trials enrolling in more than 1 country)
CTRY = [t for t in EM if str(t["EM_attributes"]).strip() == "Place of residence" and "ountr" in str(t["EM_characteristics"])]
R["em_country_trials"] = [label(t) for t in CTRY]
_nc = [t for t in EM if t not in CTRY]
R["em_nocountry"] = prop(len(_nc), N)
R["it_nocountry"] = prop(sum(Y(t, "SD_interaction_test") for t in _nc), N)
R["presp_nocountry"] = prop(sum(Y(t, "SD_prespecified") for t in _nc), N)
R["emdiff_nocountry"] = prop(sum(Y(t, "EM_difference_described") for t in _nc), len(_nc))

# ------------------------------------------------------------------------------------------------------ sample size
nn = lambda S: [t["N_randomized"] for t in S if num(t["N_randomized"])]
R["size_all"] = {"n": len(nn(T)), "q": q(nn(T)), "min": min(nn(T)), "max": max(nn(T))}
R["size_em"] = {"n": len(nn(EM)), "q": q(nn(EM))}
NOEM = [t for t in T if not Y(t, "SD_effect_modification")]
R["size_noem"] = {"n": len(nn(NOEM)), "q": q(nn(NOEM))}
R["size_p"] = float(mannwhitneyu(nn(EM), nn(NOEM), alternative="two-sided")[1])
for s_, S_ in SUB.items():
    R[f"size|{s_}"] = {"n": len(nn(S_)), "q": q(nn(S_))}
R["size_lt100"] = prop(sum(1 for t in T if num(t["N_randomized"]) and t["N_randomized"] < 100), len(nn(T)))

# ---------------------------------------------------------------------------------------------- sex and gender
pfv = lambda S: [float(t["Percent_female"]) for t in S if num(t["Percent_female"])]
mixed = [x for x in pfv(T) if 0 < x < 100]
R["pf"] = {"n": len(pfv(T)), "q": q(pfv(T))}
R["pf_mixed"] = {"n": len(mixed), "q": q(mixed)}
R["pf_single_sex"] = len(pfv(T)) - len(mixed)
R["pf_lt40"] = prop(sum(x < 40 for x in mixed), len(mixed))
R["pf_gt60"] = prop(sum(x > 60 for x in mixed), len(mixed))
for s_, S_ in SUB.items():
    v_ = pfv(S_)
    R[f"pf|{s_}"] = {"n": len(v_), "q": q(v_) if v_ else None}
R["sex_term"] = {k: sum(t["Sex_gender_term"] == k for t in T) for k in ("Sex", "Gender", "Both", "Unclear", "NA")}
R["women_only"] = sum(1 for t in T if num(t["Percent_female"]) and float(t["Percent_female"]) == 100)

# --------------------------------------------- recruitment, eligibility and age: patient or public trials (Table 2)
P = SUB["pub"]
REC = ["Clinical setting", "Online research panel or crowdsourcing platform", "Other online recruitment",
       "University or school", "Other or mixed"]
assert all(t["Recruitment_route"] in REC for t in P), {t["Recruitment_route"] for t in P}
assert all(t["Recruitment_route"] == "NA" for t in T if not pub(t))
ELIG = {"elig_lang": lambda t: Y(t, "Language_eligibility"),
        "elig_dev": lambda t: Y(t, "Elig_device_or_internet"),
        "elig_lit": lambda t: Y(t, "Elig_literacy"),
        "elig_cog": lambda t: Y(t, "Elig_cognitive_or_psychiatric"),
        "elig_sens": lambda t: Y(t, "Elig_sensory_or_physical"),
        "elig_agemax": lambda t: num(t["Elig_age_upper"]),
        "elig_impair": lambda t: Y(t, "Elig_cognitive_or_psychiatric") or Y(t, "Elig_sensory_or_physical"),
        "elig_ns": lambda t: str(t["Elig_device_or_internet"]) == "Not stated"}
ELIG["elig_any"] = lambda t: any(ELIG[k](t) for k in ("elig_lang", "elig_dev", "elig_lit", "elig_cog", "elig_sens", "elig_agemax"))
ELIG["online"] = lambda t: t["Recruitment_route"] in REC[1:3]
ELIG["dev_or_online"] = lambda t: ELIG["elig_dev"](t) or ELIG["online"](t)
for key in ("pub", "publive", "pubnotlive"):
    S = SUB[key]
    for r_ in REC:
        R[f"rec_{r_}|{key}"] = prop(sum(1 for t in S if t["Recruitment_route"] == r_), len(S))
    for name, f in ELIG.items():
        R[f"{name}|{key}"] = prop(sum(1 for t in S if f(t)), len(S))
    ages = [float(t["Age_average"]) for t in S if num(t["Age_average"])]
    R[f"age|{key}"] = {"n": len(ages), "q": q(ages), "min": min(ages), "max": max(ages),
                       "ge65": sum(x >= 65 for x in ages), "ge60": sum(x >= 60 for x in ages), "lt18": sum(x < 18 for x in ages),
                       "lt30": sum(x < 30 for x in ages)}
    R[f"rep_race|{key}"] = R[f"rep_Race or ethnicity|{key}"]
assert all(t["Elig_device_or_internet"] == "NA" for t in T if not pub(t))
ups = sorted(int(t["Elig_age_upper"]) for t in P if num(t["Elig_age_upper"]))
R["age_upper"] = {"n": len(ups), "values": ups, "le65": sum(x <= 65 for x in ups)}
R["minors_eligible"] = sorted(label(t) for t in P if (num(t["Elig_age_lower"]) and t["Elig_age_lower"] < 18)
                              or (num(t["Age_average"]) and t["Age_average"] < 18))
R["age_not_avg"] = len(P) - R["age|pub"]["n"]
R["p_dev_live"] = float(fisher_exact([[R["elig_dev|publive"]["k"], R["n_publive"] - R["elig_dev|publive"]["k"]],
                                      [R["elig_dev|pubnotlive"]["k"], R["n_pubnotlive"] - R["elig_dev|pubnotlive"]["k"]]])[1])
R["p_impair_live"] = float(fisher_exact([[R["elig_impair|publive"]["k"], R["n_publive"] - R["elig_impair|publive"]["k"]],
                                         [R["elig_impair|pubnotlive"]["k"], R["n_pubnotlive"] - R["elig_impair|pubnotlive"]["k"]]])[1])
# disability: reported in none, yet excluded by eligibility in how many
R["rep_disability_and_impair"] = sum(1 for t in P if ELIG["elig_impair"](t) and Y(t, col("Disability")))
R["us_ids"] = sorted(t["Study_ID"] for t in SUB["us"])

# ---------------------------------------- all trials that met the search criteria (before the restriction to clinical medicine)
wsx = openpyxl.load_workbook(WORKBOOK)["Outside_clinical_medicine"]
hx = [c.value for c in wsx[1]]
X = [dict(zip(hx, [c.value for c in r])) for r in wsx.iter_rows(min_row=2)]
X = [t for t in X if t["Study_ID"]]
A = T + X
R["excl"] = {"n": len(X)}
R["all"] = {"n": len(A)}
for key_, f_ in (("race", lambda t: Y(t, col("Race or ethnicity"))), ("em", lambda t: Y(t, "SD_effect_modification")),
                 ("language", lambda t: Y(t, col("Language"))), ("disability", lambda t: Y(t, col("Disability"))),
                 ("em_race", lambda t: Y(t, "SD_effect_modification") and has(t, "EM_attributes", "Race or ethnicity")),
                 ("sex", lambda t: Y(t, col("Sex or gender"))), ("sd", lambda t: Y(t, "SD_analysis")),
                 ("it", lambda t: Y(t, "SD_effect_modification") and Y(t, "SD_interaction_test"))):
    R["excl"][key_] = prop(sum(1 for t in X if f_(t)), len(X))
    R["all"][key_] = prop(sum(1 for t in A if f_(t)), len(A))
_a, _b = R["rep_Race or ethnicity|all"], R["excl"]["race"]
R["p_race_incl_excl"] = float(fisher_exact([[_a["k"], _a["n"] - _a["k"]], [_b["k"], _b["n"] - _b["k"]]])[1])
_ux = [t for t in A if t["Mainly_US_participants"] == "Yes"]
R["all"]["race_us"] = prop(sum(1 for t in _ux if Y(t, col("Race or ethnicity"))), len(_ux))
_nx = [t for t in A if t["Mainly_US_participants"] != "Yes"]
R["all"]["race_nonus"] = prop(sum(1 for t in _nx if Y(t, col("Race or ethnicity"))), len(_nx))
R["journals"] = len({t["Journal"] for t in T})

json.dump(R, open(OUT, "w"), indent=1, ensure_ascii=False)


# ------------------------------------------------------------------------------------------------------------- print
def show(key):
    v = R[key]
    return f'{v["k"]}/{v["n"]} ({v["pct"]}%; {v["lo"]}-{v["hi"]})'


print(f"Trials {N}; live {R['n_live']}; pub {R['n_pub']} (live {R['n_publive']}, not live {R['n_pubnotlive']}); hp {R['n_hp']}; US {R['n_us']}; sens {R['n_appl']}")
for blk in R["table1"]:
    print(f"\n{blk['name']}  [P race {blk['p']['race']:.4f} | sd {blk['p']['sd']:.4f} | em {blk['p']['em']:.4f} | eq {blk['p']['eq']:.4f}]  ({blk['test']})")
    for r_ in blk["rows"]:
        print(f"   {r_['level']:42s} {r_['n']:2d} ({r_['pct']:2d}%) | race {r_['race']['k']:2d} ({r_['race']['pct']}%) | sd {r_['sd']['k']:2d} ({r_['sd']['pct']}%) | em {r_['em']['k']:2d} ({r_['em']['pct']}%) | eq {r_['eq']['k']:2d} ({r_['eq']['pct']}%)")
print("\nreported characteristics per trial", R["nrep"], "| none", show("rep_none"), "| age and sex", show("rep_age_and_sex"))
for a in ATTRS:
    print(f"{a:28s} rep {show('rep_' + a + '|all'):26s} pub {show('rep_' + a + '|pub'):26s} hp {show('rep_' + a + '|hp'):24s} an {R['an_' + a + '|all']['k']:2d} em {R['em_' + a + '|all']['k']:2d}")
for k in ("sd", "em", "it", "presp", "sexstrat", "ob", "eq", "disc_only", "neither", "lang", "lang_elig", "other_only", "wh"):
    print(f"{k:10s} all {show(k + '|all'):26s} live {show(k + '|live'):24s} pub {show(k + '|pub'):24s} hp {show(k + '|hp'):22s} appl {show(k + '|appl')}")
print("P: race pub/hp", R["p_race_pub_hp"], "| em pub/hp", R["p_em_pub_hp"], "| em live", R["p_em_live"], "| race live", R["p_race_live"], "| race US", R["race_us_p"])
print("race self-report", show("race_selfreport"), "| White % in US trials", R["white_us"], "| US pub race", show("race_us_pub"))
print("languages", R["languages"], "| English", show("lang_english"), "| Chinese", show("lang_chinese"), "| other", show("lang_other"), "| n languages", R["lang_n_languages"])
print("EM: interaction", show("it_of_em"), "| prespecified", show("presp_of_em"), "| of SD", show("em_of_sd"), "| difference described", show("em_diff"),
      "| with test", show("em_diff_it"), "| without test", show("em_diff_noit"), "| pub/hp/live", R["em_pub"], R["em_hp"], R["em_live"])
print("EM difference trials", R["em_diff_trials"], "| race EM", R["em_race_trials"], R["em_race_us"])
print("size all", R["size_all"], "| EM", R["size_em"], "| no EM", R["size_noem"], "| P", R["size_p"], "| <100", show("size_lt100"))
print("pf", R["pf"], "mixed", R["pf_mixed"], "single sex", R["pf_single_sex"], "women only", R["women_only"], "<40", show("pf_lt40"), ">60", show("pf_gt60"), "terms", R["sex_term"])
print("\nPatients or public trials")
for key in ("pub", "publive", "pubnotlive"):
    print(" ", key, "n", R[f"n_{key}"])
    print("    recruitment:", {r_: R[f"rec_{r_}|{key}"]["k"] for r_ in REC})
    print("    eligibility:", {name: f'{R[f"{name}|{key}"]["k"]} ({R[f"{name}|{key}"]["pct"]}%)' for name in ELIG})
    print("    age:", R[f"age|{key}"], "| pf", R[f"pf|{key}"])
print("upper age limits", R["age_upper"], "| minors eligible", R["minors_eligible"], "| P dev live", R["p_dev_live"], "| P impair live", R["p_impair_live"])
print("period", {k: {o: f'{v[o]["k"]}/{v["n"]}' for o in OUTC} for k, v in R["period"].items()})
