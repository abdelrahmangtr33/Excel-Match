"""Normalization, core-token extraction, scoring and tiers for family matching.

Pure functions only: no file I/O, so the module stays unit-testable.
Lexicons below are the single place to extend when new component or
material keywords show up in real libraries.
"""

import re
import unicodedata

from rapidfuzz import fuzz

# Component words that identify what a family actually IS.
# Canonical form = lowercase alphanumerics only ("BallValve" -> "ballvalve").
COMPONENT_LEXICON = {
    "hanger", "support", "ballvalve", "valve", "gatevalve", "globevalve",
    "checkvalve", "butterflyvalve", "damper", "diffuser", "grille",
    "louvre", "louver", "cap", "bend", "elbow", "reducer", "tee",
    "coupling", "union", "flange", "strainer", "pump", "fan", "coil",
    "filter", "silencer", "trap", "outlet", "inlet", "flex", "connector",
    "sleeve", "anchor", "clamp", "bracket", "pipe", "duct", "fitting",
    "tray", "uv", "puddleflange", "flangeadaptor", "flangeadapter",
    "solenoidvalve", "solenoidalvalve", "returnvalve",
}

# Materials that make two families DIFFERENT when both are present.
MATERIAL_LEXICON = {
    "granite", "marble", "porcelain", "gunite", "plaster", "ceramic",
    "copper", "brass", "bronze", "aluminium", "aluminum", "hdpe", "upvc",
    "pvc", "gi", "galvanized", "stainless", "steel", "iron", "concrete",
    "wood", "glass", "fiberglass", "rubber", "epdm",
}

# Type-part words that carry no distinguishing meaning.
GENERIC_TYPE_WORDS = {"standard", "default", "typical", "normal", "type", "generic",
                      "none", "non", "essential", "radius", "model"}

HIGH_THRESHOLD = 92.0
MEDIUM_THRESHOLD = 78.0
AMBIGUOUS_GAP = 3.0
# An identical family name with a different size is the same family, so it must
# rank above any record that only shares the generic core word.
FAMILY_NAME_MATCH_SCORE = 98.0

# No leading \b: sizes are often glued to a word ("BallValve63mm").
_SIZE_RE = re.compile(r"\d+(\.\d+)?\s*(mm|cm|m|in|inch|\"|dn)\b")
# Unit-first nominal sizes: DN75, DN110...
_SIZE_PREFIX_RE = re.compile(r"\b(mm|cm|in|inch|dn)\d+(\.\d+)?\b")
_DOTTED_CODE_RE = re.compile(r"\b[a-z0-9]+\.\d+\b")
_BARE_NUMBER_RE = re.compile(r"\b\d+(\.\d+)?\b")
_CAMEL_RE = re.compile(r"(?<=[a-z0-9])(?=[A-Z])")


def normalize(text):
    """Case/unicode/punctuation-normalized form. Used for matching only."""
    if text is None:
        return ""
    s = unicodedata.normalize("NFKC", str(text))
    s = _CAMEL_RE.sub(" ", s)
    s = s.lower().replace("–", "-").replace("—", "-").replace("_", "-")
    s = re.sub(r"\s+", " ", s).strip()
    return s


def split_family_type(value):
    """Split 'Family: Type' on the LAST colon. Type part wins when present."""
    s = normalize(value)
    if ":" in s:
        fam, typ = s.rsplit(":", 1)
        return fam.strip(), typ.strip()
    return s, ""


def canonical(text):
    """Alphanumerics-only comparison key."""
    return re.sub(r"[^a-z0-9]", "", normalize(text))


def clean_tokens(text):
    """Tokens with sizes, dotted codes, bare numbers and prefix chains removed."""
    s = normalize(text)
    s = _SIZE_RE.sub(" ", s)
    s = _SIZE_PREFIX_RE.sub(" ", s)
    s = _DOTTED_CODE_RE.sub(" ", s)
    s = s.replace(".", " ")
    tokens = [t for t in re.split(r"[-\s]+", s) if t]
    tokens = [t for t in tokens if not _BARE_NUMBER_RE.fullmatch(t)]
    tokens = [t for t in tokens if t not in GENERIC_TYPE_WORDS]
    # Strip leading prefix chains (ama-sp-ps-..., abt-wf-pa-...) but never
    # strip a token that is itself a known component word.
    while len(tokens) > 1 and len(tokens[0]) <= 3 and canonical(tokens[0]) not in COMPONENT_LEXICON:
        tokens.pop(0)
    return tokens


def material_key(text):
    mats = set()
    for tok in re.split(r"[^a-z0-9]+", normalize(text)):
        if tok in MATERIAL_LEXICON:
            mats.add(tok)
    return mats


def _pick_component(tokens):
    # The distinguishing noun usually sits at the END of the name:
    # "CableTrayHorizontalBend" -> bend (not tray).
    words = [re.sub(r"\d+$", "", canonical(tok)) for tok in tokens]
    for width in range(min(3, len(words)), 0, -1):
        phrases = ["".join(words[start:start + width])
                   for start in range(len(words) - width + 1)]
        hits = [phrase for phrase in phrases if phrase in COMPONENT_LEXICON]
        if hits:
            return hits[-1]
    longest = ""
    for tok in tokens:
        c = canonical(tok)
        if len(c) >= 4 and len(c) > len(longest):
            longest = c
    return longest


def extract_core(family_and_type):
    """Return dict(core, cores, core_source, materials).

    cores = up to two component words: one from the Type part, one from the
    family name. A size glued to a word ("BallValve63mm") can degrade the
    Type part down to a generic stem ("valve"), so the family part is kept
    as a second opinion ("ballvalve") and intersection decides equality.
    """
    fam, typ = split_family_type(family_and_type)
    typ_core = _pick_component(clean_tokens(typ))
    fam_core = _pick_component(clean_tokens(fam))
    cores = []
    for c in (typ_core, fam_core):
        if c and c not in cores:
            cores.append(c)
    if fam_core in COMPONENT_LEXICON and typ_core in COMPONENT_LEXICON \
            and fam_core != typ_core and fam_core not in ("valve", "flange") \
            and any(noun in fam_core and noun in typ_core for noun in ("valve", "flange")):
        cores = [fam_core]
    cores = [core for core in cores if not (
        core in ("valve", "flange") and any(
            other != core and core in other and other in COMPONENT_LEXICON for other in cores))]
    primary = cores[0] if cores else ""
    return {"core": primary, "cores": cores,
            "core_source": "type" if primary and primary == typ_core else "family",
            "materials": sorted(material_key(family_and_type))}


def score_pair(target_value, record):
    """Score one target 'Family and Type' against one library record.

    Returns 0.0 immediately on a hard material conflict.
    record must carry family_and_type_norm, core, materials.
    """
    t_norm = normalize(target_value)
    r_norm = record.get("family_and_type_norm", "")
    if t_norm and t_norm == r_norm:
        return 100.0

    t_info = extract_core(target_value)
    t_mats = set(t_info["materials"])
    r_mats = set(record.get("materials", []))
    if t_mats and r_mats and t_mats.isdisjoint(r_mats):
        return 0.0

    # Same name before the colon means the same family even when the size or
    # thickness in the type differs; a different component sharing the generic
    # core word ("valve", "fitting") must never tie with it.
    t_family, _ = split_family_type(target_value)
    r_family, _ = split_family_type(record.get("family_and_type_raw", r_norm))
    if t_family and r_family and normalize(t_family) == normalize(r_family):
        return FAMILY_NAME_MATCH_SCORE

    t_cores = t_info["cores"]
    r_cores = record.get("cores") or ([record["core"]] if record.get("core") else [])
    if t_cores and r_cores and not set(t_cores).isdisjoint(r_cores):
        return 97.0

    core_fuzz = max((fuzz.ratio(tc, rc) for tc in t_cores for rc in r_cores),
                    default=0.0)
    t_clean = " ".join(clean_tokens(target_value))
    r_clean = " ".join(clean_tokens(record.get("family_and_type_raw", r_norm)))
    full_fuzz = fuzz.token_sort_ratio(t_clean, r_clean) if (t_clean and r_clean) else 0.0
    return round(0.65 * core_fuzz + 0.35 * full_fuzz, 2)


def classify(target_value, records):
    """Rank all records against the target.

    records: dict record_id -> record. Returns list of
    (record_id, score) sorted best-first.
    """
    scored = [(rid, score_pair(target_value, rec)) for rid, rec in records.items()]
    scored.sort(key=lambda x: x[1], reverse=True)
    return scored


def decide(scored):
    """Turn a ranked list into (tier, chosen_record_id).

    HIGH/MEDIUM are fillable; AMBIGUOUS and NO_MATCH stay blank.
    An exact normalized match is unique by construction, so it wins before the
    ambiguity check — otherwise every family sharing a generic core (casework,
    floor, panel) would veto its own perfect match.
    """
    if not scored or scored[0][1] < MEDIUM_THRESHOLD:
        return "NO_MATCH", None
    if scored[0][1] >= 99.999:
        return "HIGH", scored[0][0]
    if len(scored) > 1 and scored[1][1] >= ambiguity_threshold(scored[0][1]):
        return "AMBIGUOUS", None
    if scored[0][1] >= HIGH_THRESHOLD:
        return "HIGH", scored[0][0]
    return "MEDIUM", scored[0][0]


def ambiguity_threshold(best_score):
    return max(MEDIUM_THRESHOLD, best_score - AMBIGUOUS_GAP)


def review_candidates(scored, tier):
    if tier == "AMBIGUOUS":
        return ambiguous_candidates(scored)
    if tier == "MEDIUM":
        return [(rid, score) for rid, score in scored[:3] if score >= MEDIUM_THRESHOLD]
    return []


def ambiguous_candidates(scored):
    if not scored:
        return []
    cutoff = ambiguity_threshold(scored[0][1])
    return [(rid, score) for rid, score in scored if score >= cutoff]
