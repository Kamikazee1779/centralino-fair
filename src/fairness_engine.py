from __future__ import annotations

"""Greedy fairness engine for weekly Centralino recommendations (V3).

V3 keeps the core architecture stable:
1. deterministic greedy weekly sweep;
2. parser remains the single source of workbook truth;
3. immediate simulation updates during the weekly run;
4. configuration-driven scoring.

What V3 changes
---------------
This version addresses the operational feedback gathered after field testing:
- prefer blocks of 2-3 hours over isolated 1-hour assignments;
- strongly discourage sending the same person twice in the same day;
- keep blocks extendable when the next contiguous slot(s) make sense;
- preserve the existing CSV contract so downstream scripts keep working.

Important design choice
-----------------------
This is *not* a global optimizer. It remains a greedy engine, but with richer
local heuristics. That keeps the codebase and the two-EXE workflow stable while
substantially improving practical assignment quality.
"""

from dataclasses import dataclass
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Tuple
import argparse
import csv
import json

from parser_excel import ParseResult, Person, Slot, parse_weekly_workbook


# ---------------------------------------------------------------------------
# Data structures
# ---------------------------------------------------------------------------


@dataclass
class PersonState:
    """Mutable state for one person during a weekly simulation run."""

    name: str
    category: str
    fairness_weight: float
    historical_minutes: int
    active: bool
    simulated_week_minutes: int = 0


@dataclass(frozen=True)
class CandidateEvaluation:
    """Detailed score breakdown for one candidate on one slot."""

    person_name: str
    category: str
    slot_id: str
    score: float
    projected_effective_load: float
    daily_minutes_before_slot: int
    projected_block_minutes: int
    future_contiguous_minutes: int
    projected_total_potential_block_minutes: int
    daily_blocks_before_slot: int
    opens_new_daily_block: bool
    block_penalty: float
    day_penalty: float
    continuity_bonus: float
    preferred_block_bonus: float
    isolated_slot_penalty: float
    second_visit_penalty: float


@dataclass(frozen=True)
class RecommendationRow:
    """Main weekly recommendation row.

    Keeps the existing CSV contract intact so downstream layers continue to work.
    """

    slot_global_id: int
    slot_id: str
    giorno: str
    slot_giorno_idx: int
    ora_inizio: str
    ora_fine: str
    durata_min: int
    coperto_da_franceliz: bool
    necessita_copertura: bool
    raccomandato: str
    alternativa_1: str
    alternativa_2: str
    score_raccomandato: str
    score_alt_1: str
    score_alt_2: str
    opzione_1: str
    opzione_2: str
    opzione_3: str
    opzione_4: str
    score_opzione_1: str
    score_opzione_2: str
    score_opzione_3: str
    score_opzione_4: str
    assegnato_finale: str
    scelta_predefinita: str
    stato_slot: str
    note: str


@dataclass(frozen=True)
class ReviewOptionRow:
    """Compact support table for the human-review workbook."""

    slot_global_id: int
    slot_id: str
    giorno: str
    slot_giorno_idx: int
    ora_inizio: str
    ora_fine: str
    durata_min: int
    stato_slot: str
    candidate_pool_size: int
    opzione_1: str
    opzione_2: str
    opzione_3: str
    opzione_4: str
    score_opzione_1: str
    score_opzione_2: str
    score_opzione_3: str
    score_opzione_4: str
    scelta_predefinita: str
    note: str


# ---------------------------------------------------------------------------
# Configuration and state loading
# ---------------------------------------------------------------------------

REVIEW_SCOPERTO_LABEL = "SCOPERTO"
DEFAULT_MAX_ALTERNATIVES = 2

DEFAULT_PARAMS = {
    # Existing V2 parameters
    "coeff_giornaliero": 0.4,
    "soglia_blocco_1_min": 120,
    "penalita_blocco_1": 120,
    "soglia_blocco_2_min": 180,
    "penalita_blocco_2": 360,
    "soglia_giornata_soft_min": 180,
    "penalita_giornata_soft": 80,
    "max_alternative_da_salvare": 2,
    # New V3 parameters
    "soglia_blocco_preferito_min": 120,
    "soglia_blocco_preferito_max_min": 180,
    "soglia_blocco_isolato_max_min": 60,
    "lookahead_slot_contigui": 2,
    "bonus_estensione_blocco": -70,
    "bonus_blocco_target_2_3_ore": -110,
    "bonus_blocco_potenziale_2_3_ore": -60,
    "penalita_blocco_isolato": 85,
    "penalita_seconda_visita_stesso_giorno": 950,
}


def load_fairness_config(config_path: str | Path) -> dict:
    """Load fairness parameters from JSON and validate required keys.

    V3 accepts the original V2 config and transparently backfills new V3 keys
    with safe defaults. This keeps the migration minimally intrusive while still
    allowing explicit tuning in ``config_fairness.json``.
    """
    config_path = Path(config_path)
    if not config_path.exists():
        raise FileNotFoundError(f"Fairness config not found: {config_path}")

    with config_path.open("r", encoding="utf-8") as f:
        config = json.load(f)

    try:
        weights = config["pesi_categoria"]
        params = config["parametri"]
    except KeyError as exc:
        raise KeyError(
            "Config JSON is missing required top-level keys 'pesi_categoria' or 'parametri'."
        ) from exc

    required_categories = {"primo_anno", "secondo_anno"}
    missing_categories = required_categories - set(weights)
    if missing_categories:
        raise ValueError(
            f"Config is missing category weights for: {sorted(missing_categories)}"
        )

    for key, value in DEFAULT_PARAMS.items():
        params.setdefault(key, value)

    required_param_keys = set(DEFAULT_PARAMS)
    missing_params = required_param_keys - set(params)
    if missing_params:
        raise ValueError(
            f"Config is missing required parameters after default merge: {sorted(missing_params)}"
        )

    return config



def _parse_boolish_csv(value: str) -> bool:
    text = str(value).strip().lower()
    return text in {"1", "true", "vero", "yes", "si", "sì"}



def load_people_state(state_csv_path: str | Path, config: dict) -> Dict[str, PersonState]:
    """Load historical state from ``stato_persone.csv``.

    Required columns:
    - nome
    - categoria
    - minuti_accumulati
    - attivo

    Optional columns:
    - peso_equita
    """
    state_csv_path = Path(state_csv_path)
    if not state_csv_path.exists():
        raise FileNotFoundError(f"State CSV not found: {state_csv_path}")

    weights_by_category = config["pesi_categoria"]
    state: Dict[str, PersonState] = {}

    with state_csv_path.open("r", encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        required_columns = {"nome", "categoria", "minuti_accumulati", "attivo"}
        missing_columns = required_columns - set(reader.fieldnames or [])
        if missing_columns:
            raise ValueError(
                f"State CSV is missing required columns: {sorted(missing_columns)}"
            )

        for row in reader:
            name = row["nome"].strip()
            category = row["categoria"].strip()
            if category not in weights_by_category:
                raise ValueError(
                    f"Unknown category '{category}' for person '{name}' in state CSV."
                )

            weight_raw = (row.get("peso_equita") or "").strip()
            fairness_weight = (
                float(weight_raw) if weight_raw else float(weights_by_category[category])
            )
            if fairness_weight <= 0:
                raise ValueError(
                    f"Non-positive fairness weight for person '{name}': {fairness_weight}"
                )

            state[name] = PersonState(
                name=name,
                category=category,
                fairness_weight=fairness_weight,
                historical_minutes=int(row["minuti_accumulati"]),
                active=_parse_boolish_csv(row["attivo"]),
            )

    if not state:
        raise ValueError("State CSV produced no people.")

    return state


# ---------------------------------------------------------------------------
# Consistency validation
# ---------------------------------------------------------------------------


def validate_state_matches_parser(parsed_people: Iterable[Person], state: Dict[str, PersonState]) -> None:
    """Fail early if workbook people and historical state diverge."""
    parser_people = {p.name: p for p in parsed_people}
    parser_names = set(parser_people)
    state_names = set(state)

    missing_in_state = sorted(parser_names - state_names)
    extra_in_state = sorted(state_names - parser_names)

    messages = []
    if missing_in_state:
        messages.append(
            "These people exist in the weekly workbook but not in stato_persone.csv: "
            + ", ".join(missing_in_state)
        )
    if extra_in_state:
        messages.append(
            "These people exist in stato_persone.csv but not in the weekly workbook: "
            + ", ".join(extra_in_state)
        )

    category_mismatches = []
    for name in sorted(parser_names & state_names):
        if parser_people[name].category != state[name].category:
            category_mismatches.append(
                f"{name}: parser={parser_people[name].category}, state={state[name].category}"
            )

    if category_mismatches:
        messages.append(
            "Category mismatches between workbook and stato_persone.csv: "
            + "; ".join(category_mismatches)
        )

    if messages:
        raise ValueError("\n".join(messages))


# ---------------------------------------------------------------------------
# Scoring helpers
# ---------------------------------------------------------------------------


def _is_same_day_contiguous(previous_slot: Optional[Slot], slot: Slot) -> bool:
    if previous_slot is None:
        return False
    return previous_slot.day == slot.day and previous_slot.end_time == slot.start_time



def _projected_block_minutes_if_assigned(
    slot: Slot,
    previous_assigned_slot_by_person: Dict[str, Optional[Slot]],
    current_block_minutes_by_person: Dict[str, int],
    person_name: str,
) -> int:
    """Return the projected consecutive block length if this person gets the slot."""
    previous_slot = previous_assigned_slot_by_person.get(person_name)
    if _is_same_day_contiguous(previous_slot, slot):
        return current_block_minutes_by_person.get(person_name, 0) + slot.duration_minutes
    return slot.duration_minutes



def _future_contiguous_minutes_if_candidate_keeps_going(
    ordered_slots: List[Slot],
    slot_index: int,
    slot: Slot,
    person_name: str,
    parsed: ParseResult,
    params: dict,
) -> int:
    """Estimate immediate contiguous future minutes for the same candidate.

    This is a *lookahead heuristic*, not a commitment. We only inspect the next
    contiguous slots of the same day that:
    - still require human coverage;
    - are declared available for the candidate.

    The goal is to reward assignments that naturally open or extend a 2-3h block.
    """
    max_lookahead_slots = int(params.get("lookahead_slot_contigui", 2))
    future_minutes = 0
    previous = slot

    for next_index in range(slot_index + 1, min(len(ordered_slots), slot_index + 1 + max_lookahead_slots)):
        nxt = ordered_slots[next_index]
        if nxt.day != slot.day:
            break
        if previous.end_time != nxt.start_time:
            break
        if parsed.franceliz_coverage.get(nxt.slot_id, False):
            break
        if not parsed.availability[person_name][nxt.slot_id]:
            break

        future_minutes += nxt.duration_minutes
        previous = nxt

    return future_minutes



def _block_penalty(projected_block_minutes: int, params: dict) -> float:
    if projected_block_minutes > params["soglia_blocco_2_min"]:
        return float(params["penalita_blocco_2"])
    if projected_block_minutes > params["soglia_blocco_1_min"]:
        return float(params["penalita_blocco_1"])
    return 0.0



def _day_penalty(daily_minutes_before_slot: int, params: dict) -> float:
    if daily_minutes_before_slot >= params["soglia_giornata_soft_min"]:
        return float(params["penalita_giornata_soft"])
    return 0.0



def _continuity_bonus(is_contiguous_extension: bool, params: dict) -> float:
    return float(params["bonus_estensione_blocco"]) if is_contiguous_extension else 0.0



def _preferred_block_bonus(
    projected_block_minutes: int,
    projected_total_potential_block_minutes: int,
    params: dict,
) -> float:
    preferred_min = int(params["soglia_blocco_preferito_min"])
    preferred_max = int(params["soglia_blocco_preferito_max_min"])

    if preferred_min <= projected_block_minutes <= preferred_max:
        return float(params["bonus_blocco_target_2_3_ore"])

    if (
        projected_block_minutes < preferred_min
        and preferred_min <= projected_total_potential_block_minutes <= preferred_max
    ):
        return float(params["bonus_blocco_potenziale_2_3_ore"])

    return 0.0



def _isolated_slot_penalty(
    projected_block_minutes: int,
    future_contiguous_minutes: int,
    is_contiguous_extension: bool,
    params: dict,
) -> float:
    if is_contiguous_extension:
        return 0.0

    if (
        projected_block_minutes <= int(params["soglia_blocco_isolato_max_min"])
        and future_contiguous_minutes == 0
    ):
        return float(params["penalita_blocco_isolato"])

    return 0.0



def _second_visit_penalty(
    daily_blocks_before_slot: int,
    is_contiguous_extension: bool,
    params: dict,
) -> tuple[float, bool]:
    opens_new_daily_block = not is_contiguous_extension
    if daily_blocks_before_slot >= 1 and opens_new_daily_block:
        return float(params["penalita_seconda_visita_stesso_giorno"]), True
    return 0.0, opens_new_daily_block



def evaluate_candidate(
    *,
    slot: Slot,
    slot_index: int,
    ordered_slots: List[Slot],
    parsed: ParseResult,
    state: PersonState,
    daily_minutes_by_person_day: Dict[Tuple[str, str], int],
    daily_block_count_by_person_day: Dict[Tuple[str, str], int],
    previous_assigned_slot_by_person: Dict[str, Optional[Slot]],
    current_block_minutes_by_person: Dict[str, int],
    config: dict,
) -> CandidateEvaluation:
    """Compute the fairness score for one candidate on one slot."""
    params = config["parametri"]

    daily_key = (state.name, slot.day)
    daily_minutes_before_slot = daily_minutes_by_person_day.get(daily_key, 0)
    daily_blocks_before_slot = daily_block_count_by_person_day.get(daily_key, 0)

    projected_effective_load = (
        state.historical_minutes + state.simulated_week_minutes + slot.duration_minutes
    ) / state.fairness_weight

    projected_block_minutes = _projected_block_minutes_if_assigned(
        slot=slot,
        previous_assigned_slot_by_person=previous_assigned_slot_by_person,
        current_block_minutes_by_person=current_block_minutes_by_person,
        person_name=state.name,
    )

    previous_slot = previous_assigned_slot_by_person.get(state.name)
    is_contiguous_extension = _is_same_day_contiguous(previous_slot, slot)

    future_contiguous_minutes = _future_contiguous_minutes_if_candidate_keeps_going(
        ordered_slots=ordered_slots,
        slot_index=slot_index,
        slot=slot,
        person_name=state.name,
        parsed=parsed,
        params=params,
    )
    projected_total_potential_block_minutes = projected_block_minutes + future_contiguous_minutes

    block_penalty = _block_penalty(projected_block_minutes, params)
    day_penalty = _day_penalty(daily_minutes_before_slot, params)
    continuity_bonus = _continuity_bonus(is_contiguous_extension, params)
    preferred_block_bonus = _preferred_block_bonus(
        projected_block_minutes, projected_total_potential_block_minutes, params
    )
    isolated_slot_penalty = _isolated_slot_penalty(
        projected_block_minutes, future_contiguous_minutes, is_contiguous_extension, params
    )
    second_visit_penalty, opens_new_daily_block = _second_visit_penalty(
        daily_blocks_before_slot, is_contiguous_extension, params
    )

    score = (
        projected_effective_load
        + float(params["coeff_giornaliero"]) * daily_minutes_before_slot
        + block_penalty
        + day_penalty
        + continuity_bonus
        + preferred_block_bonus
        + isolated_slot_penalty
        + second_visit_penalty
    )

    return CandidateEvaluation(
        person_name=state.name,
        category=state.category,
        slot_id=slot.slot_id,
        score=score,
        projected_effective_load=projected_effective_load,
        daily_minutes_before_slot=daily_minutes_before_slot,
        projected_block_minutes=projected_block_minutes,
        future_contiguous_minutes=future_contiguous_minutes,
        projected_total_potential_block_minutes=projected_total_potential_block_minutes,
        daily_blocks_before_slot=daily_blocks_before_slot,
        opens_new_daily_block=opens_new_daily_block,
        block_penalty=block_penalty,
        day_penalty=day_penalty,
        continuity_bonus=continuity_bonus,
        preferred_block_bonus=preferred_block_bonus,
        isolated_slot_penalty=isolated_slot_penalty,
        second_visit_penalty=second_visit_penalty,
    )



def _candidate_sort_key(ev: CandidateEvaluation) -> tuple:
    """Stable deterministic ordering for candidate evaluations."""
    return (
        ev.score,
        ev.projected_effective_load,
        ev.daily_blocks_before_slot,
        ev.daily_minutes_before_slot,
        -ev.projected_total_potential_block_minutes,
        ev.projected_block_minutes,
        ev.person_name.lower(),
    )



def _pad_list(values: List[str], target_len: int, fill_value: str = "") -> List[str]:
    if len(values) >= target_len:
        return values[:target_len]
    return values + [fill_value] * (target_len - len(values))


# ---------------------------------------------------------------------------
# Main weekly sweep
# ---------------------------------------------------------------------------


def recommend_week(
    parsed: ParseResult,
    state: Dict[str, PersonState],
    config: dict,
) -> tuple[List[RecommendationRow], List[ReviewOptionRow], List[CandidateEvaluation], Dict[str, PersonState]]:
    """Run the greedy weekly sweep with V3 heuristics."""
    validate_state_matches_parser(parsed.people, state)

    daily_minutes_by_person_day: Dict[Tuple[str, str], int] = {}
    daily_block_count_by_person_day: Dict[Tuple[str, str], int] = {}
    previous_assigned_slot_by_person: Dict[str, Optional[Slot]] = {name: None for name in state}
    current_block_minutes_by_person: Dict[str, int] = {name: 0 for name in state}

    recommendation_rows: List[RecommendationRow] = []
    review_option_rows: List[ReviewOptionRow] = []
    candidate_debug_rows: List[CandidateEvaluation] = []

    ordered_slots = sorted(parsed.slots, key=lambda s: (s.day_order, s.slot_order_within_day))
    max_alternatives = int(config["parametri"].get("max_alternative_da_salvare", DEFAULT_MAX_ALTERNATIVES))
    max_human_choices = 1 + max(0, min(max_alternatives, 2))

    for global_idx, slot in enumerate(ordered_slots, start=1):
        covered_by_franceliz = bool(parsed.franceliz_coverage.get(slot.slot_id, False))
        needs_coverage = not covered_by_franceliz

        if not needs_coverage:
            recommendation_rows.append(
                RecommendationRow(
                    slot_global_id=global_idx,
                    slot_id=slot.slot_id,
                    giorno=slot.day,
                    slot_giorno_idx=slot.slot_order_within_day + 1,
                    ora_inizio=slot.start_time,
                    ora_fine=slot.end_time,
                    durata_min=slot.duration_minutes,
                    coperto_da_franceliz=True,
                    necessita_copertura=False,
                    raccomandato="",
                    alternativa_1="",
                    alternativa_2="",
                    score_raccomandato="",
                    score_alt_1="",
                    score_alt_2="",
                    opzione_1=parsed.franceliz.name,
                    opzione_2="",
                    opzione_3="",
                    opzione_4="",
                    score_opzione_1="",
                    score_opzione_2="",
                    score_opzione_3="",
                    score_opzione_4="",
                    assegnato_finale="",
                    scelta_predefinita=parsed.franceliz.name,
                    stato_slot="coperto_da_franceliz",
                    note="",
                )
            )
            continue

        candidate_evaluations: List[CandidateEvaluation] = []
        for person in parsed.people:
            if not parsed.availability[person.name][slot.slot_id]:
                continue

            person_state = state[person.name]
            if not person_state.active:
                continue

            candidate_eval = evaluate_candidate(
                slot=slot,
                slot_index=global_idx - 1,
                ordered_slots=ordered_slots,
                parsed=parsed,
                state=person_state,
                daily_minutes_by_person_day=daily_minutes_by_person_day,
                daily_block_count_by_person_day=daily_block_count_by_person_day,
                previous_assigned_slot_by_person=previous_assigned_slot_by_person,
                current_block_minutes_by_person=current_block_minutes_by_person,
                config=config,
            )
            candidate_evaluations.append(candidate_eval)
            candidate_debug_rows.append(candidate_eval)

        candidate_evaluations.sort(key=_candidate_sort_key)

        candidate_names = [ev.person_name for ev in candidate_evaluations[:max_human_choices]]
        candidate_scores = [f"{ev.score:.2f}" for ev in candidate_evaluations[:max_human_choices]]

        padded_names = _pad_list(candidate_names, 3)
        padded_scores = _pad_list(candidate_scores, 3)

        review_option_names = padded_names + [REVIEW_SCOPERTO_LABEL]
        review_option_scores = padded_scores + [""]

        if not candidate_evaluations:
            note = "Nessun candidato disponibile"
            recommendation_rows.append(
                RecommendationRow(
                    slot_global_id=global_idx,
                    slot_id=slot.slot_id,
                    giorno=slot.day,
                    slot_giorno_idx=slot.slot_order_within_day + 1,
                    ora_inizio=slot.start_time,
                    ora_fine=slot.end_time,
                    durata_min=slot.duration_minutes,
                    coperto_da_franceliz=False,
                    necessita_copertura=True,
                    raccomandato="",
                    alternativa_1="",
                    alternativa_2="",
                    score_raccomandato="",
                    score_alt_1="",
                    score_alt_2="",
                    opzione_1=review_option_names[0],
                    opzione_2=review_option_names[1],
                    opzione_3=review_option_names[2],
                    opzione_4=review_option_names[3],
                    score_opzione_1=review_option_scores[0],
                    score_opzione_2=review_option_scores[1],
                    score_opzione_3=review_option_scores[2],
                    score_opzione_4=review_option_scores[3],
                    assegnato_finale="",
                    scelta_predefinita=REVIEW_SCOPERTO_LABEL,
                    stato_slot="scoperto",
                    note=note,
                )
            )
            review_option_rows.append(
                ReviewOptionRow(
                    slot_global_id=global_idx,
                    slot_id=slot.slot_id,
                    giorno=slot.day,
                    slot_giorno_idx=slot.slot_order_within_day + 1,
                    ora_inizio=slot.start_time,
                    ora_fine=slot.end_time,
                    durata_min=slot.duration_minutes,
                    stato_slot="scoperto",
                    candidate_pool_size=0,
                    opzione_1=review_option_names[0],
                    opzione_2=review_option_names[1],
                    opzione_3=review_option_names[2],
                    opzione_4=review_option_names[3],
                    score_opzione_1=review_option_scores[0],
                    score_opzione_2=review_option_scores[1],
                    score_opzione_3=review_option_scores[2],
                    score_opzione_4=review_option_scores[3],
                    scelta_predefinita=REVIEW_SCOPERTO_LABEL,
                    note=note,
                )
            )
            continue

        chosen = candidate_evaluations[0]
        alternatives = candidate_evaluations[1:3]

        # Update simulation state immediately after the chosen recommendation.
        chosen_state = state[chosen.person_name]
        chosen_state.simulated_week_minutes += slot.duration_minutes

        daily_key = (chosen.person_name, slot.day)
        daily_minutes_by_person_day[daily_key] = (
            daily_minutes_by_person_day.get(daily_key, 0) + slot.duration_minutes
        )

        previous_slot = previous_assigned_slot_by_person.get(chosen.person_name)
        extends_existing_block = _is_same_day_contiguous(previous_slot, slot)
        if not extends_existing_block:
            daily_block_count_by_person_day[daily_key] = (
                daily_block_count_by_person_day.get(daily_key, 0) + 1
            )

        previous_assigned_slot_by_person[chosen.person_name] = slot
        current_block_minutes_by_person[chosen.person_name] = chosen.projected_block_minutes

        note_parts: List[str] = []
        if chosen.second_visit_penalty > 0:
            note_parts.append("seconda_visita_forzata")
        if chosen.preferred_block_bonus < 0:
            note_parts.append("blocco_2_3h_preferito")
        if chosen.isolated_slot_penalty > 0:
            note_parts.append("blocco_isolato")
        note = "; ".join(note_parts)

        recommendation_rows.append(
            RecommendationRow(
                slot_global_id=global_idx,
                slot_id=slot.slot_id,
                giorno=slot.day,
                slot_giorno_idx=slot.slot_order_within_day + 1,
                ora_inizio=slot.start_time,
                ora_fine=slot.end_time,
                durata_min=slot.duration_minutes,
                coperto_da_franceliz=False,
                necessita_copertura=True,
                raccomandato=chosen.person_name,
                alternativa_1=alternatives[0].person_name if len(alternatives) >= 1 else "",
                alternativa_2=alternatives[1].person_name if len(alternatives) >= 2 else "",
                score_raccomandato=f"{chosen.score:.2f}",
                score_alt_1=f"{alternatives[0].score:.2f}" if len(alternatives) >= 1 else "",
                score_alt_2=f"{alternatives[1].score:.2f}" if len(alternatives) >= 2 else "",
                opzione_1=review_option_names[0],
                opzione_2=review_option_names[1],
                opzione_3=review_option_names[2],
                opzione_4=review_option_names[3],
                score_opzione_1=review_option_scores[0],
                score_opzione_2=review_option_scores[1],
                score_opzione_3=review_option_scores[2],
                score_opzione_4=review_option_scores[3],
                assegnato_finale=chosen.person_name,
                scelta_predefinita=chosen.person_name,
                stato_slot="raccomandato",
                note=note,
            )
        )

        review_option_rows.append(
            ReviewOptionRow(
                slot_global_id=global_idx,
                slot_id=slot.slot_id,
                giorno=slot.day,
                slot_giorno_idx=slot.slot_order_within_day + 1,
                ora_inizio=slot.start_time,
                ora_fine=slot.end_time,
                durata_min=slot.duration_minutes,
                stato_slot="raccomandato",
                candidate_pool_size=len(candidate_evaluations),
                opzione_1=review_option_names[0],
                opzione_2=review_option_names[1],
                opzione_3=review_option_names[2],
                opzione_4=review_option_names[3],
                score_opzione_1=review_option_scores[0],
                score_opzione_2=review_option_scores[1],
                score_opzione_3=review_option_scores[2],
                score_opzione_4=review_option_scores[3],
                scelta_predefinita=chosen.person_name,
                note=note,
            )
        )

    return recommendation_rows, review_option_rows, candidate_debug_rows, state


# ---------------------------------------------------------------------------
# Exports
# ---------------------------------------------------------------------------


def export_recommendations_csv(rows: Iterable[RecommendationRow], output_path: str | Path) -> None:
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with output_path.open("w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(
            f,
            fieldnames=[
                "slot_global_id",
                "slot_id",
                "giorno",
                "slot_giorno_idx",
                "ora_inizio",
                "ora_fine",
                "durata_min",
                "coperto_da_franceliz",
                "necessita_copertura",
                "raccomandato",
                "alternativa_1",
                "alternativa_2",
                "score_raccomandato",
                "score_alt_1",
                "score_alt_2",
                "opzione_1",
                "opzione_2",
                "opzione_3",
                "opzione_4",
                "score_opzione_1",
                "score_opzione_2",
                "score_opzione_3",
                "score_opzione_4",
                "assegnato_finale",
                "scelta_predefinita",
                "stato_slot",
                "note",
            ],
        )
        writer.writeheader()
        for row in rows:
            writer.writerow(row.__dict__)



def export_review_options_csv(rows: Iterable[ReviewOptionRow], output_path: str | Path) -> None:
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with output_path.open("w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(
            f,
            fieldnames=[
                "slot_global_id",
                "slot_id",
                "giorno",
                "slot_giorno_idx",
                "ora_inizio",
                "ora_fine",
                "durata_min",
                "stato_slot",
                "candidate_pool_size",
                "opzione_1",
                "opzione_2",
                "opzione_3",
                "opzione_4",
                "score_opzione_1",
                "score_opzione_2",
                "score_opzione_3",
                "score_opzione_4",
                "scelta_predefinita",
                "note",
            ],
        )
        writer.writeheader()
        for row in rows:
            writer.writerow(row.__dict__)



def export_candidate_debug_csv(rows: Iterable[CandidateEvaluation], output_path: str | Path) -> None:
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with output_path.open("w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(
            f,
            fieldnames=[
                "person_name",
                "category",
                "slot_id",
                "score",
                "projected_effective_load",
                "daily_minutes_before_slot",
                "projected_block_minutes",
                "future_contiguous_minutes",
                "projected_total_potential_block_minutes",
                "daily_blocks_before_slot",
                "opens_new_daily_block",
                "block_penalty",
                "day_penalty",
                "continuity_bonus",
                "preferred_block_bonus",
                "isolated_slot_penalty",
                "second_visit_penalty",
            ],
        )
        writer.writeheader()
        for row in rows:
            writer.writerow(
                {
                    "person_name": row.person_name,
                    "category": row.category,
                    "slot_id": row.slot_id,
                    "score": f"{row.score:.4f}",
                    "projected_effective_load": f"{row.projected_effective_load:.4f}",
                    "daily_minutes_before_slot": row.daily_minutes_before_slot,
                    "projected_block_minutes": row.projected_block_minutes,
                    "future_contiguous_minutes": row.future_contiguous_minutes,
                    "projected_total_potential_block_minutes": row.projected_total_potential_block_minutes,
                    "daily_blocks_before_slot": row.daily_blocks_before_slot,
                    "opens_new_daily_block": row.opens_new_daily_block,
                    "block_penalty": f"{row.block_penalty:.4f}",
                    "day_penalty": f"{row.day_penalty:.4f}",
                    "continuity_bonus": f"{row.continuity_bonus:.4f}",
                    "preferred_block_bonus": f"{row.preferred_block_bonus:.4f}",
                    "isolated_slot_penalty": f"{row.isolated_slot_penalty:.4f}",
                    "second_visit_penalty": f"{row.second_visit_penalty:.4f}",
                }
            )



def export_people_summary_csv(
    initial_state: Dict[str, PersonState],
    final_state: Dict[str, PersonState],
    output_path: str | Path,
) -> None:
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with output_path.open("w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(
            f,
            fieldnames=[
                "nome",
                "categoria",
                "peso_equita",
                "minuti_storici_pre_settimana",
                "minuti_simulati_settimana",
                "minuti_totali_post_simulazione",
                "attivo",
            ],
        )
        writer.writeheader()

        for name in sorted(final_state):
            before = initial_state[name]
            after = final_state[name]
            writer.writerow(
                {
                    "nome": name,
                    "categoria": after.category,
                    "peso_equita": after.fairness_weight,
                    "minuti_storici_pre_settimana": before.historical_minutes,
                    "minuti_simulati_settimana": after.simulated_week_minutes,
                    "minuti_totali_post_simulazione": after.historical_minutes + after.simulated_week_minutes,
                    "attivo": after.active,
                }
            )


# ---------------------------------------------------------------------------
# Orchestration helpers
# ---------------------------------------------------------------------------


def _clone_state(state: Dict[str, PersonState]) -> Dict[str, PersonState]:
    return {
        name: PersonState(
            name=person.name,
            category=person.category,
            fairness_weight=person.fairness_weight,
            historical_minutes=person.historical_minutes,
            active=person.active,
            simulated_week_minutes=person.simulated_week_minutes,
        )
        for name, person in state.items()
    }



def run_engine(
    workbook_path: str | Path,
    state_csv_path: str | Path,
    config_path: str | Path,
    output_dir: str | Path,
    sheet_name: Optional[str] = None,
) -> None:
    parsed = parse_weekly_workbook(workbook_path, sheet_name=sheet_name)
    config = load_fairness_config(config_path)
    initial_state = load_people_state(state_csv_path, config)
    simulation_state = _clone_state(initial_state)

    recommendations, review_options, candidate_debug, final_state = recommend_week(
        parsed=parsed,
        state=simulation_state,
        config=config,
    )

    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    export_recommendations_csv(recommendations, output_dir / "raccomandazione_settimana.csv")
    export_review_options_csv(review_options, output_dir / "review_options_per_slot.csv")
    export_candidate_debug_csv(candidate_debug, output_dir / "candidate_scores_debug.csv")
    export_people_summary_csv(initial_state, final_state, output_dir / "people_summary_post_simulazione.csv")

    covered = sum(1 for row in recommendations if row.stato_slot == "coperto_da_franceliz")
    recommended = sum(1 for row in recommendations if row.stato_slot == "raccomandato")
    uncovered = sum(1 for row in recommendations if row.stato_slot == "scoperto")

    print(
        "Fairness engine V3 completed successfully: "
        f"{len(recommendations)} total slots, "
        f"{covered} covered by FRANCELIZ, "
        f"{recommended} recommended, "
        f"{uncovered} uncovered."
    )
    print(f"Outputs written to: {output_dir.resolve()}")


# ---------------------------------------------------------------------------
# CLI entry point
# ---------------------------------------------------------------------------


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Generate weekly Centralino recommendations using fairness engine V3."
    )
    parser.add_argument("workbook_path", help="Path to the weekly .xlsx workbook")
    parser.add_argument(
        "--state-csv",
        required=True,
        help="Path to stato_persone.csv",
    )
    parser.add_argument(
        "--config",
        required=True,
        help="Path to config_fairness.json",
    )
    parser.add_argument(
        "--output-dir",
        default="output",
        help="Directory where the engine CSV outputs will be written.",
    )
    parser.add_argument(
        "--sheet-name",
        default=None,
        help="Optional sheet name. Defaults to the first sheet.",
    )
    return parser



def main() -> None:
    parser = build_arg_parser()
    args = parser.parse_args()

    run_engine(
        workbook_path=args.workbook_path,
        state_csv_path=args.state_csv,
        config_path=args.config,
        output_dir=args.output_dir,
        sheet_name=args.sheet_name,
    )


if __name__ == "__main__":
    main()
