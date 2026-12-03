# Crew Pairing Pipeline Redesign Plan

This document outlines the plan to upgrade [NEW_PIPELINE.ipynb](NEW_PIPELINE.ipynb) from a 2-sector binary classification prototype into a **two-stage Optimization-First + Learning-to-Rank (Recommendation) pipeline** aligned with Dr. Rajdeep's 4 requirements.

---

## 1. Current Baseline vs. Target Design

| Aspect | Current (`NEW_PIPELINE.ipynb`) | Target Pipeline |
| :--- | :--- | :--- |
| **Pipeline Order** | ML first $\rightarrow$ MILP second (uses historical labels from `data/pairing_report.xlsx` to score retimed flights) | **Pure Optimization first $\rightarrow$ ML second** (solves retimed schedule with real operational costs, then trains ML on optimal decisions) |
| **ML Task Type** | Pointwise Binary Classification (`HistGradientBoostingClassifier` + `IsotonicRegression`) predicting `y ∈ {0, 1}` independently | **Learning-to-Rank / Recommendation** (`XGBRanker` or `LGBMRanker`), grouping candidates by arriving flight (`qid = flt_i_id`) |
| **Legality Rules** | Ground turnaround `30–720` min (`fleet_match == 1` only filtered in final CSV export, not in MILP) | Hard enforcement of `fleet_match == 1`, turnaround bounds, and **Flight Duty Period (FDP)** limits from `data/fdp_rules.csv` |
| **Pairing Structure** | 2-flight pairs (`flt_i -> flt_j`) with no `SIN` start/return requirement | **Multi-sector sequences (2–4+ sectors)** starting and ending at home base **Singapore Changi (`SIN`)** within legal FDP |

---

## 2. Architecture Overview

```mermaid
flowchart LR
    A["Retimed Schedule<br/>(schedule_kgp.xlsx)"] --> B["Phase 1: Legal Sequence Generator<br/>(SIN -> ... -> SIN + fdp_rules.csv)"]
    C["FDP Rules<br/>(fdp_rules.csv)"] --> B
    B --> D["Phase 2: Pure Set Partitioning MILP<br/>(scipy.optimize.milp, operational cost)"]
    D --> E["Ground-Truth Optimal Labels<br/>(y = 1 chosen, y = 0 unchosen)"]
    E --> F["Phase 3: Recommender / Ranker<br/>(LGBMRanker / XGBRanker, grouped by flight)"]
    F --> G["Phase 4: ML-Guided Beam Search<br/>& Sequence Chaining on New Schedules"]
```

---

## 3. Why Learning-to-Rank (Instead of Regression or 0/1 Classification)

* **Why not Regression?** Ground-truth labels from an optimizer are binary choices (`1` = selected, `0` = not selected, with ~4.7% positives in the current dataset). Regression treats each `(Flight A -> Flight B)` edge in isolation and does not model competition among candidate departures at the same station and time.
* **Why Learning-to-Rank (`LGBMRanker` / `XGBRanker`)?**
  * Models the **Netflix / Amazon recommendation** framing directly:
    * **User / Query (`qid`):** An arriving flight `flt_i` (or partial duty state).
    * **Items:** All legally feasible departing flights `flt_j` from that arrival airport.
  * Optimizes listwise/pairwise ranking metrics (**NDCG@k**, **Recall@k**, **MRR**) so the true optimal next flight sits at the top of the candidate list.
  * `xgboost` is already listed in [requirements.txt](requirements.txt) (`XGBRanker` works immediately); `lightgbm` (`LGBMRanker`) can be added for faster large-scale ranking experiments.
* **What about GNNs or Clustering?**
  * **Clustering (e.g., K-Means/DBSCAN):** Unsupervised—cannot learn optimal flight transitions or enforce legality rules (useful at most for auxiliary route/airport grouping features).
  * **Graph Neural Networks (GNNs):** A strong **Phase 4 benchmark** (flights as nodes, legal connections as edges) to capture multi-hop lookahead, but tabular rankers with explicit lookahead & FDP features are faster to iterate on, easier to interpret, and serve as the primary production baseline.

---

## 4. Implementation Roadmap

### Phase 1: Legal Multi-Sector Sequence Generator (Rules Only)
* **Prerequisite:** Add `fdp_rules.csv` to `data/` (currently `data/` contains `schedule_kgp.xlsx` and `pairing_report.xlsx`).
* **Tasks:**
  1. Apply schedule retiming shifts cleanly across the target schedule window (ensuring train/test splits reflect true retimed schedules).
  2. Parse `fdp_rules.csv` to map `(report_time_band, num_sectors) -> max_fdp_minutes` (accounting for pre-flight report buffer).
  3. Build a constrained graph search (DFS/BFS) starting at `From == 'SIN'` departures:
     * Enforce `Eqp` match (`fleet_match == 1`) at every leg.
     * Enforce minimum/maximum turnaround time at intermediate stations.
     * Prune any partial path where `cumulative_duty_min > max_fdp_minutes(duty_start, sector_count)`.
     * Collect complete round-trip pairings returning to `To == 'SIN'` (1 to 4+ sectors).

### Phase 2: Pure Optimization First (Ground-Truth Generation)
* **Tasks:**
  1. Adapt the existing `scipy.optimize.milp` Set Partitioning formulation in [NEW_PIPELINE.ipynb](NEW_PIPELINE.ipynb) to run over the legal `SIN -> ... -> SIN` sequences from Phase 1.
  2. Replace ML-based costs with **pure operational costs** (e.g., total duty duration, sector/layover penalties, and high uncovered-flight slack penalty—with **no ML scores**).
  3. Solve to optimality and extract ground-truth labels:
     * Transitions `(flt_i -> flt_j)` belonging to selected optimal pairings $\rightarrow$ `y = 1`.
     * Competing legal transitions from the same arriving `flt_i` not selected $\rightarrow$ `y = 0`.

### Phase 3: ML Recommender (`XGBRanker` / `LGBMRanker`)
* **Tasks:**
  1. Structure training and validation datasets grouped by query ID (`qid = flt_i_id`, or partial duty state `(flt_i_id, sectors_so_far)`), using a strict **time-based train/test split** (no data leakage).
  2. Engineer high-signal domain, FDP, and relative features:
     * **FDP & Duty State:** `fdp_used_min`, `max_fdp_min`, `fdp_slack_min`, `fdp_utilization` (`fdp_used / max_fdp`), `sectors_flown`.
     * **Query-Relative Competition:** `turnaround_rank_within_query`, `turnaround_diff_from_min`, `num_legal_candidates`.
     * **Lookahead / Network Context:** `is_returning_to_sin` (`to_j == 'SIN'`), `onward_sin_reachability_count` (legal paths from `to_j` back to `SIN` within remaining FDP).
  3. Train `XGBRanker` (`rank:ndcg` / `rank:pairwise`) and `LGBMRanker` (`lambdarank`).
  4. Evaluate with ranking metrics (**NDCG@3, NDCG@5, Recall@1, Recall@3, Recall@5, MRR**) and compare against the baseline classifier.

### Phase 4: Multi-Sector Decoding & Model Benchmarking
* **Tasks:**
  1. Use the trained Ranker inside a **Top-$k$ Beam Search** (starting from `SIN`) to construct high-quality multi-sector `SIN -> ... -> SIN` candidate pairings on unseen retimed schedules.
  2. Feed those ML-recommended pairings into the Set Partitioning MILP and compare solve time, flight coverage, and total operational cost against the brute-force pure MILP.
  3. *(Optional Extension)* Benchmark a **PyTorch Geometric Edge-GNN (GAT/GraphSAGE)** on the same split and ranking metrics to evaluate whether end-to-end graph message passing improves Top-$k$ recommendation quality over gradient-boosted rankers.

---

## 5. Immediate Next Inputs Needed
1. **`data/fdp_rules.csv`** (schema/bands for shift start times and sector counts, plus standard crew report/debrief buffer minutes).
2. **Pure Operational Cost Formula** for Phase 2 MILP (e.g., weight on duty minutes, overnight/layover rest cost, deadhead/uncovered flight penalty).
