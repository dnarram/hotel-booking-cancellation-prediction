<p align="center">
  <img src="docs/img/dnr-banner.png" alt="DNR · Hotel booking cancellation prediction. Leakage-audited classification with LightGBM, Optuna and SHAP. David Naranjo Ramírez, Master's in Data Science & AI, Evolve." width="100%">
</p>

# Hotel booking cancellation prediction

**Which bookings should a hotel act on before they cancel, and how much is that worth?**
A classification model that scores every booking of a two-hotel chain in Portugal, turns the score into three risk tiers with a different action for each, and sizes the pilot that would prove whether those actions work. The reported figure is deliberately conservative: a data-leakage audit and a temporal split bring the ROC-AUC from an inflated 0.954 down to an honest 0.824.

| | |
|---|---|
| **Author** | David Naranjo Ramírez (DNR) |
| **Programme** | Master's in Data Science & AI, Evolve — Machine Learning case study |
| **Data** | Hotel Booking Demand: 119,390 bookings of two hotels in Portugal, arrivals from July 2015 to August 2017; 37.0 % cancelled |
| **Model** | LightGBM tuned with Optuna, chosen by temporal validation before looking at the test set |
| **Test result** | ROC-AUC 0.824 · recall 74.3 % · precision 65.8 % · F1 0.698 (arrivals of May–August 2017) |
| **Stack** | Python 3.12, pandas, scikit-learn, LightGBM, XGBoost, Optuna, imbalanced-learn, SHAP, DALEX, matplotlib |

> The notebook and the slides are in **Spanish**: they are the academic deliverables of the course. This README summarises the work in English. **[Versión en español → README_es.md](README_es.md)**

## Deliverables

| File | What it is |
|---|---|
| [`prediccion_cancelaciones_hoteleras.ipynb`](prediccion_cancelaciones_hoteleras.ipynb) | The single executed notebook: EDA, leakage audit, models, evaluation, interpretability and conclusions. It opens with an executive summary and an index that maps each grading criterion to its section. |
| [`slides/prediccion_cancelaciones_hoteleras.pdf`](slides/prediccion_cancelaciones_hoteleras.pdf) | The 9-slide presentation, viewable in the browser. The editable [`.pptx`](slides/prediccion_cancelaciones_hoteleras.pptx) is next to it. |
| [`docs/enunciado_caso_practico.pdf`](docs/enunciado_caso_practico.pdf) | The assignment brief. |

## Findings

**Recommendation.** Treat bookings without a deposit according to their risk. Acting on two out of five of them reaches two out of three of their cancellations.

![Left: real cancellation rate by risk tier in the test set (high 66.7 %, medium 48.3 %, low 19.2 %; average 34.5 %). Right: share of bookings, cancellations and revenue at risk held by each tier.](docs/img/risk_tiers.png)

| Tier | Probability | Share of bookings | Real cancellation rate | Action |
|---|---|---|---|---|
| High | ≥ 0.47 | 19.4 % | 66.7 % | Prepayment offer with an advantage, always voluntary |
| Medium | 0.28 – 0.47 | 20.9 % | 48.3 % | One-click reconfirmation |
| Low | < 0.28 | 59.7 % | 19.2 % | None |

1. **What it is worth.** High and medium tiers are 40.3 % of the bookings without a deposit and hold 66.8 % of their cancellations and 73.0 % of their revenue at risk: €3.1 M in the four test months. That is revenue *reached* by the actions, an upper bound, not revenue recovered.
2. **More than one booking in three is cancelled** (37.0 %), mostly at the City Hotel: 41.7 % against 27.8 % at the Resort.
3. **Lead time is the most visible signal:** from 6.8 % for same-day bookings to 67.7 % for bookings made more than a year ahead. Bookings made more than 90 days ahead are 42.8 % of the total and 58.6 % of the cancellations.
4. **The non-refundable block is a contract, not a customer.** It cancels 99.4 % of the time, but it is booked and cancelled in bulk: 97.2 % of its blocks are cancelled on a single day. Working hypothesis: group and tour-operator allotments.
5. **The manageable risk sits in online travel agencies.** Without that block, the *Groups* segment falls from 61.1 % to 28.1 %, while *Online TA* stays at 36.7 %.
6. **Almost every cancellation leaves time to resell the room:** only 14.3 % arrive in the last week or as a no-show. That is the room for overbooking.
7. **The riskiest profile:** an online-agency booking by an individual customer with no history and no special requests, made months ahead. The top 10 % by predicted risk cancelled 74.2 % of the time, against 30.1 % for the rest.

![Mean absolute SHAP value by original variable. After the deposit type, which is kept as a control variable, the model relies on special requests, lead time, market segment, agency and customer type.](docs/img/shap_importance.png)

## Why the figure can be trusted

The same algorithm gives very different numbers depending on how it is evaluated. The notebook measures each shortcut instead of taking it.

![ROC-AUC of the same LightGBM under each evaluation choice: 0.954 with a random split and every column except the outcome, 0.906 with a random split and the official variables, 0.845 with temporal validation and the official variables.](docs/img/ablation.png)

| Evaluation | ROC-AUC |
|---|---|
| Random split, every column except the outcome (naive reference) | 0.954 |
| Random split, official variables | 0.906 |
| Temporal validation, official variables | 0.845 |
| **Winning model (tuned), on the test set** | **0.824** |

*First three rows: the same LightGBM with default parameters, in validation.*

- **Leakage audit of the 32 columns.** Seven are excluded because they reveal the outcome or are recorded after the booking: `reservation_status`, `reservation_status_date`, `assigned_room_type`, `booking_changes`, `days_in_waiting_list`, `required_car_parking_spaces` and `country`. An `assert` in the code guarantees none of them reaches the model.
- **Exclusions are working hypotheses, and each one is priced.** There was no business team to ask when each field is recorded, so the notebook measures what each exclusion costs: `country` +0.0403 and parking +0.0168 of ROC-AUC, the waiting list +0.0002. Those are the questions worth taking to the business first.
- **`deposit_type` stays as a control variable**, by a rule fixed beforehand, and every key metric is also reported for bookings without a deposit, where the decision is actually made (ROC-AUC 0.773, recall 66.8 %, precision 57.2 %).
- **Temporal split.** Training uses arrivals up to 30 April 2017; the test set is the last four months (22,177 bookings). Validation uses expanding-window folds, and every transformer lives inside the `Pipeline`.
- **The winner is chosen before the test set is opened**, by a rule: highest ROC-AUC in temporal validation (LightGBM with Optuna 0.8554, Random Forest 0.8545, baseline 0.8460).

## Method

| Step | What | Why |
|---|---|---|
| 1. EDA | Technical EDA plus eight business questions (hotel, month, channel, lead time, price, deposit, commitment signals, timing of the cancellation) | Each one ends with an actionable conclusion |
| 2. Leakage audit | The 32 columns classified by when they are known, with evidence | A model that uses the outcome looks excellent and is useless in production |
| 3. Features | 11 new variables, each with its business reason | Commitment, history and party composition are not in the raw columns |
| 4. Split | Temporal test set and expanding-window validation | The model will score future bookings, not shuffled past ones |
| 5. Baseline | Interpretable Logistic Regression (validation ROC-AUC 0.8460) | Any other model has to beat it to earn its complexity |
| 6. Models | Decision tree, Random Forest, XGBoost and LightGBM; three ways of handling class imbalance (none, class weights, SMOTENC) | The lead over the baseline is modest and the notebook says so |
| 7. Tuning | GridSearchCV, RandomizedSearchCV and Optuna, all with temporal validation | Tuned on the same folds used to choose the winner |
| 8. Threshold and tiers | 0.28 and 0.47, set on out-of-fold predictions from two cost assumptions | The cost of each action is for Revenue Management to set; the assumptions are stated as such |
| 9. Evaluation | ROC-AUC, PR-AUC, F1, precision and recall on the test set; gain curve, calibration, error analysis | Calibration shows the model expected 8,019 cancellations and 8,998 happened: probabilities must be recalibrated before they are summed for overbooking |
| 10. Interpretability | SHAP summary plot, importance by variable, four waterfalls, DALEX and the profile of the riskiest decile | The business needs to know why a booking is flagged |

## Business proposal

- **Prioritise, do not penalise.** One in three bookings of the high tier does not cancel, so the firm action is an offer, never a deposit demanded after booking. Repeat guests and company bookings are exempt.
- **How the model is used.** Score each booking when it is made, raise an alert when it changes tier, and sum the recalibrated probabilities every night for overbooking and resale.
- **What is asked of management.** A 12-week pilot at the City Hotel with a random control group, on the medium- and high-risk bookings without a deposit (about 322 per week in the test period). **Success metric:** a cancellation rate at least 4.5 points below the control group's, and retained revenue above the cost of the actions.

## Limitations

- **Unconfirmed hypotheses.** There was no business team to confirm when each field is recorded, so the exclusions are assumptions, each with its measured cost.
- **A snapshot of the day before arrival.** Without the variables that can change before arrival (requests, guests, nights, price and meal plan), validation ROC-AUC would fall from 0.845 to 0.798.
- **The business drifts.** ROC-AUC goes from 0.855 in validation to 0.824 on the test set, which only covers the high season of 2017. The actions themselves will change the data: a permanent control group and seasonal retraining are needed.
- **Predicting is not preventing.** The model says who is likely to cancel, not whether an action will stop it. Only the pilot can measure that.

## Repository

```
prediccion_cancelaciones_hoteleras.ipynb   Executed notebook (Spanish): the full analysis, top to bottom
data/reservas_hoteleras.csv                The dataset as provided by the course (public, CC0)
slides/                                    Slide deck (.pptx and .pdf, Spanish) and the deck's charts
scripts/export_figures.py                  Re-runs the notebook at print resolution and exports its figures,
                                           after checking that every text and table output is unchanged
scripts/build_deck.py                      Builds the slide deck from the outputs of the executed notebook
scripts/check_deck.py                      Checks every figure quoted in the slides against the
                                           notebook outputs, and that no text overflows its box
scripts/check_brand.py, brand.py           Palette, typography, logo rules and WCAG AA contrast of every deliverable
scripts/number_lookup.py                   Matches a figure written in Spanish format with the notebook outputs
docs/enunciado_caso_practico.pdf           Assignment brief
docs/img/                                  Images used in this README
assets/brand/                              DNR logo
```

## Reproduce

Requirements: Python 3.12. The data is already in `data/`.

```bash
git clone https://github.com/dnarram/hotel-booking-cancellation-prediction.git
cd hotel-booking-cancellation-prediction
python3.12 -m venv .venv && source .venv/bin/activate
pip install -r requirements.txt
jupyter nbconvert --to notebook --execute --inplace prediccion_cancelaciones_hoteleras.ipynb
```

- The full run takes about 7 minutes on a laptop (Apple M4, 10 cores).
- It is deterministic: every seed is fixed (`RANDOM_STATE = 42`) and two consecutive runs give exactly the same figures with the versions in `requirements.txt`.
- The notebook looks for `reservas_hoteleras.csv` next to itself, as the assignment asks, and then in `data/`.

Optional checks, from the repository root:

```bash
python scripts/check_deck.py     # every number in the slides traced to a notebook output
python scripts/check_brand.py    # palette, fonts, logo and contrast of notebook, figures and deck
```

The slides use the Inter typeface. The font files are not distributed here: without Inter installed, PowerPoint or Keynote substitute another font, and the PDF shows the deck as designed.

### How to read the notebook

| Section | Question it answers |
|---|---|
| Executive summary | What is recommended, what it is worth and what is asked of management |
| 1 – 2 | What data is there, what must be left out of the model, and what does it say about the business? |
| 2.5 – 5 | How are nulls, new variables, the temporal split and preprocessing handled? |
| 6 – 8 | Does anything beat an interpretable baseline, and by how much after tuning? |
| 9 | Which model wins, what does each excluded variable cost, and where do the threshold and the tiers come from? |
| 10 | How does it perform on unseen months, and what is each tier worth? Pilot sizing, calibration and errors |
| 11 | Which variables drive the prediction, for the model as a whole and for four specific bookings? |
| 12 | Conclusions: recommendation, findings, limitations and the request to management |

## Data and credits

- **Dataset:** Antonio, N., de Almeida, A. and Nunes, L. (2019). *Hotel booking demand datasets.* Data in Brief, 22, 41–49. Distributed on Kaggle as `hotel-booking-demand` under a CC0 licence; the file in `data/` is the one provided by the course.
- **Assignment brief:** Evolve Academy, Master's in Data Science & AI.

## Disclaimer

This is an academic exercise on a public dataset of two hotels in Portugal, with arrivals between July 2015 and August 2017. The revenue figures are estimates computed from the dataset under the assumptions stated in the notebook, not audited results of any company.

## Licence

Code: [MIT](LICENSE). The DNR logo and the files under `assets/brand/` are the personal brand of David Naranjo Ramírez and are not covered by the MIT licence; see [NOTICE](NOTICE.md).

---

<p align="center">David Naranjo Ramírez · DNR · Master's in Data Science &amp; AI, Evolve</p>
