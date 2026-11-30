RouteLite: cost-aware routing of LLM queries.
Goal: cut LLM inference cost without losing accuracy by sending each query to the cheapest model that can answer it.
Input: user queries of varying difficulty (easy / medium / hard).
1. Difficulty scorer: a lightweight model maps cheap query features phi(q) to a score s(q) = sigmoid(w^T phi(q)) in [0, 1].
2. Two-threshold router with thresholds theta_1 < theta_2:
   s < theta_1 -> small LM;
   theta_1 <= s < theta_2 -> small LM + self-check (escalate to the large LM only if the check fails);
   s >= theta_2 -> large LM.
3. Budget-aware calibration: theta_1 and theta_2 are chosen on a cost-quality curve so that the expected cost E[c] stays below a budget B; the chosen operating point is marked on the curve.
Result table (relative cost, accuracy): Small LM 1x, 71%; Large LM 10x, 86%; RouteLite 4.2x, 85% (about 58% cheaper than always using the large LM, at 99% of its accuracy).
Show: query cards coloured by difficulty with score bars; three routing lanes with coin cost chips; a self-check loop on the middle lane; a cost-quality curve with the budget line and chosen point; the small result table.
