# Changelog

## 0.9.1

- Range Explorer creates a standalone workbook for one Summary output. Edit both limits to calculate the probability below, inside and above the interval. Both limits count as inside. You can also choose a central percentage or a percentile. The worksheet reports actual coverage including ties.
- Profile & Fit compares distributions on a separate Compare fits tab for at least 20 varying numbers. The ranking uses the average absolute discrepancy across P5, P10, …, P95. Signed tail errors show where a candidate overstates or understates observations. Use it to shortlist candidates and check the physical bounds before adding inputs. The score is descriptive and does not establish a statistical fit.
- Save Scenario builds Forecast curves with P5, P10, P25, P50, P75, P90 and P95 for each snapshot. Keep the comparison book open and select the same model output each time. The chart overlays the first eight snapshots. Later snapshots appear in the table.
- Reworked the ribbon artwork and sizes, including distinct icons for Dashboard, Range Explorer, Save Scenario, Try Example and Profile & Fit. Keyboard tips are DB, RE, SS, TE and PD.
- Profile & Fit accepts a whole-column selection and reads only the rows the sheet uses.


## 0.8.0
- Try Example creates a launch decision with three uncertain inputs and two outputs. Quick Run produces the first results.
- Dashboard creates an independent workbook with an editable threshold, probability of loss, average gap and excess, P5 and P95 tail averages, grouped input comparisons and a cumulative mean chart.
- Save Scenario captures the selected output and compares snapshots with a common baseline in a new workbook.
- Profile Data summarizes historical values and creates Discrete weights for up to 30 distinct observations.
- Raw Data now writes all completed trials in batches. The 100,000-row reporting cutoff is removed. Summary highlights failed trials and freezes its header and output labels.
- Runs check for locked inputs and malformed settings. Recovery skips formulas and reports successful writes. Setup cleanup preserves Excel alerts. Overlapping runs are blocked.
- Added Excel integration tests for the packaged release, compatibility checks against the six original examples, and an optional 100,003-trial stress run.

## 0.7.0-preview
- Summary shows average excess above target and identifies valid trials. Target formulas exclude blanks, stay within the run and handle zero valid trials.
- Reports warn when target metrics use only the first 100,000 trials.
- In-place runs check report ownership and workbook structure before replacing sheets. Older reports require renaming or choosing a new workbook.
- Default build version matches this preview.

## 0.6.0
- Settings window (iterations, fixed seed, Latin Hypercube, presets Quick / Standard / Deep, markers, where results go).
- Option to put results in the model workbook (sheets named "ILLSim ...", replaced on every run).
- Six example workbooks in `examples\`, plus the User Guide and FP&A Cookbook PDFs in `docs\`.
- Code comments throughout; install script; MIT license. 214 automated checks.

## 0.5.0
Correlations (Gaussian copula), Latin Hypercube sampling, progress window with Stop, Binomial / Poisson / Bernoulli / Beta, Attrition Helper, sensitivity tornado, native Excel charts.

## 0.1 to 0.4
Engine, ten-step build plan phases 0 to 4: Mersenne Twister, distributions, setup storage, Add Input window with live preview, results workbook.
