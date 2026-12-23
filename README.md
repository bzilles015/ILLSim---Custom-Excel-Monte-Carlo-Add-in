<p align="center"><img src="assets/logo-512.png" width="128" alt="ILLSim logo"></p>

# ILLSim
### The Illest Monte Carlo Add-In for Excel

**Turn one guess into a range of outcomes. 10 distributions. Zero cost. All ILL.**

Mark the uncertain cells in your model, mark the results you care about, click Run. ILLSim recalculates your workbook thousands of times and tells you the odds: "80% chance it lands between X and Y, 35% chance we beat budget, and this assumption drives most of it." Built for FP&A (headcount, attrition, comp, vendor spend, revenue). Free, open source, its own ribbon tab, same look and feel as ILLXL.

## 0.9.1

- Range Explorer creates a standalone workbook for one Summary output. Edit both limits to calculate the probability below, inside and above the interval. Both limits count as inside. You can also choose a central percentage or a percentile. The worksheet reports actual coverage including ties.
- Profile & Fit compares distributions on a separate Compare fits tab for at least 20 varying numbers. The ranking uses the average absolute discrepancy across P5, P10, …, P95. Signed tail errors show where a candidate overstates or understates observations. Use it to shortlist candidates and check the physical bounds before adding inputs. The score is descriptive and does not establish a statistical fit.
- Save Scenario builds Forecast curves with P5, P10, P25, P50, P75, P90 and P95 for each snapshot. Keep the comparison book open and select the same model output each time. The chart overlays the first eight snapshots. Later snapshots appear in the table.
- Reworked the ribbon artwork and sizes, including distinct icons for Dashboard, Range Explorer, Save Scenario, Try Example and Profile & Fit. Keyboard tips are DB, RE, SS, TE and PD.


**Version 0.8.0** introduced an interactive dashboard, scenario snapshots, historical data profiling and a launch model you can run immediately. Raw Data now keeps every completed trial.

**Download:** get the ZIP from the [latest release](https://github.com/bzilles015/ILLSim---Custom-Excel-Monte-Carlo-Add-in/releases/latest), extract it and open `Start here.html`. The [two-page quick start](docs/Quick%20start.pdf) is inside too.

**Requires:** Excel for Windows (desktop). It is VBA with a custom ribbon, so it does not run in Excel for Mac or Excel on the web.

**Start here** with the [interactive launch walkthrough](examples/Start%20here.html) or select **Try Example** on the ribbon. For the original workflow see [`docs\ILLSim_User_Guide.pdf`](docs/ILLSim_User_Guide.pdf) (earlier interface), [`docs\ILLSim_FPA_Cookbook.pdf`](docs/ILLSim_FPA_Cookbook.pdf) (worked FP&A cases), and six ready-made [example workbooks](examples/README.md) that also explain what the add-in does and how to read the results.

## Use it
1. Install: close Excel and run `pwsh -File install.ps1` (or open `build\ILLSim.xlam`, or add it under File > Options > Add-ins).
2. In your model, select a typed-in number (or a block of them) and click **Add Input**. Pick a distribution, type its numbers, and watch the preview: a histogram plus mean / P10 / P50 / P90, with a plain-English note on when to use it. Several cells at once? Tick "Scale to each cell" and the numbers scale to each cell's value. Add Input on an existing input edits it.
3. Select a result cell, click **Add Output**. **Manager** lists every input and output: Go To, Edit, Turn On / Off, Remove. **Clear Setup** removes it all (your numbers are not changed).
   Inputs show purple and outputs green (conditional formats, so your own formatting stays; toggle with **Markers**).
4. Set **Iterations** on the ribbon (default 5,000), click **Run Simulation**. Esc stops a run.
5. Results open in a new workbook: Summary (mean, sd, P5 to P95), Charts (a histogram with P10/P50/P90 lines and an S-curve per output), Sensitivity (which inputs drive each output, with a tornado chart), Raw Data, Chart Data (the numbers behind the charts), Run Log.
6. Type a number in the **Target** column on Summary (a budget, say) to see the chance of landing at or below it and above it; the target line appears on both charts. **Avg excess when above** shows how far over the target you land on average, counting only outcomes above it. For example, with outcomes 80, 100, 110 and 130 and a target of 100, the chance above is 50% and the average excess is 20. It stays blank when nothing exceeds the target. Failed trials are excluded. With no valid trials all three target metrics stay blank. Target calculations use all valid trials, including runs over 100,000 rows. Keep Raw Data unchanged so formulas agree with the static statistics.

## Explore a decision

- **Try Example** creates a new workbook with three uncertain inputs and two formula outputs. Click Quick Run. The example uses your current settings. For reproducible comparisons use fixed seed 12345 and simple sampling.
- **Dashboard** reads the selected output row on Summary. Enter a numeric target in column P before opening it, or start at the median. The new workbook holds a copy of the trial data. Change the gold target in A5 to compare average inputs for outcomes at or below the threshold with outcomes above it. A blank comparison means a group is empty or the input has no variation. The standardized shift divides the difference by the sample SD of all input draws. The comparison describes association, including effects of correlated inputs. Tail averages include ties. Review the cumulative mean for large late shifts and repeat with different seeds to check the tails.
- **Save Scenario** captures one output from Summary. Name the snapshot and keep the comparison open. Repeat for the same workbook name, sheet, cell and label. Each change is relative to the first snapshot. Use consistent targets and units. A different output starts a new comparison. Save each comparison workbook in Excel to retain it. Closing and reopening it does not reconnect the capture session.
- **Profile & Fit** summarizes a single column of numbers. Select only the observations of interest. Text, errors and blanks are excluded. Dates count as serial numbers. With 2 to 30 distinct values, copy the contents of A15 to Add Input > Discrete to reuse the observed frequencies. For larger samples, examine deciles and review whether a candidate distribution is plausible. No automatic fit or statistical significance is implied.

**Results in the model workbook.** ILLSim marks the six report sheets it creates. Running again replaces those sheets, including any manual edits. To keep a report, rename its sheets or save a copy first. If a reserved name is already used by an unmarked sheet (including reports from earlier versions), choose New workbook or rename the conflicting sheets. Protected workbook structure also requires New workbook.

**Distributions:** Normal, Lognormal, Triangular, PERT, Uniform, Discrete, Bernoulli (yes/no), Binomial (how many of N), Poisson (event counts), Beta (a rate from 0 to 1).

**Correlations** (Setup): link two inputs so they move together (growth and churn, say). Pick the pair, type a rank correlation between -1 and +1 (0.3 weak, 0.6 strong, negative = opposite), Add. Each input keeps its own distribution; only the pairing changes (Gaussian copula). Impossible sets (A-B 0.9, B-C 0.9, A-C -0.9) are refused with an explanation.

**Latin Hypercube** (Run, tick box): spreads the draws evenly across each input's range, so results settle with far fewer iterations (500 iterations land within a few hundred of the true mean instead of a few thousand). Works with correlations.

**Progress window**: shows iterations, elapsed time and time left while a run is going; Stop or Esc ends it early and still reports. Runs estimated at over 5 minutes ask first.

**Attrition Helper** (Tools): select 1 cell for a year's leavers, or 12 cells for each month's, type the starting headcount and annual attrition %, and it sets up whole-number Binomial inputs (monthly rate = 1 - (1 - annual)^(1/12)).

Not sure which distribution? Click **Which Distribution?** for a plain-English cheat sheet (PERT is the safe default for a low / likely / high estimate).

The engine attempts to restore input values after completion, Esc or an error. Check any warnings. **Restore Inputs** is for crash recovery. It replaces current numeric values, including disabled inputs, and skips formulas, text and inaccessible cells. Save a copy of important models before running. Avoid editing a workbook during a run. With manual calculation, use F9 after changing targets.
Keyboard: no shortcuts by design. Press Alt, then IS for the ILLSim tab, then the letters shown on each button.

## Build and test
```
pwsh -File build.ps1                 # build\ILLSim.xlam
pwsh -File tests\run-tests.ps1       # builds a dev copy and runs regression checks in hidden Excel
pwsh -File tests\run-tests.ps1 -Stress  # adds a 100,003-trial workbook test
pwsh -File tests\million.ps1          # full one-million-iteration engine, dashboard and export test
pwsh -File tests\verify-examples.ps1 -AddIn build\ILLSim.xlam -Examples examples
# Use an empty output folder for release checks. The three example files are written there.
New-Item -ItemType Directory -Path build\verify
pwsh -File tests\verify-release.ps1 -AddIn build\ILLSim.xlam -Folder build\verify
pwsh -File tests\ribbon-shot.ps1     # opens a visible Excel briefly, saves tests\screens\ribbon.png
pwsh -File tests\screenshots.ps1     # saves the Add Input, Attrition, Correlations, Progress and Manager windows and the charts to tests\screens\
pwsh -File tools\find-compile-error.ps1 -AddIn <file.xlam>   # reads a VBA compile error out of a hidden Excel
pwsh -File tools\make-icons.ps1      # regenerate the icons
python tools\build_quick_start.py    # regenerate docs\Quick start.pdf (needs reportlab, openpyxl)
pwsh -File tools\package-release.ps1 # build\ILLSim-<version>.zip for a GitHub release
```
Building and running developer tests require the Excel option "Trust access to the VBA project object model". Using the packaged add-in does not require this developer option.

## Where things live
- `src\` VBA source (UTF-8): `modRandom` (Mersenne Twister), `modDist` (distributions), `modEngine` (run loop and results), `modExplore` (dashboard, scenarios, demo and profile), `modSetup` (inputs and outputs stored on a very-hidden `_ILLSim` sheet in the model), `modSetupEdit` (list / edit / markers), `modPreview` (histogram picture), `modCharts` (results charts), `modSens` (rank correlation + tornado), `modCorr` (correlation pairs, Cholesky), `frmCorrelation.vba`, `frmProgress.vba`, `modAttrition` (Attrition Helper), `frmAttrition.vba`, `modGuide`, `modSettings`, `modUi`, `modRibbon`, `ribbon.xml`, `frmInput.vba` and `frmManager.vba` (windows built in code), `clsUiEvents.cls` (routes their events).
- `tests\vba\modSelfTest.bas` is imported only with `build.ps1 -Dev`.
- Settings: `%APPDATA%\ILLSim\settings.ini` (Iterations, Seed, SeedMode, ShowMarkers, Sampling, ResultsTarget). `frmSettings.vba` is the Settings window.

Regenerate the examples and PDFs: `pwsh -File tools\build-examples.ps1`, then `python tools\build_user_guide.py` and `python tools\build_cookbook.py` (the PDFs use Edge headless).

## Before public release
The name "ILLSim" is provisional (alternatives: ILLCarlo, ILLOdds, ILLRisk, ILLRoll). Decide before publishing. License: MIT.
