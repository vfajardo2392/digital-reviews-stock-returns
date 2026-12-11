# Do Digital Customer Reviews Predict Stock Returns? Conditional Evidence from Online Sentiment

Replication code, data-processing notebook, and paper files for the study by Victor Fajardo and Sergio Julio Chion Aguirre.

## Contents

- `Tesis_SDC_CSI_Stock_Returns.ipynb` — full Python notebook: Google Play review scraping, RoBERTa sentiment classification, financial and macroeconomic data collection (Yahoo Finance, FRED, University of Michigan CSI), panel construction, firm-specific dynamic OLS regressions (HAC/HC3), Wald heterogeneity tests, Bayesian shrinkage regression (Normal-Inverse-Gamma priors), and out-of-sample forecasting. Cell outputs have been cleared to keep the file lightweight; re-running requires Google Drive mount paths used in the original Colab environment.
- `Paper_v2_compressed_submission_ready.docx` — current, submission-ready draft of the manuscript.
- `Paper_original_47pages.docx` — original full-length draft, kept for reference.
- `build_scripts/` — Node.js (`docx` package) scripts used to assemble the compressed manuscript programmatically (`main.js` body content, `references.js` reference list, `build.js` formatting helpers, `assemble.js` entry point).

## Sample

23 US consumer-facing firms (2021-2025), digital consumer sentiment (DCS) derived from mobile app reviews, moderated by the University of Michigan Index of Consumer Sentiment (CSI).

## Contact

Victor Fajardo, Centrum PUCP.
