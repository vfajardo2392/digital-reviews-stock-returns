const fs = require('fs');
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType,
  Table, TableRow, TableCell, WidthType, ImageRun, PageBreak, SectionType
} = require('docx');
const { P, H1, H2, EQ, tableLabel, figureLabel, note, buildTable, parseInline, FONT, BODY_SIZE } = require('./build.js');

const children = [];

// ---------------- Title ----------------
children.push(new Paragraph({
  alignment: AlignmentType.CENTER,
  spacing: { after: 120 },
  children: [new TextRun({ text: "Do Digital Customer Reviews Predict Stock Returns? Conditional Evidence from Online Sentiment", font: FONT, size: 30, bold: true })],
}));
children.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 }, children: [new TextRun({ text: "Víctor José Fajardo Piñán", font: FONT, size: 24 })] }));
children.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 300 }, children: [new TextRun({ text: "Sergio Julio Chion Aguirre", font: FONT, size: 24 })] }));

// ---------------- Abstract ----------------
children.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 120, after: 160 }, children: [new TextRun({ text: "Abstract", font: FONT, size: 26, bold: true })] }));

const abstractParas = [
"Digital consumer reviews may convey firm-specific information that is not immediately or uniformly reflected in stock prices. Market efficiency implies that public information should be rapidly incorporated into prices, yet behavioural finance points to the possibility of delayed and heterogeneous information processing. This study examines the association between digital consumer sentiment (DCS), extracted from mobile application reviews using RoBERTa, and subsequent monthly stock returns, and tests whether this association is conditioned by aggregate consumer confidence, measured by the University of Michigan Index of Consumer Sentiment (CSI).",
"The analysis covers 23 publicly traded consumer-facing US firms over 2021-2025 (1,380 firm-month observations). The empirical strategy combines pooled and firm-level panel regressions, dynamic autoregressive specifications with exogenous regressors (VARX-style models), Bayesian shrinkage estimation, macroeconomic sensitivity tests, and out-of-sample forecast comparisons, with false-discovery-rate corrections applied throughout to separate robust associations from potentially spurious ones.",
"Firm-level tests confirm significant cross-firm heterogeneity in both the DCS-return association and its moderation by consumer confidence. Walmart exhibits a significant positive association between digital consumer sentiment and subsequent stock returns, concentrated at longer lags (three- to four-month horizons), consistent with delayed rather than immediate incorporation of this information. Aggregate consumer confidence, in turn, positively moderates the DCS-return relationship for Papa John's, strengthening the sentiment-return slope as confidence rises. These firm-specific associations are not uniform across the sample, underscoring that the financial relevance of digital consumer sentiment depends on firm context and temporal structure rather than operating as a general market-wide effect.",
"The study contributes to marketing and behavioural finance by showing that consumer-generated information can carry delayed, firm- and context-conditional relevance for financial markets. By integrating firm-specific digital evaluations with aggregate consumer confidence, it offers evidence that this relevance depends on both the company and the temporal horizon considered."
];
abstractParas.forEach(t => children.push(P(t)));
children.push(P("Keywords: digital consumer sentiment; mobile app reviews; RoBERTa; stock returns; consumer confidence; behavioural finance.", { italics: false }));

children.push(new Paragraph({ children: [new PageBreak()] }));

// ================= 1. Introduction =================
children.push(H1("Introduction", "1"));
[
"Digital reviews have turned customer experience into a public, frequent, firm-specific information stream. In consumer-facing firms, these comments can capture shifts in perceived quality and service, and their evolution may offer early signals of business and stock-market outcomes (Tirunillai & Tellis, 2012; Luo, 2007; Naumzik et al., 2022). This is especially relevant when a mobile application is a central channel for search, purchase, delivery, or service, since service quality and satisfaction are linked to loyalty, repeat patronage, revenue, and shareholder value (Heskett et al., 1994; Mittal et al., 2005). Consumer-generated content can therefore complement conventional indicators with information closer to the experiences that later shape firm outcomes (Fader & Winer, 2012).",
"This potential value creates an information-processing problem. The efficient market hypothesis holds that public information is rapidly priced, so observable review content should have no systematic association with subsequent returns once investors process it (Fama, 1970). Behavioural finance counters that limited attention, interpretation biases, and limits to arbitrage can delay or make uneven the incorporation of such signals (Barberis et al., 1998; Barberis & Thaler, 2003). Mobile app reviews sharpen this tension: they are public and timely, yet dispersed, unstructured, and written to communicate experience rather than inform investment decisions. The question, then, is whether, and over what horizon, this information is associated with subsequent returns.",
"Marketing research gives reason to expect the textual content of reviews to be informative in its own right, beyond the summary conveyed by star ratings: text can reveal valued attributes, competitive positioning, and outcomes that an average rating obscures (Archak et al., 2011; Netzer et al., 2012), and user-generated content has been linked to stock performance (Tirunillai & Tellis, 2012). Building on this evidence and on recent work tying mobile-app-level information directly to firm valuation (Chen et al., 2024), the present study focuses on sentiment derived from the written content of mobile app reviews and its association with subsequent monthly stock returns, including the timing of that association and its sensitivity to financial and macroeconomic conditions.",
"Three related constructs must be distinguished. Digital consumer sentiment (DCS) is defined here as the firm-specific evaluative tone expressed by users describing their experience with a mobile application or the service it provides. This differs from investor sentiment, which reflects financial market participants' beliefs about assets (Baker & Wurgler, 2006, 2007), and from aggregate consumer confidence, a third construct capturing households' assessments of their own finances and the broader economy. This study uses the University of Michigan Index of Consumer Sentiment (CSI) for the latter (Curtin, 2007, 2019). DCS therefore refers to evaluations tied to a single business, while CSI reflects consumers' general economic outlook, a distinction that lets us ask whether firm-specific sentiment is associated with returns, and whether that association depends on the broader economic climate.",
"Measuring DCS also requires care. Reviews are posted voluntarily, outside any probability sample, and likely over-represent intense opinions (Han & Anderson, 2020). Given the volume of reviews, manual coding is impractical, and contextual language models such as RoBERTa, which represent words relative to surrounding text, offer a more suitable basis than dictionary methods for handling negation and context-dependent polarity (Devlin et al., 2018; Liu et al., 2019); recent applications of transformer-based models to financial and review text support this choice while underscoring that classifier accuracy must still be validated on the specific corpus used (Lengkeek et al., 2023).",
"Two gaps motivate the present design. First, how far sentiment extracted specifically from mobile-app review text is associated with subsequent firm-level returns, net of financial dynamics and macroeconomic conditions, remains under-examined. Second, the moderating role of aggregate consumer confidence in this relationship needs further study: recent evidence on consumer confidence and market returns is itself mixed and time-varying (Gaspar & Jiaming, 2023), which argues for testing the moderation directly rather than assuming it. The relevance of DCS may also differ across firms, since mobile applications play different roles in different business models, central to transactions for some (e.g., delivery or ride-hailing platforms; cf. Fernandes, 2024, on ridesharing reviews and returns), peripheral for diversified retailers with extensive physical networks, and may vary across lag horizons as information becomes financially relevant at different speeds.",
"Against this background, the study addresses the following research question:",
].forEach(t => children.push(P(t)));

children.push(P("RQ: How, and under what firm-specific, temporal, and macroeconomic conditions, is digital consumer sentiment associated with subsequent monthly stock returns?", { bold: false }));

[
"This motivates three hypotheses: the association between DCS and subsequent returns (H1), the moderating role of aggregate consumer confidence (H2), and heterogeneity in these relationships across firms (H3). To address it, the study examines sentiment extracted from mobile app reviews and monthly financial data for 23 publicly traded consumer-facing firms between 2021 and 2025, combining text-based sentiment measurement with firm-level financial dynamics and aggregate consumer confidence. The remaining sections derive the hypotheses, present the empirical analysis and its heterogeneity, and discuss the findings' theoretical and managerial implications."
].forEach(t => children.push(P(t)));

// ================= 2. Literature Review =================
children.push(H1("Literature Review", "2"));
children.push(P("This review draws on research on user-generated content, electronic word of mouth (eWOM), consumer experience, information incorporation, and aggregate consumer confidence (Fader & Winer, 2012; Babić Rosario et al., 2020; Barberis & Thaler, 2003; Curtin, 2019; Liu et al., 2024), moving from the measurement of the firm-specific signal to its financial relevance, the moderating role of confidence, and differences across firms and lags."));

children.push(H2("2.1 Digital Consumer Sentiment as a Firm-Specific Signal"));
[
"Mobile app reviews are a form of eWOM: public evaluations grounded in consumption experience, distinct from firm-sponsored communication (Hennig-Thurau et al., 2004; Chen & Xie, 2008). This study operationalises DCS as the firm-specific evaluative polarity expressed in the textual reviews of a mobile application or the service accessed through it, adapting the broader construct of online consumer sentiment to this setting (Hennig-Thurau et al., 2004; Homburg et al., 2015).",
"Because participation is voluntary, reviewers self-select and may skew toward extreme evaluations (Han & Anderson, 2020); DCS is therefore best read as sentiment expressed on the platform rather than as average satisfaction among all consumers (Babić Rosario et al., 2020). This limitation does not eliminate the signal's informational value: text can reveal valued attributes and competitive positioning that an average star rating does not (Archak et al., 2011; Netzer et al., 2012; Lee & Koshoev, 2023), and the temporal sequence of evaluations can itself anticipate business deterioration (Naumzik et al., 2022). Contextual language models such as BERT and RoBERTa, which capture negation and context-dependent polarity, provide a more suitable basis than dictionary methods for extracting this signal at scale (Devlin et al., 2018; Liu et al., 2019), although their validity still depends on alignment between method, construct, and context (Humphreys & Wang, 2018).",
"DCS must be kept conceptually distinct from investor sentiment, which reflects financial market participants' beliefs about assets (Baker & Wurgler, 2006, 2007; Santi, 2023), and from aggregate consumer confidence, which summarises households' views of their own finances and the broader economy (Curtin, 2007, 2019). Each arises from different participants and mechanisms (Tirunillai & Tellis, 2012).",
].forEach(t => children.push(P(t)));

children.push(H2("2.2 From Digital Consumer Sentiment to Subsequent Stock Returns"));
[
"Consumer experience gives DCS economic content: service quality and satisfaction are linked to loyalty, retention, revenue growth, and profitability through the service-profit chain (Heskett et al., 1994; Mittal et al., 2005), and customer-related nonfinancial indicators can anticipate outcomes that later appear in accounting measures (Ittner & Larcker, 2003). Reviews are not formal satisfaction surveys, but their tone may capture changes in perceived quality before these are reflected in sales, margins, or cash flow.",
"Consumer-generated content also shapes other users' decisions: reviews reduce quality uncertainty and affect purchase decisions and sales (Chevalier & Mayzlin, 2006; Chen & Xie, 2008), and meta-analytic evidence confirms a positive average relationship between eWOM and sales, varying by platform, product, and metric (Babić Rosario et al., 2016). This logic extends to stock performance: negative consumer voice has been linked to firm-idiosyncratic returns (Luo, 2007), the volume and valence trajectory of user-generated content has been linked to stock performance (Tirunillai & Tellis, 2012), and, in more recent and more directly comparable evidence, consumer sentiment extracted from e-commerce reviews is associated with subsequent stock returns in other markets (Wu et al., 2025), while app-level information is itself priced by investors, albeit incompletely (Chen et al., 2024).",
"This potential relationship is in tension with the efficient market hypothesis, under which public information should be rapidly priced (Fama, 1970). Behavioural finance instead points to limited attention and limits to arbitrage as sources of delayed or uneven incorporation (Barberis et al., 1998; Barberis & Thaler, 2003), plausible here because reviews are dispersed, unstructured, and written to communicate experience rather than inform investors. Accordingly, higher DCS may reflect improvements in perceived experience with implications for future revenue and cash flows, and if this information is incorporated gradually, higher DCS may be positively associated with subsequent monthly returns.",
].forEach(t => children.push(P(t)));
children.push(P("H1. Higher levels of digital consumer sentiment are positively associated with subsequent monthly stock returns among consumer-facing firms.", { bold: true, spacingAfter: 240 }));

children.push(H2("2.3 Aggregate Consumer Confidence as a Moderator"));
[
"Aggregate consumer confidence captures households' assessments of their current and expected finances and the broader economy (Curtin, 2007, 2019), and has been linked to household spending and asset valuation (Carroll et al., 1994; Lemmon & Portniaguina, 2006), though recent evidence on its relationship with market returns is mixed and appears to vary across time periods and regions (Gaspar & Jiaming, 2023), which is one reason to test its moderating role directly rather than assume it.",
"When confidence is high, households are more willing to sustain consumption, which may strengthen the translation of a favourable firm experience into demand, repeat patronage, and future cash flows (Carroll et al., 1994; Heskett et al., 1994). When confidence is low, household caution may weaken that progression even where DCS remains favourable (Mittal et al., 2005; Lemmon & Portniaguina, 2006). This implies positive complementarity between the firm-specific signal and aggregate confidence, motivating H2.",
].forEach(t => children.push(P(t)));
children.push(P("H2. Aggregate consumer confidence positively moderates the association between digital consumer sentiment and subsequent monthly stock returns.", { bold: true, spacingAfter: 240 }));

children.push(H2("2.4 Firm-Level Heterogeneity"));
children.push(P("The DCS-return association may differ across firms because mobile applications play different roles in different business models: a primary transaction channel for some (delivery, ride-hailing, and booking platforms), one component among several for diversified retailers with extensive physical networks (Verhoef et al., 2015). Prior work shows that the relationship between online reviews and performance depends on brand strength and product category (Ho-Dac et al., 2013) and varies across platforms, products, and metrics (Babić Rosario et al., 2016); sector-specific evidence on ride-hailing reviews and returns reinforces that this heterogeneity extends to financial outcomes (Fernandes, 2024). The moderating role of aggregate confidence may likewise differ across firms whose customer interactions are not equally sensitive to the broader consumption environment."));
children.push(P("H3. The association between digital consumer sentiment and subsequent monthly stock returns, and its moderation by aggregate consumer confidence, differ significantly across firms.", { bold: true, spacingAfter: 240 }));

children.push(H2("2.5 Conceptual Integration"));
children.push(P("H1 proposes that DCS is positively associated with subsequent monthly returns; H2 asks whether this varies with aggregate consumer confidence (CSI); H3 asks whether both associations differ across firms, since mobile applications serve different functions across business models. Figure 1 presents the three hypothesised relationships."));

// Figure 1
figureLabel(1, "Conceptual Model of Digital Consumer Sentiment, Stock Returns, and Aggregate Consumer Confidence").forEach(p => children.push(p));
try {
  const img = fs.readFileSync('./unpacked/word/media/image1.png');
  children.push(new Paragraph({
    alignment: AlignmentType.CENTER,
    children: [new ImageRun({ data: img, transformation: { width: 500, height: 168 }, type: "png" })],
  }));
} catch (e) { console.error('image load failed', e.message); }
children.push(note("Note. The figure represents hypothesised associations rather than causal effects. H1 denotes the association between digital consumer sentiment and subsequent stock returns; H2 represents the moderating role of aggregate consumer confidence; H3 indicates that these relationships may differ across firms. Lag structures and control variables are omitted for clarity."));

// ================= 3. Method =================
children.push(H1("Method", "3"));
children.push(H2("3.1 Research Design and Sample"));
[
"The study used a quantitative, longitudinal, non-experimental design with the firm-month as the unit of analysis (Wooldridge, 2010), covering January 2021 to December 2025. Monthly frequency allowed individual reviews to be aggregated into comparable firm-level sentiment indicators, aligned with stock returns and the CSI, and permitted the examination of lagged associations over short, interpretable horizons.",
"The sample comprised 23 publicly traded consumer-facing companies across restaurants, retail, e-commerce, grocery, travel, accommodation, delivery, and mobility, selected purposively for the availability of financial data, an identifiable mobile application with consumer reviews, and the relevance of digital interactions to the customer relationship. The initial panel contained 1,380 firm-month observations (60 months x 23 firms) before lag construction; the effective sample varied with lag order and control availability. Principal estimations were firm-specific; complementary panel specifications assessed cross-firm relationships and formally tested coefficient heterogeneity. Table 1 lists the sample by sector.",
].forEach(t => children.push(P(t)));

tableLabel(1, "Companies in the Sample, by Sector").forEach(p => children.push(p));
children.push(buildTable(
  ["Sector", "Ticker", "Company", "App / Activity"],
  [
    ["Accommodation & hospitality", "HLT", "Hilton Worldwide Holdings", "Hilton Honors"],
    ["Accommodation & hospitality", "MAR", "Marriott International", "Marriott Bonvoy"],
    ["Delivery & mobility", "DASH", "DoorDash, Inc.", "DoorDash"],
    ["Delivery & mobility", "LYFT", "Lyft, Inc.", "Lyft"],
    ["Delivery & mobility", "UBER", "Uber Technologies", "Uber Eats"],
    ["Online marketplaces", "EBAY", "eBay Inc.", "eBay"],
    ["Online marketplaces", "ETSY", "Etsy, Inc.", "Etsy"],
    ["Grocery retail", "KR", "The Kroger Co.", "Kroger"],
    ["Restaurants & food service", "CMG", "Chipotle Mexican Grill", "Chipotle"],
    ["Restaurants & food service", "DPZ", "Domino's Pizza", "Domino's"],
    ["Restaurants & food service", "MCD", "McDonald's Corporation", "McDonald's"],
    ["Restaurants & food service", "PZZA", "Papa John's International", "Papa Johns"],
    ["Restaurants & food service", "SBUX", "Starbucks Corporation", "Starbucks"],
    ["Restaurants & food service", "WEN", "The Wendy's Company", "Wendy's"],
    ["Retail & home improvement", "BBY", "Best Buy Co.", "Best Buy"],
    ["Retail & home improvement", "HD", "The Home Depot", "Home Depot"],
    ["Retail & home improvement", "LOW", "Lowe's Companies", "Lowe's"],
    ["Retail & home improvement", "TGT", "Target Corporation", "Target"],
    ["Retail & home improvement", "WMT", "Walmart Inc.", "Walmart"],
    ["Travel & booking", "ABNB", "Airbnb, Inc.", "Airbnb"],
    ["Travel & booking", "BKNG", "Booking Holdings", "Booking.com"],
    ["Travel & booking", "EXPE", "Expedia Group", "Expedia"],
    ["Travel & booking", "TRIP", "Tripadvisor, Inc.", "Tripadvisor"],
  ]
));
children.push(note("Note. Sector classifications are for analytical purposes only. For UBER, reviews analysed corresponded to the Uber Eats application. DCS was constructed from written review content rather than star ratings."));

children.push(H2("3.2 Data Sources and Integration"));
[
"Consumer reviews were obtained from public Google Play pages via the google-play-scraper Python package, retaining review text, dates, ratings, and metadata; the DCS measure used text content only. Monthly stock data came from Yahoo Finance (yfinance), with the S&P 500 benchmark retrieved as SPY and automatically replaced by the ^GSPC index series if the SPY download was unavailable. The CSI came from the University of Michigan's Surveys of Consumers. Macroeconomic series came from Federal Reserve Economic Data (FRED): real disposable personal income (DSPIC96), the unemployment rate (UNRATE), and the Baa-10-year Treasury spread (BAA10Y, FRED's own pre-computed series), drawing on underlying Bureau of Economic Analysis and Bureau of Labor Statistics sources. All macroeconomic series were retrieved at their most recently revised (current) vintage rather than as point-in-time real-time releases, which Section 6 discusses as a limitation for real-time forecastability claims.",
"Review-level sentiment was aggregated by firm-month, prices were converted to returns, and lagged regressors related information observed in preceding months to the return recorded in month t. Temporal precedence reduces contemporaneous overlap but does not by itself establish causality. The complete data-processing and estimation code is available at [REPOSITORY LINK]; the dataset excludes personal identifiers.",
].forEach(t => children.push(P(t)));

children.push(H2("3.3 Measurement of Variables"));
children.push(P("Digital consumer sentiment. DCS was estimated with a RoBERTa-based classifier (Devlin et al., 2018; Liu et al., 2019), which assigns each review j of firm i in month t probabilities (P+, P0, P-) across positive, neutral, and negative categories (summing to one). The review-level score is their expected value under +1/0/-1 coding:"));
children.push(EQ("DCSᵢⱼₜ = P⁺ᵢⱼₜ − P⁻ᵢⱼₜ    (range −1 to +1)"));
children.push(P("The firm-month indicator DCSᵢₜ is the unweighted mean of DCSᵢⱼₜ across the nᵢₜ reviews with valid scores that month, so every review contributes equally regardless of its star rating."));

children.push(P("Monthly stock returns. The logarithmic return uses adjusted closing prices (Campbell et al., 1997):"));
children.push(EQ("Rᵢₜ^log = 100 × ln(Cᵢₜ^adj / Cᵢ,ₜ₋₁^adj)"));
children.push(P("The market-adjusted return subtracts the contemporaneous S&P 500 logarithmic return (SPY, with ^GSPC as fallback):"));
children.push(EQ("Rᵢₜ^MA = Rᵢₜ^log − Rₜ^M"));

children.push(P("Aggregate consumer confidence. The CSI was standardised over the sample period (CSIᵗᶻ = (CSIₜ − mean)/SD), so that zero represents the period average."));
children.push(P("Macroeconomic controls. Three lagged (t−1) controls were added progressively in sensitivity specifications: real disposable personal income growth, the unemployment rate, and the Baa-10-year Treasury yield spread, representing purchasing capacity, labour-market conditions, and financial risk, respectively. Table 2 summarises all variables."));

tableLabel(2, "Operationalisation of Variables").forEach(p => children.push(p));
children.push(buildTable(
  ["Variable", "Function", "Measurement", "Timing"],
  [
    ["Log stock return", "Dependent", "100 x log difference in adjusted prices", "t"],
    ["Market-adj. return", "Alt. dependent", "Log return minus S&P 500 log return x100", "t"],
    ["DCS", "Main explanatory", "Monthly mean of RoBERTa (P+ - P-)", "t-h"],
    ["CSI", "Moderator", "Standardised Michigan Consumer Sentiment Index", "t-h"],
    ["DCS x CSI", "Interaction", "Product of lagged DCS and lagged standardised CSI", "t-h"],
    ["Prior returns", "Autoregressive control", "Lagged dependent-variable values", "t-h"],
    ["Income growth", "Macro control", "Monthly % growth, real disposable income", "t-1"],
    ["Unemployment rate", "Macro control", "Monthly unemployment %", "t-1"],
    ["Baa-Treasury spread", "Financial control", "Baa yield minus 10-yr Treasury yield", "t-1"],
  ],
  undefined
));
children.push(note("Note. i = company; t = month; h in {1,2,3,4} = an individual monthly lag. FRED = Federal Reserve Economic Data. Macroeconomic controls were introduced progressively to assess sensitivity."));

children.push(H2("3.4 Econometric Specification for H1 and H2"));
children.push(P("Firm-specific dynamic regressions, estimated separately by OLS for each firm, return measure, and lag order p (1-4), tested H1:"));
children.push(EQ("Rᵢ,ₜ = αᵢ + Σₕ φᵢₕRᵢₜ₋ₕ + Σₕ βᵢₕDCSᵢₜ₋ₕ + Σₕ γᵢₕCSIᵗᶻₜ₋ₕ + εᵢₜ"));
children.push(P("and, adding the interaction, H2:"));
children.push(EQ("Rᵢ,ₜ = αᵢ + Σₕ φᵢₕRᵢₜ₋ₕ + Σₕ βᵢₕDCSᵢₜ₋ₕ + Σₕ γᵢₕCSIᵗᶻₜ₋ₕ + Σₕ δᵢₕ(DCSᵢₜ₋ₕ × CSIᵗᶻₜ₋ₕ) + εᵢₜ"));
children.push(P("A positive, significant βᵢₕ supports H1 at that lag; a positive, significant δᵢₕ supports H2. Because CSI is standardised, β in the interaction model is the conditional DCS association at the CSI reference mean; positive moderation can coexist with a negative underlying slope (Aiken & West, 1991). The interaction specification was further extended with the three lagged macroeconomic controls to test sensitivity."));

children.push(H2("3.5 Inference, Multiple Comparisons, and Diagnostics"));
[
"Regressions used HAC standard errors (Newey & West, 1987; 3-month lag) with HC3 errors as a complementary check (MacKinnon & White, 1985), given the short series (approximately 55-58 effective observations per firm). Cumulative associations summed coefficients across the included lags (ΣB for H1, ΣD for H2); their significance was assessed from the full coefficient covariance matrix.",
"Because many firms, returns, lags, and specifications were tested, the Benjamini-Hochberg procedure controlled the false discovery rate (FDR; Benjamini & Hochberg, 1995); a result is described as robust when p_HAC < .05, p_HC3 < .05, and q_BH < .05. Cumulative H1/H2 tests used broad adjustment families; lag-specific and conditional-marginal results used separate, narrower families and are treated as exploratory. Standard regression diagnostics (Breusch-Pagan, White, Breusch-Godfrey, Ljung-Box, Durbin-Watson, Jarque-Bera, Shapiro-Wilk, Ramsey RESET, variance inflation factors) informed interpretation without serving as mechanical selection criteria.",
].forEach(t => children.push(P(t)));

children.push(H2("3.6 Firm-Level Heterogeneity (H3)"));
children.push(P("H3 was tested formally, not merely inferred from differing individual p-values. Panel specifications with firm and month fixed effects (which absorb the common CSI level) compared firm-specific slopes within one framework, with Wald restrictions testing the equality of all 23 firm-specific DCS slopes, and separately of all 23 DCS x CSI slopes. Rejection indicates that at least one slope differs across firms, without identifying which business characteristic explains the difference or requiring a common sign."));

children.push(H2("3.7 Dynamic (VARX-Style) and Bayesian Estimation"));
children.push(P("The dynamic equations above were estimated for each firm, return measure, and lag order (1-4), yielding 184 firm-return-lag combinations (23 firms x 2 returns x 4 lags); these are termed VARX-style for their autoregressive-with-exogenous-regressors structure, estimated as individual return equations rather than a jointly estimated VAR system (Lutkepohl, 2005). A Bayesian counterpart assessed sensitivity to coefficient uncertainty given the short series, using independent conjugate Normal-Inverse-Gamma priors by equation, with shrinkage increasing for more distant lags. The principal specification used a shrinkage intensity of lambda = 10.0, an Inverse-Gamma prior on the residual variance (shape = 2.0, scale = 1.0), and 3,000 posterior draws per model, with a fixed random seed for reproducibility; a sensitivity check re-estimated all models at lambda in {1.0, 10.0, 30.0}, with the lambda value fixed in advance and never selected using the out-of-sample evaluation months. Posterior sign probabilities are not treated as equivalent to HAC/HC3 p-values or FDR decisions."));

children.push(H2("3.8 Out-of-Sample Forecast Evaluation"));
children.push(P("An expanding-window procedure compared forecasts from a parsimonious benchmark (lagged returns and CSI) against specifications adding DCS, the DCS x CSI interaction, and the macroeconomic controls, on common forecast dates within each firm, return measure, and lag order. The macroeconomic-controlled comparison retained 15 common monthly forecasts per firm-return-lag group (2,760 forecasts overall) after complete-case restrictions. Accuracy was summarised by RMSE; given the short window, comparisons are descriptive rather than formal tests of superior accuracy, and the exercise is better described as pseudo-out-of-sample than as a verified real-time strategy, since a one-month control lag does not confirm real-time data availability."));

// ================= 4. Results =================
children.push(H1("Results", "4"));
children.push(H2("4.1 Analytical Sample and Sequence of Estimation"));
children.push(P("The analysis used 1,380 firm-month observations for 23 firms (60 months each) over January 2021-December 2025. Results were built in stages: pooled firm-month models, firm-specific regressions, formal heterogeneity tests, dynamic regressions with one-to-four lags and macroeconomic controls, and Bayesian and forecasting checks as complementary evidence (Table 3). This ordering matters because a pooled coefficient, an individual firm coefficient, an interaction coefficient, and an out-of-sample result each answer a different question; a statistically detectable in-sample association need not improve forecasts."));

tableLabel(3, "Analytical Coverage and Estimation Stages").forEach(p => children.push(p));
children.push(buildTable(
  ["Stage", "Coverage", "Purpose"],
  [
    ["Initial firm-month panel", "23 firms x 60 months = 1,380 obs.", "Common data framework before lags"],
    ["Pooled fixed-effects analysis", "32 completed estimates", "Common association of DCS and DCS x CSI"],
    ["Firm-level dynamic regressions", "23 firms; 2 returns; lags 1-4", "Individual and cumulative coefficients"],
    ["Macroeconomic extensions", "920 nested OLS equations", "Sensitivity to income, unemployment, Baa spread"],
    ["Bayesian dynamic regressions", "184 specifications; 3,000 draws each", "Shrinkage and posterior sign probabilities"],
    ["Expanding-window forecasts", "2,760 evaluated forecasts", "Descriptive out-of-sample RMSE comparison"],
  ]
));
children.push(note("Note. The 920 figure counts fitted nested equations, not independent hypotheses."));

children.push(H2("4.2 Pooled Associations and Cross-Firm Heterogeneity"));
children.push(P("No pooled specification yielded an FDR-robust positive DCS coefficient or DCS x CSI interaction common to the sample (32/32 pooled estimates completed, none robust), the expected result if the signal's relevance is firm-specific rather than universal. Formal coefficient-equality (Wald) tests, estimated from a two-way fixed-effects panel with firm and month indicators, confirmed this: firm-specific DCS slopes differed significantly (W = 70.26, p < .001), as did the DCS x CSI slopes (W = 62.78, p < .001), consistent with H3. The two return definitions yielded identical Wald statistics because the market-adjusted return subtracts a common monthly market component that the month fixed effects already absorb, so the within-firm variation used to test slope equality is unaffected by that subtraction. This formal heterogeneity test is a different claim from simply observing that one firm's coefficient is significant and another's is not, and it justifies examining firms individually."));

children.push(H2("4.3 Firm-Specific Associations: Evidence for H1"));
[
"Consistent with H3, the firm-level results were heterogeneous. The clearest positive evidence for H1 was for Walmart: a cumulative DCS coefficient of +18.67 for logarithmic returns in the four-lag specification (FDR-adjusted q = .001), robust to HAC and HC3 inference. The lag-level pattern showed that this cumulative effect was concentrated at longer horizons, the third-month coefficient was negative (-19.43) while the fourth-month coefficient was positive and larger (+22.24), both individually significant, consistent with delayed rather than immediate incorporation of this information, and with a conditional marginal slope of +33.61 (95% CI [16.47, 50.75]) when CSI is one standard deviation above its mean.",
"A smaller set of firms (Lyft, eBay, Wendy's) showed statistically significant negative cumulative DCS associations in specific lag/return/specification combinations, and the Bayesian estimates reinforced the negative pattern for Lyft and Wendy's. These results do not overturn the Walmart finding; rather, together with the Wald tests above, they illustrate why H1 should be interpreted firm-by-firm rather than as a universal relationship. A full breakdown of all firm-level estimates, including these secondary findings, is provided in Table 4.",
].forEach(t => children.push(P(t)));

tableLabel(4, "Selected Statistically Robust Cumulative DCS Associations (H1)").forEach(p => children.push(p));
children.push(buildTable(
  ["Firm", "Return", "Lags", "Specification", "SB", "Global q"],
  [
    ["Walmart (WMT)", "Log", "4", "Direct DCS association", "+18.67", ".001"],
    ["Papa John's (PZZA)", "Adjusted", "4", "Direct DCS association", "+74.03", ".035"],
    ["Lyft (LYFT)", "Log", "1", "Direct DCS association", "-26.81", ".019"],
    ["eBay (EBAY)", "Adjusted", "3", "DCS moderation + macro controls", "-49.98", ".004"],
    ["Wendy's (WEN)", "Adjusted", "3", "Direct DCS association", "-17.95", ".002"],
  ]
));
children.push(note("Note. SB (Sigma-beta) is the sum of DCS coefficients across all included monthly lags. Direct DCS association includes lagged returns, DCS and CSI, without interaction. Estimates satisfy HAC, HC3, and Benjamini-Hochberg FDR criteria (q < .05)."));

children.push(H2("4.4 Aggregate Consumer Confidence as a Moderator: Evidence for H2"));
[
"The clearest positive evidence for H2 was for Papa John's: a positive cumulative DCS x CSI interaction for logarithmic returns at one, two, and three lags (+42.71, +56.88, +85.68; global q = .020, .004, < .001) and for market-adjusted returns at three lags (+75.02; q < .001), indicating a more positive DCS-return slope as aggregate consumer confidence rises, rather than an unconditionally positive DCS slope. At the CSI reference level, Papa John's three-lag cumulative DCS coefficient was +8.17, rising by the full interaction amount (+85.68) for a one-standard-deviation increase in CSI.",
"Positive moderation in specific specifications also appeared for Lowe's, Starbucks, and Wendy's, while McDonald's showed the opposite pattern: a negative DCS x CSI interaction that persisted across two-, three-, and four-lag specifications and progressively expanded macroeconomic controls (-11.44 to -21.83, all q < .05), also supported by the Bayesian posterior. As with H1, this contrast across firms is itself evidence for H3 rather than a contradiction of the Papa John's finding, and the full set of estimates is reported in Table 5.",
].forEach(t => children.push(P(t)));

tableLabel(5, "Selected Statistically Robust Cumulative Moderation Coefficients (H2)").forEach(p => children.push(p));
children.push(buildTable(
  ["Firm", "Return", "Lags", "Specification", "SD", "Global q"],
  [
    ["Papa John's (PZZA)", "Log", "1", "DCS x CSI moderation", "+42.71", ".020"],
    ["Papa John's (PZZA)", "Log", "3", "DCS x CSI moderation", "+85.68", "<.001"],
    ["Papa John's (PZZA)", "Adjusted", "3", "DCS x CSI moderation", "+75.02", "<.001"],
    ["Lowe's (LOW)", "Adjusted", "2", "Moderation + income/unemployment", "+17.63", ".037"],
    ["Starbucks (SBUX)", "Adjusted", "1", "DCS x CSI moderation", "+10.62", ".045"],
    ["Wendy's (WEN)", "Adjusted", "3", "Moderation + income/unemployment", "+12.09", ".013"],
    ["McDonald's (MCD)", "Adjusted", "2-4", "Moderation + credit-spread control", "-11.44 to -21.83", "<=.045"],
  ]
));
children.push(note("Note. SD (Sigma-delta) is the sum of DCS x CSI coefficients across included monthly lags. McDonald's row summarises three lag orders (2, 3, 4) all showing negative, significant moderation."));

children.push(H2("4.5 Temporal Patterns, Bayesian Sensitivity, and Out-of-Sample Performance"));
[
"Two further checks qualify the headline findings. First, lag-level analysis confirmed that cumulative coefficients can mask opposite signs at individual lags (as for Walmart, above, and similarly for Best Buy's interaction coefficients); a descriptive quantile analysis found variation in signs across the conditional return distribution but no significant differences after FDR adjustment, so claims about quantile-varying effects are not supported. Second, the Bayesian re-estimation (184 models, 3,000 draws each) reinforced the Walmart-type and Papa John's-type patterns found under the principal prior, but no positive H1 or H2 finding satisfied a stricter 95% directional criterion across all three sensitivity priors, indicating that posterior support, while present, is not uniformly prior-robust.",
"Finally, an expanding-window forecasting exercise (2,760 forecasts; 15 common months per firm-return-lag group) found that adding DCS, the DCS x CSI interaction, and macroeconomic controls did not improve average forecast accuracy relative to a simple autoregressive-plus-CSI benchmark: mean RMSE rose monotonically with model complexity in every lag order and return definition (Table 6; e.g., for one-lag adjusted returns, RMSE rose from 8.14 in the baseline to 8.97 with full controls). A historically significant in-sample association, in other words, need not translate into a usable forecasting advantage.",
].forEach(t => children.push(P(t)));

tableLabel(6, "Out-of-Sample Mean RMSE in the Common Macroeconomic Comparison").forEach(p => children.push(p));
children.push(buildTable(
  ["Return", "Lags", "Baseline", "+ DCS", "+ Interaction", "Full controls"],
  [
    ["Adjusted", "1", "8.14", "8.29", "8.42", "8.97"],
    ["Adjusted", "2", "8.19", "8.33", "8.59", "9.37"],
    ["Adjusted", "3", "8.47", "8.98", "9.15", "10.00"],
    ["Adjusted", "4", "8.89", "9.75", "10.27", "11.77"],
    ["Log", "1", "8.64", "8.87", "9.26", "10.16"],
    ["Log", "2", "8.68", "9.04", "9.54", "10.63"],
    ["Log", "3", "9.02", "9.84", "10.26", "11.59"],
    ["Log", "4", "9.45", "10.86", "11.59", "13.62"],
  ]
));
children.push(note("Note. Lower RMSE indicates better average forecast accuracy. Values are arithmetic means of firm-level RMSE on common evaluation dates within each lag order."));

// ================= 5. Discussion =================
children.push(H1("Discussion", "5"));
children.push(H2("5.1 Firm-Level and Temporal Specificity of the Signal"));
children.push(P("The central empirical pattern is specificity, not universality: a positive, lag-dependent DCS-return association for Walmart (H1) and positive CSI moderation for Papa John's (H2), set against formally confirmed cross-firm heterogeneity (Section 4.2) and a small number of firms showing the opposite sign. A plausible reading is that app reviews carry information of different scope across business models, closely tied to ordering, loyalty, and delivery experience for some firms, only one channel among several for diversified retailers (Ho-Dac et al., 2013; Babic Rosario et al., 2016; Fernandes, 2024), but this study did not directly measure app revenue share or isolate the operating channel responsible for the estimated associations, so the explanation remains interpretive rather than tested. Nor does sign map mechanically onto business type: Walmart and Papa John's differ substantially in market positioning yet both show positive association, cautioning against attributing a coefficient's sign to digital centrality alone."));

children.push(H2("5.2 Consumer Confidence and the Interpretation of Moderation"));
children.push(P("For Papa John's, a higher Michigan CSI corresponds to a more positive DCS-return slope, consistent with a mechanism in which favourable experiences become more financially relevant when aggregate confidence supports spending (Carroll et al., 1994; Curtin, 2019), though this mechanism was not directly tested, since the pathway from app evaluation to consumer spending and firm cash flow was not observed, and the broader evidence linking aggregate confidence to returns is itself mixed (Gaspar & Jiaming, 2023). The reverse pattern found for McDonald's suggests that the economic relevance of customer evaluations may depend on the demand profile of the firm (e.g., value-oriented versus other dining formats) in ways that merit dedicated future study rather than a causal claim here. It is also worth distinguishing the sign of an interaction from the sign of the underlying slope: a positive interaction means a rising slope as CSI increases, but that slope can still be negative at low confidence, which is why the conditional marginal estimate (e.g., Walmart's +33.61 at high CSI) is reported alongside the interaction coefficient itself."));

children.push(H2("5.3 Stock Market Information Processing and Predictive Relevance"));
children.push(P("These firm-specific, sign-mixed results extend the dialogue between marketing and financial research on whether consumer-generated information relates to subsequent returns (Luo, 2007; Tirunillai & Tellis, 2012; Wu et al., 2025) without implying that investors ignored the signal or that market efficiency was violated: a historically detectable association is compatible with efficient, if gradual or firm-specific, information processing. The forecasting evidence (Section 4.5) places a clear boundary on this contribution: the empirical value identified here lies in conditional, firm-specific association and heterogeneity, not in a deployable trading signal derived from app reviews alone."));

children.push(H2("5.4 Theoretical and Practical Implications"));
children.push(P("Theoretically, the study distinguishes three levels of information, firm-specific review tone (DCS), national consumer confidence (CSI), and realised stock return, and shows empirically that both the DCS-return link and the relevance of the national confidence environment vary across companies, giving a concrete basis for incorporating firm-specific and temporal conditions into models connecting customer experience, user-generated content, and financial performance (Ittner & Larcker, 2003; Homburg et al., 2015). For managers, text-derived DCS is best read alongside operating indicators, customer-service metrics, and broader economic conditions, with attention to lag structure to separate transient reactions from persistent signals. For analysts and investors, the evidence supports treating DCS as a supplementary information source for specific, identified firms rather than as a standalone or universal predictor."));

// ================= 6. Limitations =================
children.push(H1("Limitations", "6"));
children.push(P("Several considerations qualify these results. The short panel (60 monthly observations per firm before lagging, approximately 55-58 in the most heavily controlled dynamic equations) limits degrees of freedom and statistical power, raising the risk of Type II errors; HAC and HC3 estimators address inference but not sample size itself. The large number of firm, return, lag, and specification comparisons raises the risk of false discoveries, addressed here through FDR correction and a clear separation between globally adjusted cumulative tests and more exploratory lag-level and conditional-marginal results; selecting noteworthy firms after viewing results can also increase post-selection uncertainty even where individual adjusted p-values are small. The design establishes temporal precedence through constructed lags but does not identify causal effects: omitted operating information, shifts in investor expectations, and concurrent firm news could affect both reviews and returns, and a full real-time audit of review timestamps and macroeconomic-data vintages remains to be completed. Publicly posted Google Play reviews are voluntarily supplied and may over-represent intense experiences, and may capture only part of a diversified firm's activity; RoBERTa classifications also carry residual uncertainty from domain adaptation, sarcasm, and language variation that a documented validation sample would further quantify. Finally, the out-of-sample comparison used a short common evaluation window and descriptive average errors, and cannot rule out forecasting value under other designs, frequencies, or model-selection procedures."));

// ================= 7. Conclusion =================
children.push(H1("Conclusion", "7"));
children.push(P("Across 23 US consumer-facing firms, digital consumer sentiment extracted from mobile app review text is significantly associated with subsequent monthly stock returns for specific firms rather than for the sample as a whole. The clearest evidence for H1 is Walmart, where the association is concentrated at longer lags, consistent with delayed rather than immediate price incorporation; the clearest evidence for H2 is Papa John's, where aggregate consumer confidence positively moderates the DCS-return slope. Formal coefficient-equality tests confirm that these associations are not uniform across firms (H3), and a small number of firms show the opposite sign on one or both relationships, underscoring that the financial relevance of digital consumer sentiment is firm- and context-conditional rather than a general market-wide effect. At the same time, adding sentiment and macroeconomic terms did not improve average out-of-sample forecasting accuracy relative to simpler models. The study's contribution is therefore in identifying where and when consumer-generated information carries financial relevance, informing the interpretation of digital reviews alongside established financial and business indicators, rather than in establishing a causal mechanism or a tradeable signal."));

// ================= 8. Future Research =================
children.push(H1("Future Research", "8"));
children.push(P("Future work could test the proposed mechanism directly by linking firm-level sentiment changes to app usage, transaction volumes, repeat purchases, and revenue, and by measuring the relative importance of digital and physical channels to assess whether app centrality explains the observed heterogeneity, building on recent evidence that app-level information is priced only partially and unevenly by investors (Chen et al., 2024). Longer observation windows and higher-frequency data would help separate short-lived reactions from persistent associations and improve forecasting evaluation across more independent market conditions; accurately timestamped reviews and point-in-time macroeconomic vintages would strengthen real-time forecastability claims. Additional text-based indicators, issue-specific sentiment, review dispersion, and volume changes, could be evaluated alongside the RoBERTa DCS measure using pre-specified testing families and external validation samples."));

module.exports = children;
