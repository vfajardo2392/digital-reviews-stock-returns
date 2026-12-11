const { Paragraph, TextRun, AlignmentType } = require('docx');
const FONT = "Times New Roman";

const refs = [
"Aiken, L. S., & West, S. G. (1991). Multiple regression: Testing and interpreting interactions. Sage Publications.",
"Archak, N., Ghose, A., & Ipeirotis, P. G. (2011). Deriving the pricing power of product features by mining consumer reviews. Management Science, 57(8), 1485-1509. https://doi.org/10.1287/mnsc.1110.1370",
"Babic Rosario, A., de Valck, K., & Sotgiu, F. (2020). Conceptualizing the electronic word-of-mouth process: What we know and need to know about eWOM creation, exposure, and evaluation. Journal of the Academy of Marketing Science, 48(3), 422-448. https://doi.org/10.1007/s11747-019-00706-1",
"Babic Rosario, A., Sotgiu, F., de Valck, K., & Bijmolt, T. H. A. (2016). The effect of electronic word of mouth on sales: A meta-analytic review of platform, product, and metric factors. Journal of Marketing Research, 53(3), 297-318. https://doi.org/10.1509/jmr.14.0380",
"Baker, M., & Wurgler, J. (2006). Investor sentiment and the cross-section of stock returns. The Journal of Finance, 61(4), 1645-1680. https://doi.org/10.1111/j.1540-6261.2006.00885.x",
"Baker, M., & Wurgler, J. (2007). Investor sentiment in the stock market. Journal of Economic Perspectives, 21(2), 129-151. https://doi.org/10.1257/jep.21.2.129",
"Barberis, N., & Thaler, R. (2003). A survey of behavioral finance. In G. M. Constantinides, M. Harris, & R. M. Stulz (Eds.), Handbook of the Economics of Finance (Vol. 1, pp. 1053-1128). Elsevier. https://doi.org/10.1016/S1574-0102(03)01027-6",
"Barberis, N., Shleifer, A., & Vishny, R. (1998). A model of investor sentiment. Journal of Financial Economics, 49(3), 307-343. https://doi.org/10.1016/S0304-405X(98)00027-0",
"Benjamini, Y., & Hochberg, Y. (1995). Controlling the false discovery rate: A practical and powerful approach to multiple testing. Journal of the Royal Statistical Society: Series B, 57(1), 289-300. https://doi.org/10.1111/j.2517-6161.1995.tb02031.x",
"Campbell, J. Y., Lo, A. W., & MacKinlay, A. C. (1997). The econometrics of financial markets. Princeton University Press. https://doi.org/10.1515/9781400830213",
"Carroll, C. D., Fuhrer, J. C., & Wilcox, D. W. (1994). Does consumer sentiment forecast household spending? If so, why? American Economic Review, 84(5), 1397-1408. https://www.jstor.org/stable/2117779",
"Chen, S., Liu, Y., & Wu, X. (2024). Performance indicators of the digital age: Mobile apps, firm disclosure, and stock returns [Working paper]. American Finance Association 2025 Annual Meeting Program. https://afajof.org/management/viewp.php?n=114548",
"Chen, Y., & Xie, J. (2008). Online consumer review: Word-of-mouth as a new element of marketing communication mix. Management Science, 54(3), 477-491. https://doi.org/10.1287/mnsc.1070.0810",
"Chevalier, J. A., & Mayzlin, D. (2006). The effect of word of mouth on sales: Online book reviews. Journal of Marketing Research, 43(3), 345-354. https://doi.org/10.1509/jmkr.43.3.345",
"Curtin, R. (2007). Consumer sentiment surveys. Journal of Business Cycle Measurement and Analysis, 2007(1), 7-42. https://doi.org/10.1787/jbcma-v2007-art2-en",
"Curtin, R. (2019). Consumer expectations: A new paradigm. Business Economics, 54(4), 199-210. https://doi.org/10.1057/s11369-019-00148-1",
"Devlin, J., Chang, M., Lee, K., & Toutanova, K. (2018). BERT: Pre-training of deep bidirectional transformers for language understanding. arXiv. https://doi.org/10.48550/arxiv.1810.04805",
"Fader, P. S., & Winer, R. S. (2012). Introduction to the special issue on the emergence and impact of user-generated content. Marketing Science, 31(3), 369-371. https://doi.org/10.1287/mksc.1120.0715",
"Fama, E. F. (1970). Efficient capital markets: A review of theory and empirical work. The Journal of Finance, 25(2), 383-417. https://doi.org/10.2307/2325486",
"Fernandes, P. R. F. (2024). Using consumer online reviews to predict stock price returns in the ridesharing industry [Master's thesis, NOVA Information Management School, Universidade Nova de Lisboa]. https://run.unl.pt/handle/10362/179320",
"Gaspar, R. M., & Jiaming, X. (2023). Consumer confidence and stock markets' returns (REM Working Paper No. 0292/2023). ISEG - Lisbon School of Economics and Management, Universidade de Lisboa. https://ideas.repec.org/p/ise/remwps/wp02922023.html",
"Han, S., & Anderson, C. K. (2020). Customer motivation and response bias in online reviews. Cornell Hospitality Quarterly, 61(2), 142-153. https://doi.org/10.1177/1938965520902012",
"Hennig-Thurau, T., Gwinner, K. P., Walsh, G., & Gremler, D. D. (2004). Electronic word-of-mouth via consumer-opinion platforms: What motivates consumers to articulate themselves on the Internet? Journal of Interactive Marketing, 18(1), 38-52. https://doi.org/10.1002/dir.10073",
"Heskett, J. L., Jones, T. O., Loveman, G. W., Sasser, W. E., & Schlesinger, L. A. (1994). Putting the service-profit chain to work. Harvard Business Review, 72(2), 164-174.",
"Ho-Dac, N. N., Carson, S. J., & Moore, W. L. (2013). The effects of positive and negative online customer reviews: Do brand strength and category maturity matter? Journal of Marketing, 77(6), 37-53. https://doi.org/10.1509/jm.11.0011",
"Homburg, C., Ehm, L., & Artz, M. (2015). Measuring and managing consumer sentiment in an online community environment. Journal of Marketing Research, 52(5), 629-641. https://doi.org/10.1509/jmr.11.0448",
"Humphreys, A., & Wang, R. J.-H. (2018). Automated text analysis for consumer research. Journal of Consumer Research, 44(6), 1274-1306. https://doi.org/10.1093/jcr/ucx104",
"Ittner, C. D., & Larcker, D. F. (2003). Coming up short on nonfinancial performance measurement. Harvard Business Review, 81(11), 88-95.",
"Koop, G., & Korobilis, D. (2009). Bayesian multivariate time series methods for empirical macroeconomics. Foundations and Trends in Econometrics, 3(4), 267-358. https://doi.org/10.2139/ssrn.1514412",
"Lee, T. Y., & Bradlow, E. T. (2011). Automated marketing research using online customer reviews. Journal of Marketing Research, 48(5), 881-894. https://doi.org/10.1509/jmkr.48.5.881",
"Lee, Y., & Koshoev, A. (2023). Sentiment analysis of financial news using RoBERTa and FinBERT. Journal of Risk and Financial Management, 16(12), 499. https://doi.org/10.3390/jrfm16120499",
"Lemmon, M., & Portniaguina, E. (2006). Consumer confidence and asset prices: Some empirical evidence. The Review of Financial Studies, 19(4), 1499-1529. https://doi.org/10.1093/rfs/hhj038",
"Lengkeek, M., van der Knaap, F., & Frasincar, F. (2023). Leveraging hierarchical language models for aspect-based sentiment analysis on financial data. Information Processing & Management, 60(5), 103435. https://doi.org/10.1016/j.ipm.2023.103435",
"Litterman, R. B. (1986). Forecasting with Bayesian vector autoregressions: Five years of experience. Journal of Business and Economic Statistics, 4(1), 25-38. https://doi.org/10.1080/07350015.1986.10509491",
"Liu, H., Jayawardhena, C., Shukla, P., Osburg, V.-S., & Yoganathan, V. (2024). Electronic word of mouth 2.0 (eWOM 2.0): The evolution of eWOM research in the new age. Journal of Business Research, 176, 114587. https://doi.org/10.1016/j.jbusres.2024.114587",
"Liu, Y., Ott, M., Goyal, N., Du, J., Joshi, M., Chen, D., Levy, O., Lewis, M., Zettlemoyer, L., & Stoyanov, V. (2019). RoBERTa: A robustly optimized BERT pretraining approach. arXiv. https://doi.org/10.48550/arXiv.1907.11692",
"Luo, X. (2007). Consumer negative voice and firm-idiosyncratic stock returns. Journal of Marketing, 71(3), 75-88. https://doi.org/10.1509/jmkg.71.3.75",
"Lutkepohl, H. (2005). New introduction to multiple time series analysis. Springer. https://doi.org/10.1007/978-3-540-27752-1",
"MacKinnon, J. G., & White, H. (1985). Some heteroskedasticity-consistent covariance matrix estimators with improved finite sample properties. Journal of Econometrics, 29(3), 305-325. https://doi.org/10.1016/0304-4076(85)90158-7",
"Malthouse, E. C., Calder, B. J., Kim, S. J., & Vandenbosch, M. (2016). Evidence that user-generated content that produces engagement increases purchase behaviours. Journal of Marketing Management, 32(5-6), 427-444. https://doi.org/10.1080/0267257X.2016.1148066",
"Mittal, V., Anderson, E. W., Sayrak, A., & Tadikamalla, P. (2005). Dual emphasis and the long-term financial impact of customer satisfaction. Marketing Science, 24(4), 544-555. https://doi.org/10.1287/mksc.1050.0142",
"Naumzik, C., Feuerriegel, S., & Weinmann, M. (2022). I will survive: Predicting business failures from customer ratings. Marketing Science, 41(1), 188-207. https://doi.org/10.1287/mksc.2021.1317",
"Netzer, O., Feldman, R., Goldenberg, J., & Fresko, M. (2012). Mine your own business: Market-structure surveillance through text mining. Marketing Science, 31(3), 521-543. https://doi.org/10.1287/mksc.1120.0713",
"Newey, W. K., & West, K. D. (1987). A simple, positive semi-definite, heteroskedasticity and autocorrelation consistent covariance matrix. Econometrica, 55(3), 703-708. https://doi.org/10.2307/1913610",
"Santi, C. (2023). Investor sentiment and stock market predictability. International Review of Economics & Finance, 83, 619-642. https://doi.org/10.1016/j.iref.2022.09.008",
"Tirunillai, S., & Tellis, G. J. (2012). Does chatter really matter? Dynamics of user-generated content and stock performance. Marketing Science, 31(2), 198-215. https://doi.org/10.1287/mksc.1110.0682",
"Verhoef, P. C., Kannan, P., & Inman, J. J. (2015). From multi-channel retailing to omni-channel retailing. Journal of Retailing, 91(2), 174-181. https://doi.org/10.1016/j.jretai.2015.02.005",
"Wooldridge, J. M. (2010). Econometric analysis of cross section and panel data (2nd ed.). The MIT Press.",
"Wu, D., Zhou, Z., & Su, Z. (2025). Consumer negative opinions on stock returns: Evidence from e-commerce reviews in China. Financial Innovation, 11, Article 28. https://doi.org/10.1186/s40854-024-00746-9",
];

function buildReferences() {
  const out = [];
  out.push(new Paragraph({
    spacing: { before: 360, after: 180 },
    children: [new TextRun({ text: "References", font: FONT, size: 26, bold: true })],
  }));
  refs.sort((a, b) => a.localeCompare(b));
  refs.forEach(r => {
    out.push(new Paragraph({
      alignment: AlignmentType.JUSTIFIED,
      spacing: { after: 160, line: 276, lineRule: "auto" },
      indent: { left: 360, hanging: 360 },
      children: [new TextRun({ text: r, font: FONT, size: 20 })],
    }));
  });
  return out;
}

module.exports = { buildReferences };
