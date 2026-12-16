# Dataset source and provenance

- **Original publisher:** UCI Machine Learning Repository.
- **Dataset:** [Online Retail (ID 352)](https://archive.ics.uci.edu/dataset/352/online+retail).
- **DOI:** https://doi.org/10.24432/C5BW33.
- **Licence:** [Creative Commons Attribution 4.0 International (CC BY 4.0)](https://creativecommons.org/licenses/by/4.0/). Retain attribution and licence information.
- **Citation:** Chen, D. (2015). *Online Retail* [Dataset]. UCI Machine Learning Repository. https://doi.org/10.24432/C5BW33
- UCI describes 541,909 transaction line items dated 2010-12-01 through 2011-12-09 for a UK-based non-store online retailer.
- The automated build downloads the original UCI Excel workbook. The file `data/online_retail_sample_1000.csv` contains the first 1,000 data rows from that source plus a header; it is a convenience sample of source rows, not a random or representative sample.
- The analysis uses CustomerID only for aggregate counts. No attempt is made to identify customers.
- The source does not contain cost-of-goods-sold or expense fields. Profit and margin are therefore not calculated.
