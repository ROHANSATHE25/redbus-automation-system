# APPROVED RATE & SEAT DEFINITIONS (`CALCULATION_VERSION = 2.2.0`)

- **Actual Rate (Task 1 Col M / Task 2 RATE):** Exact final consumer-facing fare displayed on the main RedBus listing card (post-discount when active, normal listing fare otherwise). Never uses crossed-out original fare, seat-layout fares, or fabricated zeros.
- **Average Rate (Task 1 Col J):** Statistical MODE of approved eligible current seat fares across distinct eligible `AVAILABLE` physical passenger seats (requires 100% eligible fare coverage; deterministic lowest tie-break).
- **Basic Rate (Task 1 Col K):** Maximum approved eligible original/base seat fare across the complete applicable seat layout (requires 100% eligible base-fare coverage; deduplicates GST aliases; never substitutes discounted fare).
- **Booked Seats (Task 1 Col G / Task 2 BOOKED):** Exact count of unique passenger seats classified as `BOOKED` (excludes non-passenger placeholders, duplicate seat records, and blocked/reserved seats; never treats incomplete layouts or `UNKNOWN` status as 0).
- **Total Seats (Task 1 Col H):** Exact verified eligible passenger-seat capacity (validates both lower-than-expected and higher-than-expected counts).
- **Exact Excel Formulas:** Col `I` (`=G{r}/H{r}*100`), Col `L` (`=(K{r}-J{r})/K{r}*100`), Col `N` (`=(K{r}-M{r})/K{r}*100`), Col `S` (`=MOD(R{r}-P{r},1*24)`).
