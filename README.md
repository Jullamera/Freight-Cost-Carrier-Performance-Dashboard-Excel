## Dashboard Preview

[View the dashboard (PDF)](Transportation_Cost_Carrier_Excel.pdf)

# Freight Cost and Carrier Performance Analysis

An Excel project analyzing transportation costs, delivery performance, and carrier quote alternatives using simulated shipment data.

## Business question

How can a shipping team compare freight costs and delivery reliability, then evaluate a lower-cost carrier quote that meets a shipment's promised delivery date?

## Data

- 1,000 delivered shipments with departure dates in 2025.
- 3 warehouses, 10 destinations, 30 shipping lanes, and 4 fictional carriers.
- 120 carrier quotes covering the lane and carrier combinations.
- All charges are in USD. Cargo uses Standard LTL service.

The dataset, distances, rates, and carrier performance are simulated for learning. The results are not real company outcomes or realized savings.

## Workbook features

- **Dashboard:** headline metrics, monthly freight spending, carrier cost comparisons, a cost-versus-delivery scatter plot, a Warehouse slicer, and a ShipDate timeline.
- **CarrierAnalysis:** spending, shipment counts, pallet volume, on-time delivery, damage, average delay, and freight cost per pallet.
- **MonthlyAnalysis:** monthly spending, shipment volume, pallet volume, and weighted freight cost per pallet.
- **LanePerformance and LaneCounts:** a delivery-performance heatmap with shipment counts to show the sample size behind each rate.
- **CarrierScenario:** a selected ShipmentID drives a four-carrier quote comparison and identifies the lowest-cost option meeting the quoted delivery deadline.
- **Findings:** full-year observations and a named shipment scenario.

## Excel skills used

Excel Tables, XLOOKUP, GETPIVOTDATA, PivotTables, calculated fields, charts, slicers, timelines, conditional formatting, CONCAT, IF, MAX, ROUND, date calculations, and absolute references.

## Calculation methods

- **Total freight cost:** linehaul, fuel surcharge, and accessorial charges combined.
- **On-time delivery rate:** on-time or early shipments divided by delivered shipments.
- **Pallet damage rate:** damaged pallets divided by shipped pallets.
- **Freight cost per pallet:** total freight spending divided by total pallets. Carrier and monthly summaries use a ratio of totals.
- **Days late:** the positive difference between actual and promised delivery dates. Early and on-time shipments contribute zero days.
- **Quoted linehaul:** the larger of the pallet-based charge and the carrier's minimum charge.
- **Quoted fuel:** quoted linehaul multiplied by the fuel percentage, rounded to cents.
- **Quoted arrival:** departure date plus the quoted number of calendar transit days.
- **Eligible savings:** original freight cost minus the alternative quote when the quoted arrival meets the promised date. Other options display "Not eligible."

The quote comparison holds the selected shipment's accessorial charge constant across carriers.

## Verified saved results

| Measure | Full-year result |
|---|---:|
| Shipments | 1,000 |
| Pallets | 6,233 |
| Freight spend | $735,503.45 |
| Freight cost per pallet | $118.00 |
| On-time delivery rate | 88.50% |
| Pallet damage rate | 0.50% |

Carrier B's observed cost was $104.76 per pallet with 80.85% on-time delivery. Carrier C's observed cost was $133.73 per pallet with 95.02% on-time delivery. These aggregate results reflect the shipments and routes each carrier handled.

October and December had the highest freight spending and pallet volumes. Their cost per pallet remained relatively close to the full-year average.

### Example scenario: SHP00093

The shipment contains one pallet on lane WH01-C03 and has a $100 accessorial charge. Its original carrier is Carrier D, with a billed total of $269.97.

| Carrier | Quoted total | Quoted arrival | Meets Feb 17, 2025 deadline | Modeled savings |
|---|---:|---|---|---:|
| A | $275.24 | Feb 16, 2025 | Yes | -$5.27 |
| B | $255.63 | Feb 17, 2025 | Yes | $14.34 |
| C | $297.03 | Feb 16, 2025 | Yes | -$27.06 |
| D | $269.97 | Feb 17, 2025 | Yes | $0.00 |

Carrier B is the lowest-cost eligible quote in this example. The modeled saving is **$14.34**, subject to the model's assumptions.

## How to use the workbook

1. Open `Transportation_Cost_Carrier_Performance.xlsx` and go to Dashboard.
2. Clear the Warehouse and ShipDate filters to view the full-year metrics above.
3. Select a warehouse or date range to explore performance. Compare lane rates alongside their shipment counts.
4. Open CarrierScenario and change the selected ShipmentID. The shipment inputs and quote comparison should update together.
5. Review quote costs, arrival dates, deadline eligibility, and modeled savings before making a recommendation.

The scenario uses the selected shipment directly. Its input is separate from the Dashboard's warehouse and date filters.

## Assumptions and limitations

- Quoted transit days are calendar days. A quote meeting a deadline does not guarantee actual on-time delivery.
- The scenario evaluates one shipment at a time. It does not allocate volume against weekly carrier capacity.
- Rates cover the supplied 2025 Standard LTL dataset. Accessorial charges are held constant for the comparison.
- Small lane-and-carrier samples can produce very high or low observed delivery rates. LaneCounts provides the supporting volumes.
- One generated source charge has a one-cent rounding difference: SHP00306 records $39.42 in fuel, while rounding $207.50 multiplied by 19% to cents gives $39.43. Its modeled same-carrier quote can therefore differ from the billed amount by one cent. The billed source data is retained as supplied.

## Portfolio description

Built an Excel logistics dashboard for 1,000 simulated shipments using XLOOKUP, PivotTables, interactive filters, and conditional formatting. Created a carrier quote comparison that accounts for minimum charges, fuel, extra service fees, and delivery deadlines.
