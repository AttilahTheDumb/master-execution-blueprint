# Financial Model Contract

## Principle

Forecast from operational drivers and constraints, not from the revenue number
the author wants to see. Historical or benchmark data informs assumptions; it
does not replace the venture's own acquisition, capacity and cash logic.

Use a separate `.xlsx` when projections span multiple periods, scenarios,
headcount cohorts, inventory or working capital. The Word document should show
the decisive tables and explain the drivers; the workbook remains the auditable
calculation source.

## Required Model Frame

State:

- model version and as-of date;
- currency and whether figures include or exclude sales tax / VAT;
- monthly or annual period convention;
- base, downside and upside scenario definitions;
- opening cash and committed capital;
- revenue-recognition convention;
- whether payroll is salary, cash pay or fully loaded employer cost; and
- sources or rationale for every material input.

## Business-Model Drivers

### SaaS or subscription

Model at minimum:

- opening customers or accounts;
- new customers by channel or sales capacity;
- price by plan and billing interval;
- churn / retention and expansion assumptions;
- implementation or service revenue where applicable;
- payment fees, infrastructure and customer-support cost;
- sales-cycle and collection lag; and
- acquisition spend and sales headcount.

Core checks:

```text
Ending customers = opening customers + new customers - churned customers
MRR = active customers by plan × monthly equivalent price
ARR = recurring MRR × 12
Gross profit = recognised revenue - direct cost to serve
```

Do not use LTV:CAC as a precision metric with weak retention data. Show the
retention and margin assumptions that create it.

### Services or agency

Model at minimum:

- delivery headcount and start dates;
- available hours, target utilisation and realised billable rate;
- subcontractor capacity and cost;
- project mix, sales pipeline, close rate and start lag;
- non-billable founder and management time; and
- collection timing.

Core check:

```text
Service revenue = billable people × available hours × utilisation × rate
```

Revenue cannot exceed delivery capacity without an explicit subcontracting or
hiring plan.

### Commerce or physical product

Model at minimum:

- units by product / channel;
- list price, discounts, returns and net average selling price;
- unit COGS, inbound freight, duties and packaging;
- payment, fulfilment and marketplace fees;
- paid acquisition and contribution margin by channel;
- minimum order quantities, lead times and inventory purchases; and
- cash conversion timing.

Core checks:

```text
Net revenue = shipped units × net average selling price
Contribution = net revenue - product, fulfilment, payment and variable marketing costs
Ending inventory = opening inventory + receipts - units shipped - write-offs
```

Do not equate gross margin with cash generation when inventory must be funded
before sale.

### Marketplace

Model both sides separately:

- active supply and demand;
- match / booking rate;
- transaction value and frequency;
- gross merchandise value (GMV);
- take rate and refunds;
- incentive, payment, trust-and-safety and support costs; and
- time needed to resolve geographic or category liquidity.

Core check:

```text
GMV = completed transactions × average transaction value
Net revenue = GMV × effective take rate - refunds and credits
```

Never report GMV as company revenue.

## Payroll and Founder Compensation

For every person or role show start date, cash salary, employer on-costs,
benefits, bonus / commission and contractor spend. Reconcile the headcount plan
to payroll by period.

Founder compensation requires separate lines for:

1. economic compensation expense, if recognised;
2. cash salary or draw actually paid;
3. deferred / accrued amount, if any;
4. repayment or conversion trigger; and
5. approval authority.

The treatment depends on legal form, contracts, tax and jurisdiction. Label the
planning convention and require professional review; do not present a generic
deferred-salary policy as legal or accounting advice.

## Cash and Runway

Show a monthly cash roll-forward where cash is a constraint:

```text
Closing cash = opening cash + cash receipts + financing inflows
               - operating cash outflows - capital expenditure
               - debt service - tax payments
```

Runway is based on cash outflow and the timing of receipts, not simply annual
P&L expense divided by twelve. If net burn varies, show the month cash reaches
the minimum buffer or zero.

Distinguish:

- revenue from cash collected;
- expense from cash paid;
- profit / loss from operating cash flow; and
- committed funding from hoped-for funding.

## Scenarios and Sensitivity

Use scenarios that alter causal drivers:

- **Downside:** slower demand, weaker conversion or retention, lower price,
  delayed hiring or launch, and higher cost where plausible.
- **Base:** the most defensible current operating case.
- **Upside:** achievable improvement with named capacity, channel or capital;
  never unexplained exponential growth.

Show the two or three assumptions with the largest effect on closing cash,
break-even or funding need. A sensitivity table is stronger than false point
precision.

## Arithmetic and Logic Checks

- Revenue equals price × volume, reconciled by period.
- Headcount equals the role plan; payroll equals loaded cost by start date.
- Gross profit equals revenue less the defined direct costs.
- Scenario outputs change only because named inputs change.
- Opening cash plus all cash movements equals closing cash.
- Funding need includes a stated minimum cash buffer.
- Break-even is defined (EBITDA, operating cash or contribution) and calculated
  consistently.
- Executive-summary numbers match the workbook and body tables.
- Percentages identify their denominator; ARR, revenue, GMV and cash receipts
  are never conflated.

## Decision Triggers

Choose thresholds from the model's actual constraints. Typical categories are:

- demand or conversion below the level needed to fill capacity;
- contribution margin below the level that makes acquisition rational;
- closing cash approaching the minimum operating buffer;
- hiring or inventory commitment before evidence is sufficient; and
- funding not secured by the last responsible date.

A trigger is complete only when it names the metric source, evaluation window,
pass condition, fail action, owner and decision deadline.
