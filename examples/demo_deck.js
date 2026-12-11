#!/usr/bin/env node
const path = require("path");
const kit = require(path.resolve(__dirname, "../scripts/js/deck_kit.js"));

async function main() {
  const outPath = process.argv[2] || "/tmp/demo_deck.pptx";

  // Uses the skill default palette & Color Cycle: Swiss Graphite (#FF4400 highlight).
  const deck = kit.createDeck({
    title: "Cloud Platform Reliability Brief",
    author: "Platform Engineering",
    company: "Northstar Systems",
    footer: "Platform Reliability Brief",
  });

  // Slide 1: Dark cover
  deck.addCoverSlide({
    kicker: "EXECUTIVE BRIEF",
    title: "Reliability Priorities for Multi-Region Platform Growth",
    subtitle: "Three architecture decisions required ahead of peak Q3 traffic ramps.",
    meta: "Engineering Leadership | Dec 2026",
    notes: "Lead with the three architecture decisions required this quarter before opening the evidence slides.",
  });

  // Slide 2: Open KPI strip + 2x2 hairline matrix
  const s2 = deck.addContentSlide({
    kicker: "EXECUTIVE SUMMARY",
    title: "Three platform investments protect 99.99% uptime across $4.8B in volume",
    section: "01 Summary",
    source: "Source: Synthetic platform telemetry and quarterly capacity model",
    notes: "Walk across the four headline metrics before detailing the two growth drivers and two constraints.",
  });
  deck.addKpiStrip(
    s2,
    [
      { value: "$4.8B", label: "Annualized GMV", sub: "Core checkout + API", accent: true },
      { value: "+42%", label: "Peak RPS growth", sub: "2025 to 2026" },
      { value: "6 mo", label: "Migration window", sub: "Apr-Sep 2026" },
      { value: "3", label: "Immediate gates", sub: "Failover, quotas, DR" },
    ],
    { y: 1.55, h: 1.45 }
  );
  deck.addHairlineMatrix(
    s2,
    [
      {
        tag: "01 / DEMAND SIGNAL",
        title: "Active-active routing replaces cold standby",
        body: "Regional latency mandates shift infrastructure spend toward automated cross-region failover.",
        accent: true,
      },
      {
        tag: "02 / MARGIN LEVER",
        title: "Unified service meshes reward Tier\u20111 scale",
        body: "Standardized observability pipelines cut incident triage duration by 9 to 14 minutes.",
      },
      {
        tag: "03 / BOTTLENECK",
        title: "Dedicated cluster capacity lead times stretch",
        body: "Capacity reservations close in Q1; late requests risk throttling during peak launch weeks.",
      },
      {
        tag: "04 / DECISION GATE",
        title: "Pre-fund regional chaos load labs in Q1",
        body: "Modest $1.2M spend unlocks automated failover validation across three core regions.",
      },
    ],
    { y: 3.25, h: 3.45 }
  );

  // Slide 3: Native bar chart + executive styled table
  const s3 = deck.addContentSlide({
    kicker: "CAPACITY TRAJECTORY",
    title: "Edge compute and streaming workloads outpace legacy batch traffic",
    section: "01 Summary",
    source: "Source: Synthetic demonstration benchmark dataset",
    notes: "Compare the 2025 baseline against 2026 demand index across four core workload domains.",
  });
  deck.addCleanChart(
    s3,
    "bar",
    [
      { name: "2025", labels: ["Edge API", "Core Ledger", "Streaming", "Analytics"], values: [38, 44, 29, 31] },
      { name: "2026", labels: ["Edge API", "Core Ledger", "Streaming", "Analytics"], values: [58, 52, 51, 39] },
    ],
    {
      x: 0.55,
      y: 1.62,
      w: 6.2,
      h: 4.95,
      title: "Workload Demand Index (kRPS units)",
      showLegend: true,
      showValue: true,
      focusSeries: "last",
    }
  );
  deck.addStyledTable(
    s3,
    ["Workload", "YoY", "Priority", "Primary Hub"],
    [
      ["Edge API", "+53%", "Tier 1", "US-East"],
      ["Streaming", "+76%", "Tier 1", "EU-West"],
      ["Core Ledger", "+18%", "Core", "US-West"],
      ["Analytics", "+26%", "Selective", "AP-South"],
    ],
    {
      x: 7.05,
      y: 1.85,
      w: 5.73,
      colW: [1.85, 0.9, 1.25, 1.73],
      colAlign: ["left", "right", "center", "left"],
      boldFirstCol: true,
    }
  );

  // Slide 4: Dark section divider
  deck.addSectionSlide({
    number: "02",
    title: "Execution Signals & Schedule",
    subtitle: "Translating traffic forecasts into Q1-Q4 rollout milestones.",
    section: "02 Execution",
    notes: "Transition from demand sizing into concrete engineering signals and rollout gates.",
  });

  // Slide 5: Signal rows + milestone timeline + crisp rendered icon badge
  const s5 = deck.addContentSlide({
    kicker: "OPERATIONAL SIGNALS",
    title: "Early failover drills lock in readiness before the Q3 traffic wave",
    section: "02 Execution",
    source: "Source: Platform engineering rollout schedule",
    notes: "Highlight the two top operational signals and how they map onto the four quarterly gates.",
  });
  const shieldIcon = await kit.renderIconByName("md", "MdShield", deck.theme.colors.lt1, 256);
  deck.addIconBadge(s5, shieldIcon, {
    x: 12.15,
    y: 0.52,
    size: 0.54,
    fill: deck.C.accent2,
    altText: "Resilience shield icon",
  });
  deck.addSignalRows(
    s5,
    [
      {
        badge: "HIGH IMPACT",
        title: "Enterprise SLA audits accelerate to Q2",
        detail: "Verified multi\u2011region failover logs are mandatory for top enterprise tier renewals.",
        accent: true,
      },
      {
        badge: "CAPACITY RISK",
        title: "GPU and high-memory instance quotas tighten",
        detail: "Reserving 18 months of committed compute protects margin and guarantees Q4 scale.",
      },
    ],
    { x: 0.55, y: 1.65, w: 12.23, rowH: 1.2 }
  );
  deck.addTimeline(
    s5,
    [
      { date: "Q1 2026", title: "Architecture", body: "Approve failover RFCs" },
      { date: "Q2 2026", title: "Shadow Load", body: "Run cross-region drills", highlight: true },
      { date: "Q3 2026", title: "Cutover", body: "Enable active-active DNS" },
      { date: "Q4 2026", title: "Peak Scale", body: "Validate 2x holiday burst" },
    ],
    { x: 0.55, y: 4.55, w: 12.23, h: 2.0 }
  );

  // Slide 6: Open action rows with dedicated right-hand timing column
  const s6 = deck.addContentSlide({
    kicker: "PRIORITY ACTIONS",
    title: "Four Q1 actions secure platform readiness ahead of peak launch",
    section: "02 Execution",
    source: "Source: Engineering leadership action register",
    notes: "Close with clear owners and firm calendar gates for each leadership decision.",
  });
  deck.addActionRows(
    s6,
    [
      {
        index: "01",
        headline: "Approve $1.2M chaos load lab budget",
        detail: "Expand automated failover test benches across US-East and EU-West hubs.",
        window: "By Feb 15",
        windowColor: deck.C.accent1,
      },
      {
        index: "02",
        headline: "Lock committed cluster capacity reservations",
        detail: "Secure 18-month compute buffer before Q2 enterprise onboarding saturates zones.",
        window: "By Mar 01",
        windowColor: deck.C.accent2,
      },
      {
        index: "03",
        headline: "Finalize regional database replication cutover",
        detail: "Complete zero-downtime ledger sync across two primary serving hubs.",
        window: "By Mar 20",
        windowColor: deck.C.accent3,
      },
      {
        index: "04",
        headline: "Publish public status & SLA telemetry spec",
        detail: "Accelerate enterprise security reviews by sharing live uptime dashboards.",
        window: "By Apr 10",
        windowColor: deck.C.accent2,
      },
    ],
    { x: 0.55, y: 1.65, w: 12.23, h: 4.95, windowLabel: "TARGET GATE" }
  );

  await deck.save(outPath);
  console.log("WROTE", outPath);
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
