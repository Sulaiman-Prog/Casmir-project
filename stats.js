// Statistical analysis for the split test — two-proportion z-test on conversion rate.
// This is the decision-support core of the "Analysis & Output Layer".

// Standard normal CDF via Abramowitz & Stegun 7.1.26 approximation.
function normalCdf(z) {
  const t = 1 / (1 + 0.2316419 * Math.abs(z));
  const d = 0.3989423 * Math.exp(-z * z / 2);
  let p = d * t * (0.3193815 + t * (-0.3565638 + t * (1.781478 + t * (-1.821256 + t * 1.330274))));
  return z > 0 ? 1 - p : p;
}

/**
 * Compare two variants on a binary outcome (converted vs not).
 * @param {{visitors:number, conversions:number}} a control (Version A)
 * @param {{visitors:number, conversions:number}} b variant (Version B)
 */
export function compareConversion(a, b) {
  const nA = a.visitors, nB = b.visitors;
  const cA = a.conversions, cB = b.conversions;
  const pA = nA ? cA / nA : 0;
  const pB = nB ? cB / nB : 0;

  if (nA < 1 || nB < 1) {
    return { pA, pB, uplift: 0, z: 0, pValue: 1, significant: false, confidence: 0, winner: null, enoughData: false };
  }

  const pooled = (cA + cB) / (nA + nB);
  const se = Math.sqrt(pooled * (1 - pooled) * (1 / nA + 1 / nB));
  const z = se > 0 ? (pB - pA) / se : 0;
  const pValue = 2 * (1 - normalCdf(Math.abs(z)));         // two-tailed
  const significant = pValue < 0.05;                        // 95% confidence threshold
  const uplift = pA > 0 ? (pB - pA) / pA : 0;
  const winner = significant ? (pB > pA ? 'B' : 'A') : null;

  return {
    pA, pB,
    uplift,
    z,
    pValue,
    significant,
    confidence: (1 - pValue) * 100,
    winner,
    enoughData: nA >= 30 && nB >= 30,
  };
}
