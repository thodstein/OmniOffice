import * as ss from 'simple-statistics';
import Fuse from 'fuse.js';

export interface DescriptiveStatsReport {
  count: number;
  sum: number;
  mean: number;
  median: number;
  min: number;
  max: number;
  range: number;
  variance: number;
  stdDev: number;
  q1: number;
  q3: number;
  iqr: number;
  skewness: number | null;
  outliers: Array<{ index: number; value: number; zScore: number }>;
}

export interface LinearRegressionReport {
  slope: number;
  intercept: number;
  rSquared: number;
  correlation: number;
  equationText: string;
  predictNext: number;
}

function round4(n: number): number {
  return Math.round(n * 10000) / 10000;
}

/**
 * MS Excel Analysis ToolPak Descriptive Statistics powered by open-source `simple-statistics`.
 */
export function computeDescriptiveStats(rawValues: number[]): DescriptiveStatsReport {
  const values = rawValues.filter((v) => Number.isFinite(v));
  if (values.length === 0) {
    return {
      count: 0,
      sum: 0,
      mean: 0,
      median: 0,
      min: 0,
      max: 0,
      range: 0,
      variance: 0,
      stdDev: 0,
      q1: 0,
      q3: 0,
      iqr: 0,
      skewness: null,
      outliers: [],
    };
  }

  const sorted = [...values].sort((a, b) => a - b);
  const sum = ss.sum(values);
  const mean = ss.mean(values);
  const median = ss.medianSorted(sorted);
  const min = sorted[0];
  const max = sorted[sorted.length - 1];
  const variance = values.length > 1 ? ss.sampleVariance(values) : 0;
  const stdDev = Math.sqrt(variance);
  const q1 = ss.quantileSorted(sorted, 0.25);
  const q3 = ss.quantileSorted(sorted, 0.75);
  const iqr = q3 - q1;
  const skewness = values.length >= 3 && stdDev > 0 ? round4(ss.sampleSkewness(values)) : null;

  const outliers: Array<{ index: number; value: number; zScore: number }> = [];
  if (stdDev > 0) {
    values.forEach((v, idx) => {
      const z = (v - mean) / stdDev;
      if (Math.abs(z) >= 1.5) {
        outliers.push({ index: idx, value: v, zScore: round4(z) });
      }
    });
  }

  return {
    count: values.length,
    sum: round4(sum),
    mean: round4(mean),
    median: round4(median),
    min: round4(min),
    max: round4(max),
    range: round4(max - min),
    variance: round4(variance),
    stdDev: round4(stdDev),
    q1: round4(q1),
    q3: round4(q3),
    iqr: round4(iqr),
    skewness,
    outliers,
  };
}

/**
 * MS Excel Analysis ToolPak Linear Regression & Correlation powered by `simple-statistics`.
 */
export function computeLinearRegressionReport(
  xValues: number[],
  yValues: number[]
): LinearRegressionReport | null {
  const len = Math.min(xValues.length, yValues.length);
  const pairs: Array<[number, number]> = [];
  const xs: number[] = [];
  const ys: number[] = [];

  for (let i = 0; i < len; i += 1) {
    if (Number.isFinite(xValues[i]) && Number.isFinite(yValues[i])) {
      pairs.push([xValues[i], yValues[i]]);
      xs.push(xValues[i]);
      ys.push(yValues[i]);
    }
  }
  if (pairs.length < 2) return null;

  const reg = ss.linearRegression(pairs);
  const line = ss.linearRegressionLine(reg);
  const r2 = ss.rSquared(pairs, line);
  const corr =
    ss.standardDeviation(xs) > 0 && ss.standardDeviation(ys) > 0
      ? ss.sampleCorrelation(xs, ys)
      : 0;

  const slope = round4(reg.m);
  const intercept = round4(reg.b);
  const nextX = xs[xs.length - 1] + (xs.length >= 2 ? xs[xs.length - 1] - xs[xs.length - 2] : 1);
  const sign = intercept >= 0 ? '+' : '-';

  return {
    slope,
    intercept,
    rSquared: round4(Number.isFinite(r2) ? r2 : 0),
    correlation: round4(Number.isFinite(corr) ? corr : 0),
    equationText: `y = ${slope}·x ${sign} ${Math.abs(intercept)}`,
    predictNext: round4(line(nextX)),
  };
}

/**
 * Typo-tolerant Fuzzy Search powered by open-source `fuse.js`.
 */
export function fuzzySearchItems<T>(
  items: T[],
  query: string,
  keys: string[],
  threshold = 0.38
): T[] {
  const clean = query.trim();
  if (!clean) return items;
  const fuse = new Fuse(items, {
    keys,
    threshold,
    ignoreLocation: true,
    minMatchCharLength: 2,
  });
  return fuse.search(clean).map((r) => r.item);
}
