#!/usr/bin/env node
'use strict';

const fs = require('node:fs');

function usage() {
  return 'Usage: node scripts/build.js <prices.csv> [--periods-per-year <number>] [--risk-free-rate <annual decimal>]';
}

function parseArgs(args) {
  if (args.length === 0) {
    throw new Error(usage());
  }

  const options = {
    file: null,
    periodsPerYear: 252,
    riskFreeRate: 0,
  };

  for (let i = 0; i < args.length; i += 1) {
    const arg = args[i];
    if (arg === '--periods-per-year' || arg === '--risk-free-rate') {
      const value = Number(args[i + 1]);
      if (args[i + 1] === undefined || !Number.isFinite(value)) {
        throw new Error(`Expected a numeric value after ${arg}.\n${usage()}`);
      }
      if (arg === '--periods-per-year') {
        options.periodsPerYear = value;
      } else {
        options.riskFreeRate = value;
      }
      i += 1;
    } else if (arg.startsWith('--')) {
      throw new Error(`Unknown option: ${arg}\n${usage()}`);
    } else if (options.file === null) {
      options.file = arg;
    } else {
      throw new Error(`Unexpected argument: ${arg}\n${usage()}`);
    }
  }

  if (options.file === null) {
    throw new Error(usage());
  }
  if (options.periodsPerYear <= 0) {
    throw new Error('--periods-per-year must be greater than zero.');
  }
  if (options.riskFreeRate <= -1) {
    throw new Error('--risk-free-rate must be greater than -1.');
  }
  return options;
}

function parseCsvLine(line, lineNumber) {
  const fields = [];
  let field = '';
  let quoted = false;

  for (let i = 0; i < line.length; i += 1) {
    const char = line[i];
    if (char === '"') {
      if (quoted && line[i + 1] === '"') {
        field += '"';
        i += 1;
      } else {
        quoted = !quoted;
      }
    } else if (char === ',' && !quoted) {
      fields.push(field.trim());
      field = '';
    } else {
      field += char;
    }
  }

  if (quoted) {
    throw new Error(`Unclosed quoted field on CSV line ${lineNumber}.`);
  }
  fields.push(field.trim());
  return fields;
}

function isValidDate(value) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(value)) {
    return false;
  }
  const date = new Date(`${value}T00:00:00.000Z`);
  return !Number.isNaN(date.getTime()) && date.toISOString().slice(0, 10) === value;
}

function readPrices(file) {
  const content = fs.readFileSync(file, 'utf8').replace(/^\uFEFF/, '');
  const lines = content.split(/\r?\n/).filter((line) => line.trim() !== '');
  if (lines.length < 2) {
    throw new Error('CSV must include a header and at least two price observations.');
  }

  const headers = parseCsvLine(lines[0], 1).map((header) => header.toLowerCase());
  const dateIndex = headers.indexOf('date');
  const priceIndex = headers.indexOf('price');
  if (dateIndex < 0 || priceIndex < 0 || dateIndex === priceIndex) {
    throw new Error('CSV must contain distinct "date" and "price" columns.');
  }

  const observations = [];
  for (let i = 1; i < lines.length; i += 1) {
    const lineNumber = i + 1;
    const fields = parseCsvLine(lines[i], lineNumber);
    if (fields.length !== headers.length) {
      throw new Error(`Expected ${headers.length} columns on CSV line ${lineNumber}.`);
    }
    const date = fields[dateIndex];
    const price = Number(fields[priceIndex]);
    if (!isValidDate(date)) {
      throw new Error(`Invalid date on CSV line ${lineNumber}; use YYYY-MM-DD.`);
    }
    if (!Number.isFinite(price) || price <= 0) {
      throw new Error(`Price on CSV line ${lineNumber} must be a positive number.`);
    }
    if (observations.length > 0 && date <= observations[observations.length - 1].date) {
      throw new Error(`Dates must be strictly ascending; check CSV line ${lineNumber}.`);
    }
    observations.push({ date, price });
  }

  if (observations.length < 2) {
    throw new Error('CSV must include at least two price observations.');
  }
  return observations;
}

function sampleStandardDeviation(values) {
  if (values.length < 2) {
    return 0;
  }
  const mean = values.reduce((sum, value) => sum + value, 0) / values.length;
  const variance = values.reduce((sum, value) => sum + ((value - mean) ** 2), 0) / (values.length - 1);
  return Math.sqrt(variance);
}

function analyze(observations, periodsPerYear, annualRiskFreeRate) {
  const returns = [];
  let peak = observations[0].price;
  let maxDrawdown = 0;

  for (let i = 1; i < observations.length; i += 1) {
    const price = observations[i].price;
    returns.push((price / observations[i - 1].price) - 1);
    peak = Math.max(peak, price);
    maxDrawdown = Math.min(maxDrawdown, (price / peak) - 1);
  }

  const periodRiskFreeRate = ((1 + annualRiskFreeRate) ** (1 / periodsPerYear)) - 1;
  const excessReturns = returns.map((value) => value - periodRiskFreeRate);
  const meanExcessReturn = excessReturns.reduce((sum, value) => sum + value, 0) / excessReturns.length;
  const volatility = sampleStandardDeviation(returns);
  const annualizedVolatility = volatility * Math.sqrt(periodsPerYear);
  const downsideDeviation = Math.sqrt(
    excessReturns.reduce((sum, value) => sum + (Math.min(value, 0) ** 2), 0) / excessReturns.length,
  ) * Math.sqrt(periodsPerYear);
  const growth = observations[observations.length - 1].price / observations[0].price;

  return {
    startDate: observations[0].date,
    endDate: observations[observations.length - 1].date,
    observationCount: observations.length,
    returnPeriodCount: returns.length,
    periodsPerYear,
    annualRiskFreeRate,
    totalReturn: growth - 1,
    annualizedReturn: (growth ** (periodsPerYear / returns.length)) - 1,
    annualizedVolatility,
    annualizedDownsideDeviation: downsideDeviation,
    sharpeRatio: annualizedVolatility === 0
      ? null
      : (meanExcessReturn * periodsPerYear) / annualizedVolatility,
    sortinoRatio: downsideDeviation === 0
      ? null
      : (meanExcessReturn * periodsPerYear) / downsideDeviation,
    maxDrawdown,
  };
}

try {
  const options = parseArgs(process.argv.slice(2));
  const observations = readPrices(options.file);
  process.stdout.write(`${JSON.stringify(analyze(observations, options.periodsPerYear, options.riskFreeRate), null, 2)}\n`);
} catch (error) {
  process.stderr.write(`${error.message}\n`);
  process.exitCode = 1;
}
