const test = require('node:test');
const assert = require('node:assert');
const { validateJanitorialBid, calculateJanitorialBid } = require('../server.js');

test('Janitorial Bidding Kit - Toyota Poka-Yoke Validation', async (t) => {
  await t.test('Rejects negative square footage', () => {
    assert.strictEqual(validateJanitorialBid({ squareFootage: -5000 }).valid, false);
  });

  await t.test('Rejects zero square footage', () => {
    assert.strictEqual(validateJanitorialBid({ squareFootage: 0 }).valid, false);
  });

  await t.test('Rejects square footage over 1,000,000', () => {
    assert.strictEqual(validateJanitorialBid({ squareFootage: 1500000 }).valid, false);
  });

  await t.test('Rejects non-numeric square footage', () => {
    assert.strictEqual(validateJanitorialBid({ squareFootage: "invalid" }).valid, false);
  });

  await t.test('Rejects invalid frequency days (out of bounds)', () => {
    assert.strictEqual(validateJanitorialBid({ squareFootage: 10000, daysPerWeek: 10 }).valid, false);
    assert.strictEqual(validateJanitorialBid({ squareFootage: 10000, daysPerWeek: 0 }).valid, false);
  });

  await t.test('Rejects fractional frequency days', () => {
    assert.strictEqual(validateJanitorialBid({ squareFootage: 10000, daysPerWeek: 3.5 }).valid, false);
  });

  await t.test('Rejects unknown facility type', () => {
    assert.strictEqual(validateJanitorialBid({ squareFootage: 10000, facilityType: "SUBMARINE" }).valid, false);
  });

  await t.test('Rejects negative or below-minimum hourly rate', () => {
    assert.strictEqual(validateJanitorialBid({ squareFootage: 10000, hourlyBillingRate: -10 }).valid, false);
    assert.strictEqual(validateJanitorialBid({ squareFootage: 10000, hourlyBillingRate: 5 }).valid, false);
  });

  await t.test('Rejects excessive hourly rate', () => {
    assert.strictEqual(validateJanitorialBid({ squareFootage: 10000, hourlyBillingRate: 1000 }).valid, false);
  });

  await t.test('Accepts valid commercial medical facility', () => {
    assert.strictEqual(validateJanitorialBid({ squareFootage: 15000, facilityType: "MEDICAL", daysPerWeek: 5, hourlyBillingRate: 40 }).valid, true);
  });
});

test('Janitorial Bidding Kit - NASA Deterministic ISSA Calculation', async (t) => {
  await t.test('Calculates exact monthly contract without rounding drift', () => {
    // 10,000 sq ft Office @ 2500 sq ft/hr = 4 hrs/clean. 5 days/wk = 20 hrs/wk * 4.33 = 86.6 hrs/mo * $35 = $3031.00
    const res = calculateJanitorialBid(10000, "OFFICE", 5, 35);
    assert.strictEqual(res.hoursPerCleaning, 4.00);
    assert.strictEqual(res.monthlyHours, 86.60);
    assert.strictEqual(res.monthlyContractValue, 3031.00);
    assert.strictEqual(res.annualContractValue, 36372.00);
  });

  await t.test('Handles defensive fallback for negative or malformed inputs without throwing', () => {
    const res = calculateJanitorialBid(-500, "UNKNOWN", 0, -10);
    assert.strictEqual(res.squareFootage, 0);
    assert.strictEqual(res.facilityType, "UNKNOWN");
    assert.strictEqual(res.monthlyContractValue, 0);
  });
});
