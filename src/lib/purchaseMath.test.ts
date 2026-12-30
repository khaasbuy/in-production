import assert from 'node:assert/strict';
import { test } from 'node:test';
import {
  calculatePurchaseItemTotal,
  calculatePurchaseTotals,
  normalizePurchaseItemInputs,
  normalizePurchaseItems,
  summarizePurchaseItems,
} from './purchaseMath.ts';

test('calculatePurchaseItemTotal computes item total and clamps negatives', () => {
  assert.equal(calculatePurchaseItemTotal(10, 500), 5000);
  assert.equal(calculatePurchaseItemTotal(2.5, 120.5), 301.25);
  assert.equal(calculatePurchaseItemTotal(-3, 500), 0);
  assert.equal(calculatePurchaseItemTotal(5, -100), 0);
});

test('calculatePurchaseTotals matches the 4-item Paper/Ink/Pens/Files example', () => {
  const items = [
    { item_name: 'Paper', quantity: 10, unit: 'ream', unit_cost: 500 },
    { item_name: 'Ink', quantity: 5, unit: 'bottle', unit_cost: 800 },
    { item_name: 'Pens', quantity: 20, unit: 'pcs', unit_cost: 50 },
    { item_name: 'Files', quantity: 15, unit: 'pcs', unit_cost: 100 },
  ];
  const totals = calculatePurchaseTotals(items, 0, 0);
  assert.equal(totals.subtotal, 11500);
  assert.equal(totals.additionalCharges, 0);
  assert.equal(totals.discountAmount, 0);
  assert.equal(totals.grandTotal, 11500);
  assert.equal(totals.totalQuantity, 50);
  assert.equal(summarizePurchaseItems(items), 'Paper, Ink, Pens, Files');
});

test('calculatePurchaseTotals applies additional charges, discount, and floors grand total at zero', () => {
  const items = [
    { quantity: 10, unit_cost: 500 },
    { quantity: 5, unit_cost: 800 },
  ];
  const adjusted = calculatePurchaseTotals(items, 350, 150);
  assert.equal(adjusted.subtotal, 9000);
  assert.equal(adjusted.additionalCharges, 350);
  assert.equal(adjusted.discountAmount, 150);
  assert.equal(adjusted.grandTotal, 9200);

  const overDiscounted = calculatePurchaseTotals([{ quantity: 1, unit_cost: 100 }], 0, 500);
  assert.equal(overDiscounted.grandTotal, 0);

  const clampedInputs = calculatePurchaseTotals([{ quantity: 2, unit_cost: 250 }], -50, -25);
  assert.equal(clampedInputs.additionalCharges, 0);
  assert.equal(clampedInputs.discountAmount, 0);
  assert.equal(clampedInputs.grandTotal, 500);
});

test('normalizePurchaseItemInputs trims values, defaults unit to pcs, and computes line_total', () => {
  const rows = normalizePurchaseItemInputs([
    { item_name: '  Art Paper  ', quantity: 4, unit: '', unit_cost: 1250 },
    { item_name: 'Cyan Ink', quantity: 2, unit: 'bottle', unit_cost: 900.25 },
  ]);
  assert.deepEqual(rows, [
    { item_name: 'Art Paper', quantity: 4, unit: 'pcs', unit_cost: 1250, line_total: 5000 },
    { item_name: 'Cyan Ink', quantity: 2, unit: 'bottle', unit_cost: 900.25, line_total: 1800.5 },
  ]);
});

test('normalizePurchaseItems returns stored items or synthesizes fallback for legacy purchase rows', () => {
  const legacy = normalizePurchaseItems({
    item_description: '150 GSM Art Paper',
    quantity: 10,
    unit_cost: 1500,
    total_amount: 15000,
    items: [],
  });
  assert.deepEqual(legacy, [
    {
      item_name: '150 GSM Art Paper',
      quantity: 10,
      unit: 'pcs',
      unit_cost: 1500,
      line_total: 15000,
    },
  ]);

  const multi = normalizePurchaseItems({
    item_description: 'Paper, Ink',
    quantity: 15,
    unit_cost: 0,
    total_amount: 9000,
    items: [
      { id: 1, purchase_id: 7, item_name: 'Paper', quantity: 10, unit: 'ream', unit_cost: 500, line_total: 5000 },
      { id: 2, purchase_id: 7, item_name: 'Ink', quantity: 5, unit: 'bottle', unit_cost: 800, line_total: 4000 },
    ],
  });
  assert.equal(multi.length, 2);
  assert.equal(multi[0].unit, 'ream');
  assert.equal(multi[1].line_total, 4000);
});

test('summarizePurchaseItems truncates long item lists cleanly', () => {
  const many = Array.from({ length: 12 }, (_, idx) => ({ item_name: `Material Item Name ${idx + 1}` }));
  const summary = summarizePurchaseItems(many, 60);
  assert.ok(summary.length <= 60);
  assert.match(summary, /\(\+\d+ more\)$/);
});
