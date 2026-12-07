// Every processor on the page, by id.

import axos from './axos.js';
import chase from './chase.js';
import { everbankTransactions, everbankInterest } from './everbank.js';
import { m1Transactions, m1Interest } from './m1.js';

export const TOOLS = Object.fromEntries(
  [axos, chase, everbankTransactions, everbankInterest, m1Transactions, m1Interest].map(t => [t.id, t]),
);
