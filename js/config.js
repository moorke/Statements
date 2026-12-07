// The tabs, and which processors each tab offers. A "group" is one file
// picker; each processor in it gets its own button and Excel file.

export const BANKS = [
  {
    id: 'axos', name: 'Axos Bank',
    lead: 'Basic Business Checking statements. Payments to the Chase card ("AUTOPAYBUS CHASE CREDIT") are left out.',
    groups: [{ heading: 'Checking statements', tools: ['axos'] }],
  },
  {
    id: 'chase', name: 'Chase Bank',
    lead: 'Southwest Rapid Rewards card statements (ACCOUNT ACTIVITY). Automatic payments are left out.',
    groups: [{ heading: 'Card statements', tools: ['chase'] }],
  },
  {
    id: 'everbank', name: 'EverBank',
    lead: 'Checking transactions, checked against each statement\'s "Ending totals", and Performance Savings interest.',
    groups: [
      { heading: 'Checking statements', tools: ['everbank-checking'], holderSetting: true },
      { heading: 'Savings statements', tools: ['everbank-interest'] },
    ],
  },
  {
    id: 'm1', name: 'M1 Finance',
    lead: 'High-Yield Savings statements. Transactions are checked against each statement\'s Summary section.',
    groups: [{
      heading: 'Savings statements',
      note: 'Choose the statements once, then make either workbook.',
      tools: ['m1-transactions', 'm1-interest'],
    }],
  },
];
