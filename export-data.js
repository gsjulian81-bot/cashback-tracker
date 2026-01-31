#!/usr/bin/env node
const XLSX = require('xlsx');
const fs = require('fs');
const path = require('path');

// Configuration
const EXCEL_PATH = '/home/parallels/Desktop/ubuntu-shared-rclone/Pan Ei Balance Tracker.xlsx';
const OUTPUT_PATH = path.join(__dirname, 'data.json');
const START_ROW = 3016; // Row 3017 (0-indexed)

// Card mappings
const CARD_MAPPINGS = {
  'bofa': 'Bank of America Credit Card',
  'quick': 'Capital One QuickSilver Card',
  'paypal': 'PayPal World MasterCard',
  'amex': 'American Express Gold Card',
  'gold': 'Robinhood Gold Card',
  'apple': 'Apple Card',
  'macy': 'Macy Card',
  'prime': 'Amazon Prime Store Card',
  'savor': 'Savor Credit Card'
};

const CARD_COLORS = {
  'bofa': '#E31837',
  'quick': '#004977',
  'paypal': '#003087',
  'amex': '#006FCF',
  'gold': '#FFD700',
  'apple': '#000000',
  'macy': '#E21A2C',
  'prime': '#FF9900',
  'savor': '#003E51'
};

function parseDate(value) {
  if (typeof value === 'number') {
    const date = new Date((value - 25569) * 86400 * 1000);
    return { 
      year: date.getUTCFullYear(), 
      month: date.getUTCMonth() + 1, 
      day: date.getUTCDate() 
    };
  } else if (typeof value === 'string') {
    const parts = value.trim().split('/');
    if (parts.length === 3) {
      let [month, day, year] = parts.map(p => parseInt(p));
      if (year < 100) year = year > 50 ? 1900 + year : 2000 + year;
      return { year, month, day };
    }
  }
  return null;
}

function exportData() {
  console.log('📖 Reading Excel file...');
  const workbook = XLSX.readFile(EXCEL_PATH);
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  const rawData = XLSX.utils.sheet_to_json(sheet, { header: 1 });
  
  console.log(`📊 Processing ${rawData.length - START_ROW} rows...`);
  
  const transactions = [];
  
  for (let i = START_ROW; i < rawData.length; i++) {
    const row = rawData[i];
    if (!row || row.length < 10) continue;
    
    const dateSerial = row[6];
    const dateParsed = parseDate(dateSerial);
    if (!dateParsed) continue;
    
    const { year, month, day } = dateParsed;
    if (month < 1 || month > 12 || day < 1 || day > 31 || year < 2020 || year > 2030) continue;
    if (year < 2025 || (year === 2025 && month < 12)) continue;
    
    const paymentMethod = row[7] ? String(row[7]).toLowerCase().trim() : '';
    const cashback = parseFloat(row[9]) || 0;
    const spent = parseFloat(row[2]) || 0;
    
    if (!CARD_MAPPINGS[paymentMethod]) continue;
    if (spent <= 0) continue;
    
    const dateStr = `${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
    const monthStr = `${year}-${String(month).padStart(2, '0')}`;
    
    transactions.push({
      name: row[0] || '',
      spent,
      dateStr,
      month: monthStr,
      cardCode: paymentMethod,
      cardName: CARD_MAPPINGS[paymentMethod],
      cardColor: CARD_COLORS[paymentMethod],
      cashback
    });
  }
  
  // Aggregate data
  const cardMonthly = {};
  const cardDaily = {};
  const cardTotals = {};
  const cardSpent = {};
  const monthlyCombined = {};
  
  transactions.forEach(t => {
    if (!cardMonthly[t.cardCode]) {
      cardMonthly[t.cardCode] = {};
      cardDaily[t.cardCode] = {};
      cardTotals[t.cardCode] = 0;
      cardSpent[t.cardCode] = 0;
    }
    
    if (!cardMonthly[t.cardCode][t.month]) {
      cardMonthly[t.cardCode][t.month] = { cashback: 0, spent: 0 };
    }
    cardMonthly[t.cardCode][t.month].cashback += t.cashback;
    cardMonthly[t.cardCode][t.month].spent += t.spent;
    
    if (!cardDaily[t.cardCode][t.dateStr]) {
      cardDaily[t.cardCode][t.dateStr] = [];
    }
    cardDaily[t.cardCode][t.dateStr].push({
      name: t.name,
      spent: t.spent,
      cashback: t.cashback
    });
    
    cardTotals[t.cardCode] += t.cashback;
    cardSpent[t.cardCode] += t.spent;
    
    // Monthly combined
    if (!monthlyCombined[t.month]) {
      monthlyCombined[t.month] = { cashback: 0, spent: 0, byCard: {} };
    }
    monthlyCombined[t.month].cashback += t.cashback;
    monthlyCombined[t.month].spent += t.spent;
    if (!monthlyCombined[t.month].byCard[t.cardCode]) {
      monthlyCombined[t.month].byCard[t.cardCode] = { cashback: 0, spent: 0 };
    }
    monthlyCombined[t.month].byCard[t.cardCode].cashback += t.cashback;
    monthlyCombined[t.month].byCard[t.cardCode].spent += t.spent;
  });
  
  // Build cards array
  const cards = Object.keys(CARD_MAPPINGS).filter(code => cardTotals[code] > 0).map(code => ({
    code,
    name: CARD_MAPPINGS[code],
    color: CARD_COLORS[code],
    totalCashback: Math.round(cardTotals[code] * 100) / 100,
    totalSpent: Math.round(cardSpent[code] * 100) / 100,
    monthly: Object.entries(cardMonthly[code] || {})
      .map(([month, data]) => ({ 
        month, 
        cashback: Math.round(data.cashback * 100) / 100,
        spent: Math.round(data.spent * 100) / 100
      }))
      .sort((a, b) => a.month.localeCompare(b.month)),
    daily: Object.entries(cardDaily[code] || {})
      .map(([date, txns]) => ({
        date,
        transactions: txns,
        totalCashback: Math.round(txns.reduce((sum, t) => sum + t.cashback, 0) * 100) / 100,
        totalSpent: Math.round(txns.reduce((sum, t) => sum + t.spent, 0) * 100) / 100
      }))
      .sort((a, b) => a.date.localeCompare(b.date))
  }));
  
  cards.sort((a, b) => b.totalCashback - a.totalCashback);
  
  // Build monthly data
  const monthlyData = Object.entries(monthlyCombined)
    .map(([month, data]) => ({
      month,
      cashback: Math.round(data.cashback * 100) / 100,
      spent: Math.round(data.spent * 100) / 100,
      byCard: Object.entries(data.byCard).map(([code, vals]) => ({
        code,
        name: CARD_MAPPINGS[code],
        color: CARD_COLORS[code],
        cashback: Math.round(vals.cashback * 100) / 100,
        spent: Math.round(vals.spent * 100) / 100
      })).sort((a, b) => b.cashback - a.cashback)
    }))
    .sort((a, b) => a.month.localeCompare(b.month));
  
  const grandTotalCashback = cards.reduce((sum, c) => sum + c.totalCashback, 0);
  const grandTotalSpent = cards.reduce((sum, c) => sum + c.totalSpent, 0);
  
  const output = {
    generatedAt: new Date().toISOString(),
    grandTotalCashback: Math.round(grandTotalCashback * 100) / 100,
    grandTotalSpent: Math.round(grandTotalSpent * 100) / 100,
    cards,
    monthlyData
  };
  
  fs.writeFileSync(OUTPUT_PATH, JSON.stringify(output, null, 2));
  console.log(`✅ Exported to ${OUTPUT_PATH}`);
  console.log(`💳 ${cards.length} cards, $${output.grandTotalCashback} cashback, $${output.grandTotalSpent} spent`);
}

exportData();
