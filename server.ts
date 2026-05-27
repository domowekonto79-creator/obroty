import express from "express";
import path from "path";
import { createServer as createViteServer } from "vite";
import axios from "axios";
import * as cheerio from "cheerio";
import { format, parse } from "date-fns";

const app = express();
const PORT = process.env.PORT || 3000;

app.use(express.json());

// Helper to parse numbers from strings like "1 234,56" or "1234"
const parsePolishNumber = (str: string): number => {
  if (!str) return 0;
  const clean = str.replace(/\s/g, '').replace(',', '.');
  const num = parseFloat(clean);
  return isNaN(num) ? 0 : num;
};

async function scrapeGPW(dateStr: string) {
  const url = `https://www.gpw.pl/archiwum-notowan-full?type=13&instrument=&date=${dateStr}`;
  try {
    const { data } = await axios.get(url, {
      headers: {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
        'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,image/apng,*/*;q=0.8',
        'Accept-Language': 'pl-PL,pl;q=0.9,en-US;q=0.8,en;q=0.7',
        'Referer': 'https://www.gpw.pl/archiwum-notowan-full',
        'Cache-Control': 'no-cache',
        'Connection': 'keep-alive'
      },
      timeout: 15000
    });
    const $ = cheerio.load(data);
    const results: any[] = [];
    
    // Try harder to find the table
    // GPW Treasury results often appear in the first table with data rows
    let table = $('table').filter((i, el) => {
        const h = $(el).find('th, td').text().toLowerCase();
        return h.includes('nazwa') && h.includes('wolumen');
    }).first();
    
    if (!table.length) {
      table = $('table').first();
    }
    
    if (!table.length || table.find('tr').length < 2) {
      console.warn(`GPW: No data table found for ${dateStr}. URL: ${url}`);
      return [];
    }

    const headers: string[] = [];
    table.find('thead th').each((i, el) => {
      headers.push($(el).text().trim().toLowerCase());
    });
    
    // If no header found in thead, check first tr
    if (headers.length === 0) {
      table.find('tr').first().find('td, th').each((i, el) => {
        headers.push($(el).text().trim().toLowerCase());
      });
    }

    // Fallback indices if header detection fails
    let nameIdx = headers.findIndex(h => h.includes('nazwa'));
    let isinIdx = headers.findIndex(h => h.includes('isin'));
    let volIdx = headers.findIndex(h => h.includes('wolumen'));
    let transIdx = headers.findIndex(h => h.includes('liczba trans'));
    let turnoverIdx = headers.findIndex(h => h.includes('wartość obrotu'));

    if (nameIdx === -1) nameIdx = 0;
    if (isinIdx === -1) isinIdx = 1;
    if (volIdx === -1) volIdx = 8; 
    if (transIdx === -1) transIdx = 9; 
    if (turnoverIdx === -1) turnoverIdx = 10;

    const rows = table.find('tbody tr').length > 0 ? table.find('tbody tr') : table.find('tr').slice(1);
    
    rows.each((i, row) => {
      const cols = $(row).find('td');
      if (cols.length > Math.max(nameIdx, isinIdx, volIdx, transIdx, turnoverIdx)) {
        const name = $(cols[nameIdx]).text().trim();
        const currency = $(cols[2]).text().trim();
        if (name && currency === 'PLN') {
          results.push({
            name,
            isin: $(cols[isinIdx]).text().trim(),
            currency: currency,
            open: $(cols[3]).text().trim(),
            high: $(cols[4]).text().trim(),
            low: $(cols[5]).text().trim(),
            close: $(cols[6]).text().trim(),
            volume: parsePolishNumber($(cols[volIdx]).text().trim()), 
            transactions: parsePolishNumber($(cols[transIdx]).text().trim()),
            turnover: $(cols[turnoverIdx]).text().trim(),
            source: 'GPW',
            date: dateStr
          });
        }
      }
    });
    console.log(`GPW: Scraped ${results.length} instruments for ${dateStr}`);
    return results;
  } catch (error: any) {
    throw new Error(`GPW scrape failed: ${error.message}`);
  }
}

async function scrapeBondSpot(date: Date) {
  const dateYYYYMMDD = format(date, 'yyyyMMdd');
  const month = format(date, 'MM');
  const year = format(date, 'yyyy');
  const url = `https://www.bondspot.pl/notowania_TBSPoland?date=${dateYYYYMMDD}&month=${month}&year=${year}`;
  
  try {
    const { data } = await axios.get(url, {
      headers: {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
        'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,image/apng,*/*;q=0.8',
        'Accept-Language': 'pl-PL,pl;q=0.9,en-US;q=0.8,en;q=0.7',
      },
      timeout: 15000
    });
    const $ = cheerio.load(data);
    const results: any[] = [];
    
    let targetTable: any = null;
    $('table').each((i, table) => {
        const text = $(table).text().toUpperCase();
        if (text.includes('CENA K') || text.includes('PIERWSZA') || (text.includes('NOTOWANIA') && text.includes('TBSPOLAND'))) {
            targetTable = $(table);
            return false;
        }
    });

    if (!targetTable) {
      // Fallback to summary table if quotes table not found
      $('table').each((i, table) => {
          const text = $(table).text().toUpperCase();
          if (text.includes('PODSUMOWANIE OBROTU') && text.includes('OBLIGACJE')) {
              targetTable = $(table);
              return false;
          }
      });
    }

    if (targetTable && targetTable.length) {
      $(targetTable).find('tr').each((i, row) => {
        const cols = $(row).find('td');
        // Detailed quotes table usually has ~13 columns, Summary has ~12.
        if (cols.length >= 8) {
          const name = $(cols[0]).text().trim();
          const possibleISIN = $(cols[1]).text().trim();
          const isin = possibleISIN.length > 5 && /^[A-Z0-9]+$/.test(possibleISIN) ? possibleISIN : $(cols[2]).text().trim();

          // In the detailed quotes table: Instrument(0), ISIN(1), Waluta(2), CenaK(3), CenaS(4), Pierw(5), Max(6), Min(7), Ost(8), Sr(9), Wolumen(10), Wartosc(11), Trans(12)
          // In the summary table: Instrument(0), Skrot(1), ISIN(2), Rynek(3), Trans(4), Vol(5), Value(6)...
          
          let vol = 0;
          let trans = 0;

          if (cols.length >= 10) {
            // Likely the detailed quotes table
            vol = parsePolishNumber(cols.eq(cols.length - 3).text().trim());
            trans = parsePolishNumber(cols.eq(cols.length - 1).text().trim());
          } else {
            // Likely the summary table
            vol = parsePolishNumber(cols.eq(5).text().trim());
            trans = parsePolishNumber(cols.eq(4).text().trim());
          }

          if (name && name !== 'Nazwa' && !name.includes('SUMA') && isin.length > 5) {
            // Capture all columns for raw data
            const allData: string[] = [];
            cols.each((_, el) => {
              allData.push($(el).text().trim());
            });

            // Only add if there is actual data
            if (vol > 0 || trans > 0) {
              results.push({
                name,
                isin: isin,
                volume: vol,
                transactions: trans,
                allCols: allData, 
                source: 'BondSpot',
                date: format(date, 'dd-MM-yyyy')
              });
            }
          }
        }
      });
    }
    console.log(`BondSpot: Scraped ${results.length} instruments for ${dateYYYYMMDD}`);
    return results;
  } catch (error: any) {
    throw new Error(`BondSpot scrape failed: ${error.message}`);
  }
}

app.post("/api/fetch-data", async (req, res) => {
  const { startDate, endDate } = req.body;
  if (!startDate || !endDate) {
    return res.status(400).json({ error: "Missing dates" });
  }

  const start = new Date(startDate);
  const end = new Date(endDate);
  const results: any[] = [];
  const logs: any[] = [];

  let current = new Date(start);
  while (current <= end) {
    const dateStr = format(current, 'dd-MM-yyyy');
    logs.push({ timestamp: new Date().toISOString(), message: `Fetching data for ${dateStr}`, type: 'info' });

    try {
      const [gpwData, bsData] = await Promise.all([
        scrapeGPW(dateStr),
        scrapeBondSpot(current)
      ]);

      if (gpwData.length === 0 && bsData.length === 0) {
        logs.push({ timestamp: new Date().toISOString(), message: `No data found for ${dateStr} (check if it was a working day)`, type: 'error' });
      } else {
         const combined: any = {
           date: dateStr,
           instruments: {},
           summary: { gpwTotalVolume: 0, bondspotTotalVolume: 0 }
         };

         gpwData.forEach(item => {
           combined.summary.gpwTotalVolume += item.volume;
           if (!combined.instruments[item.name]) {
             combined.instruments[item.name] = { isin: item.isin, gpw: null, bondspot: null, winner: 'Draw' };
           }
           combined.instruments[item.name].gpw = { volume: item.volume, transactions: item.transactions };
         });

         bsData.forEach(item => {
           combined.summary.bondspotTotalVolume += item.volume;
           if (!combined.instruments[item.name]) {
             combined.instruments[item.name] = { isin: item.isin, gpw: null, bondspot: null, winner: 'Draw' };
           }
           combined.instruments[item.name].bondspot = { volume: item.volume, transactions: item.transactions };
         });

         // Calculate winners
         Object.keys(combined.instruments).forEach(name => {
           const inst = combined.instruments[name];
           const gVol = inst.gpw?.volume || 0;
           const bVol = inst.bondspot?.volume || 0;
           if (gVol > bVol) inst.winner = 'GPW';
           else if (bVol > gVol) inst.winner = 'BondSpot';
         });

         results.push({ ...combined, rawGpwData: gpwData, rawBondSpotData: bsData });
         logs.push({ timestamp: new Date().toISOString(), message: `Successfully processed ${dateStr}. GPW: ${gpwData.length}, BondSpot: ${bsData.length}`, type: 'success' });
      }
    } catch (err: any) {
      logs.push({ timestamp: new Date().toISOString(), message: `Error processing ${dateStr}: ${err.message}`, type: 'error' });
    }

    current.setDate(current.getDate() + 1);
    
    // Add a small delay between dates to avoid rate limits
    if (current <= end) {
      await new Promise(resolve => setTimeout(resolve, 1000));
    }
  }

  res.json({ results, logs });
});

async function startServer() {
  if (process.env.NODE_ENV !== "production") {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: "spa",
    });
    app.use(vite.middlewares);
  } else {
    const distPath = path.join(process.cwd(), "dist");
    app.use(express.static(distPath));
    app.get("*", (req, res) => {
      res.sendFile(path.join(distPath, "index.html"));
    });
  }

  app.listen(PORT, "0.0.0.0", () => {
    console.log(`Server running on http://localhost:${PORT}`);
  });
}

startServer();
