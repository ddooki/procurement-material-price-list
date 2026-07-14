import { NextResponse } from 'next/server';
import * as cheerio from 'cheerio';

interface DataPoint {
  date: string;
  price: number;
}

interface MarketData {
  aluminum: DataPoint[];
  copper: DataPoint[];
  ironOre: DataPoint[];
  dubai: DataPoint[];
  brent: DataPoint[];
  exchangeRate: DataPoint[];
}

const fetchKomisData = async (payload: URLSearchParams) => {
  try {
    const res = await fetch('https://www.komis.or.kr/Komis/RsrcPrice/ajax/getMnrlPrcByMnrkndUnqCd', {
      method: 'POST',
      headers: {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
        'Referer': 'https://www.komis.or.kr/Komis/RsrcPrice/BaseMetals',
        'X-Requested-With': 'XMLHttpRequest',
        'Content-Type': 'application/x-www-form-urlencoded; charset=UTF-8'
      },
      body: payload.toString(),
      cache: 'no-store'
    });
    
    if (!res.ok) throw new Error('KOMIS HTTP error');
    
    const text = await res.text();
    const data = JSON.parse(text);
    
    const list = data?.data?.defaultMnrl;
    if (Array.isArray(list) && list.length > 0) {
      const formatDateStr = (ymd: string) => {
        if (ymd && ymd.length === 8) {
          return `${ymd.substring(0, 4)}.${ymd.substring(4, 6)}.${ymd.substring(6, 8)}`;
        }
        return ymd || 'N/A';
      };

      const points = list.map((item: any) => {
        const rawPrice = item.cmercPrc || '0';
        return {
          date: formatDateStr(item.crtrYmd),
          price: Number(rawPrice.toString().replace(/,/g, ''))
        };
      }).filter((p: DataPoint) => p.date !== 'N/A' && !isNaN(p.price));
      
      // Return all historical points, reversed to oldest-to-newest for chart/filtering
      return points.reverse();
    }
    
    throw new Error('Empty defaultMnrl array in KOMIS response');
  } catch (e) {
    console.warn("KOMIS fetch failed, using mock", e);
    return generateMockData(2000, 600);
  }
};

const fetchNaverWorldQuote = async (marketindexCd: string) => {
  try {
    const pagePromises = Array.from({ length: 8 }, (_, i) => i + 1).map(async (page) => {
      try {
        const res = await fetch(`https://finance.naver.com/marketindex/worldDailyQuote.naver?marketindexCd=${marketindexCd}&fdtc=2&page=${page}`, {
          headers: {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)'
          },
          cache: 'no-store'
        });
        if (!res.ok) return [];
        const html = await res.text();
        const $ = cheerio.load(html);
        const points: DataPoint[] = [];
        $('tbody tr').each((_, el) => {
          const date = $(el).find('td.date').text().trim();
          const priceStr = $(el).find('td.num').first().text().replace(/,/g, '').trim();
          if (date && priceStr) {
            points.push({
              date: date.replace(/\s+/g, ''),
              price: Number(priceStr)
            });
          }
        });
        return points;
      } catch (err) {
        console.warn(`Failed to fetch Naver world quote page ${page} for ${marketindexCd}:`, err);
        return [];
      }
    });

    const results = await Promise.all(pagePromises);
    const allPoints = results.flat();
    const uniquePoints = Array.from(new Map(allPoints.map(p => [p.date, p])).values());
    uniquePoints.sort((a, b) => a.date.localeCompare(b.date));

    if (uniquePoints.length > 0) {
      return uniquePoints;
    }
    throw new Error('No world quotes data extracted');
  } catch (e) {
    console.warn("Naver world quote fetch failed, using mock", e);
    return generateMockData(75, 400);
  }
}

const fetchNaverExchangeQuote = async (marketindexCd: string) => {
  try {
    const pagePromises = Array.from({ length: 8 }, (_, i) => i + 1).map(async (page) => {
      try {
        const res = await fetch(`https://finance.naver.com/marketindex/exchangeDailyQuote.naver?marketindexCd=${marketindexCd}&page=${page}`, {
          headers: {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)'
          },
          cache: 'no-store'
        });
        if (!res.ok) return [];
        const html = await res.text();
        const $ = cheerio.load(html);
        const points: DataPoint[] = [];
        $('table.tbl_exchange tbody tr').each((_, el) => {
          const date = $(el).find('td.date').text().trim();
          const priceStr = $(el).find('td.num').first().text().replace(/,/g, '').trim();
          if (date && priceStr) {
            points.push({
              date: date.replace(/\s+/g, ''),
              price: Number(priceStr)
            });
          }
        });
        return points;
      } catch (err) {
        console.warn(`Failed to fetch Naver exchange page ${page} for ${marketindexCd}:`, err);
        return [];
      }
    });

    const results = await Promise.all(pagePromises);
    const allPoints = results.flat();
    const uniquePoints = Array.from(new Map(allPoints.map(p => [p.date, p])).values());
    uniquePoints.sort((a, b) => a.date.localeCompare(b.date));

    if (uniquePoints.length > 0) {
      return uniquePoints;
    }
    throw new Error('No exchange data extracted');
  } catch (e) {
    console.warn("Naver exchange quote fetch failed, using mock", e);
    return generateMockData(1350, 400);
  }
}

// Fallback generator for resilience
function generateMockData(base: number, days: number) {
  const data: DataPoint[] = [];
  const start = new Date();
  start.setDate(start.getDate() - days);
  
  let currentVal = base;
  for (let i = 0; i < days; i++) {
    start.setDate(start.getDate() + 1);
    currentVal = currentVal + (currentVal * (Math.random() * 0.04 - 0.02));
    const dt = start.toISOString().split('T')[0];
    data.push({
      date: dt.replace(/-/g, '.'),
      price: Number(currentVal.toFixed(2))
    });
  }
  return data;
}

export async function GET() {
  try {
    // KOMIS Payloads
    const alPayload = new URLSearchParams();
    alPayload.append('mnrkndUnqRadioCd', 'MNRL0009');
    alPayload.append('srchMnrkndUnqCd', 'MNRL0009');
    alPayload.append('srchPrcCrtr', '495');
    alPayload.append('srchAvgOpt', 'DAY');
    alPayload.append('srchField', 'year');
    alPayload.append('srchStartDate', '2024');
    alPayload.append('srchEndDate', '2026');
    alPayload.append('srchCompareMnrkndUnqCd', '');
    alPayload.append('srchComparePrcCrtr', '[선택]');
    alPayload.append('lmeInvt', 'Y');
    
    const cuPayload = new URLSearchParams();
    cuPayload.append('mnrkndUnqRadioCd', 'MNRL0008');
    cuPayload.append('srchMnrkndUnqCd', 'MNRL0008');
    cuPayload.append('srchPrcCrtr', '501');
    cuPayload.append('srchAvgOpt', 'DAY');
    cuPayload.append('srchField', 'year');
    cuPayload.append('srchStartDate', '2024');
    cuPayload.append('srchEndDate', '2026');
    cuPayload.append('srchCompareMnrkndUnqCd', '');
    cuPayload.append('srchComparePrcCrtr', '[선택]');
    cuPayload.append('lmeInvt', 'Y');

    const fePayload = new URLSearchParams();
    fePayload.append('mnrkndUnqRadioCd', 'MNRL1011');
    fePayload.append('srchMnrkndUnqCd', 'MNRL1011');
    fePayload.append('srchPrcCrtr', '793');
    fePayload.append('srchAvgOpt', 'DAY');
    fePayload.append('srchField', 'year');
    fePayload.append('srchStartDate', '2024');
    fePayload.append('srchEndDate', '2026');
    fePayload.append('srchCompareMnrkndUnqCd', '');
    fePayload.append('srchComparePrcCrtr', '[선택]');
    fePayload.append('lmeInvt', 'Y');

    // Run parallel fetches
    const [aluminum, copper, ironOre, dubai, brent, exchangeRate] = await Promise.all([
      fetchKomisData(alPayload),
      fetchKomisData(cuPayload),
      fetchKomisData(fePayload),
      fetchNaverWorldQuote('OIL_DU'),
      fetchNaverWorldQuote('OIL_BRT'),
      fetchNaverExchangeQuote('FX_USDKRW')
    ]);

    const data: MarketData = {
      aluminum,
      copper,
      ironOre,
      dubai,
      brent,
      exchangeRate
    };

    return NextResponse.json(data);
  } catch (error) {
    console.error("API error:", error);
    return NextResponse.json({ error: 'Failed to fetch market data' }, { status: 500 });
  }
}
