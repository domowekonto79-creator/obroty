export interface InstrumentData {
  name: string;
  isin: string;
  volume: number;
  transactions: number;
  source: 'GPW' | 'BondSpot';
  date: string;
}

export interface DayComparison {
  date: string;
  instruments: Record<string, {
    isin: string;
    gpw: { volume: number; transactions: number } | null;
    bondspot: { volume: number; transactions: number } | null;
    winner: 'GPW' | 'BondSpot' | 'Draw';
  }>;
  summary: {
    gpwTotalVolume: number;
    bondspotTotalVolume: number;
  };
  rawGpwData?: any[];
  rawBondSpotData?: any[];
}

export interface FetchLog {
  timestamp: string;
  message: string;
  type: 'info' | 'error' | 'success';
}
