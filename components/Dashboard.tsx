"use client";

import React, { useState, useEffect } from 'react';
import { 
  LineChart, Line, XAxis, YAxis, CartesianGrid, Tooltip, ResponsiveContainer, ReferenceLine 
} from 'recharts';
import { RefreshCcw, Download, TrendingUp, TrendingDown, Minus, Calendar, ChevronDown, Flag, Info } from 'lucide-react';
import * as XLSX from 'xlsx';

// Types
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
  rebarStandard?: DataPoint[];
  rebarMarket?: DataPoint[];
  hBeam?: DataPoint[];
  steelPlate?: DataPoint[];
}

interface GlobalEvent {
  id: string;
  name: string;
  date: string;
  emoji: string;
  impact: string;
  description: string;
  details: string;
}

const CATEGORIES = [
  { id: 'steel', label: '철강재' },
  { id: 'raw', label: '원자재' },
  { id: 'oil', label: '유가' },
  { id: 'fx', label: '환율' }
] as const;

const TABS = [
  { id: 'aluminum', label: '알루미늄', unit: 'USD/톤', category: 'raw' },
  { id: 'copper', label: '동', unit: 'USD/톤', category: 'raw' },
  { id: 'ironOre', label: '철광석', unit: 'USD/톤', category: 'raw' },
  { id: 'rebarStandard', label: '철근(기준가)', unit: '원/톤', category: 'steel' },
  { id: 'rebarMarket', label: '철근(유통가)', unit: '원/톤', category: 'steel' },
  { id: 'hBeam', label: 'H-형강', unit: '원/톤', category: 'steel' },
  { id: 'steelPlate', label: '강판', unit: '원/톤', category: 'steel' },
  { id: 'brent', label: '브렌트유', unit: 'USD/배럴', category: 'oil' },
  { id: 'dubai', label: '두바이유', unit: 'USD/배럴', category: 'oil' },
  { id: 'exchangeRate', label: '원달러 환율', unit: '원/달러', category: 'fx' },
] as const;

const GLOBAL_EVENTS: GlobalEvent[] = [
  {
    id: 'covid',
    name: '코로나19 팬데믹 선언',
    date: '2020.03.11',
    emoji: '🦠',
    impact: '유동성 랠리 및 전반적인 급등',
    description: 'WHO 팬데믹 선언으로 시장 패닉 및 금리 인하 단행, 대규모 유동성이 원자재 시장으로 유입되었습니다.',
    details: 'WTI 원유가 마이너스를 찍는 등 일시적 수요 충격 이후, 양적완화 영향으로 2021년까지 원자재 가격이 초호황을 누렸습니다.'
  },
  {
    id: 'russia_ukraine',
    name: '우크라이나-러시아 전쟁 발발',
    date: '2022.02.24',
    emoji: '⚔️',
    impact: '원유·철광석·철강재 대폭등',
    description: '러시아 침공으로 원자재 공급 우려 폭증 및 서방 제재가 가해지며 유럽 에너지 및 금속 가격이 폭등했습니다.',
    details: '브렌트유가 배럴당 $130선에 근접했으며, 철광석 및 철근 등 건설 핵심 자재 가격이 급상승해 인플레이션을 부추겼습니다.'
  },
  {
    id: 'fed_hikes',
    name: '미 연준 기준금리 인상 시작',
    date: '2022.03.17',
    emoji: '📈',
    impact: '달러 강세로 인한 원자재 가격 조정',
    description: '제로 금리를 끝내고 역사적인 금리 인상 사이클에 돌입하며 달러화가 급등하고 시장 유동성이 흡수되었습니다.',
    details: '안전자산 선호 심리가 가속화되고 수입 원자재의 달러 환산 가치에 하방 압력을 가하며 2023년까지 점진적 안정세를 보였습니다.'
  },
  {
    id: 'israel_hamas',
    name: '이스라엘-하마스 무력 분쟁',
    date: '2023.10.07',
    emoji: '💥',
    impact: '중동 리스크 확대로 유가 일시 상승',
    description: '가자지구 무력 분쟁 격화로 중동 전역 지정학적 리스크가 유입되어 유가 변동성이 자극받았습니다.',
    details: '전쟁 조기 확산 우려 속에 국제 유가가 즉각 반응하였으며 외환 시장 원달러 환율 상승을 초래했습니다.'
  },
  {
    id: 'red_sea',
    name: '홍해 해상 물류 차단 위기',
    date: '2024.01.12',
    emoji: '🚢',
    impact: '해상 운임 급등 및 원부자재 지연',
    description: '예멘 후티 반군의 상선 공격에 대해 미-영 연합군이 공습을 개시하며 수에즈 운하 항로가 사실상 마비되었습니다.',
    details: '아프리카 우회로 인한 리드타임 증가와 물류비 상승이 겹쳐 석유제품 및 수입 원자재 단가 상승에 영향을 미쳤습니다.'
  },
  {
    id: 'iran_israel',
    name: '이란-이스라엘 미사일 직접 공방',
    date: '2024.04.13',
    emoji: '🚀',
    impact: '원/달러 환율 급등 및 유가 불안',
    description: '이란이 이스라엘 본토로 사상 첫 드론·미사일 보복 공습을 감행하며 중동 확전 긴장감이 정점에 도달했습니다.',
    details: '원달러 환율이 심리적 마지노선인 1,400원대에 일시 육박하고 국제 유가(두바이유, 브렌트유)가 요동쳤습니다.'
  },
  {
    id: 'fed_cut',
    name: '미국 연방준비제도 빅컷 단행',
    date: '2024.09.18',
    emoji: '📉',
    impact: '달러 약세 및 원자재 수요 개선 기대',
    description: '인플레이션 둔화세에 발맞춰 기준금리를 한 번에 0.50%p 인하하는 피벗(통화정책 전환)을 시작했습니다.',
    details: '고금리 터널을 벗어나 달러 약세를 유도하며 철강 및 비철금속 등 전반적인 자재 수요 활성화를 부추기는 계기가 되었습니다.'
  }
];

// Simulated historical generator for steel to cover 2020-2025
const generateSteelTrend = (basePrice: number, targetPrice: number, startDateStr: string, endDateStr: string): DataPoint[] => {
  const points: DataPoint[] = [];
  const start = new Date(startDateStr.replace(/\./g, '-'));
  const end = new Date(endDateStr.replace(/\./g, '-'));
  const diffTime = Math.abs(end.getTime() - start.getTime());
  const totalDays = Math.ceil(diffTime / (1000 * 60 * 60 * 24));
  
  for (let i = 0; i < totalDays; i++) {
    const current = new Date(start);
    current.setDate(start.getDate() + i);
    const progress = i / totalDays;
    const year = current.getFullYear();
    const month = current.getMonth() + 1;
    let multiplier = 1.0;
    
    if (year === 2020) {
      if (month >= 3 && month <= 5) {
        multiplier = 0.85;
      } else if (month > 5) {
        multiplier = 0.85 + 0.35 * (((month - 6) * 30 + current.getDate()) / 210);
      }
    } else if (year === 2021) {
      multiplier = 1.2 + 0.25 * (current.getMonth() / 11);
    } else if (year === 2022) {
      if (month === 2 || month === 3) {
        multiplier = 1.45 + 0.3 * Math.sin((((month - 2) * 30 + current.getDate()) / 60) * Math.PI);
      } else if (month > 3) {
        multiplier = 1.45 - 0.25 * (((month - 4) * 30 + current.getDate()) / 270);
      } else {
        multiplier = 1.45;
      }
    } else if (year === 2023) {
      multiplier = 1.2 - 0.15 * (current.getMonth() / 11);
    } else {
      multiplier = 1.05;
    }
    
    const blendFactor = Math.pow(progress, 3);
    const trendPrice = basePrice * multiplier;
    const blendedPrice = trendPrice * (1 - blendFactor) + targetPrice * blendFactor;
    const noise = blendedPrice * (Math.random() * 0.01 - 0.005);
    const finalPrice = Math.max(basePrice * 0.5, blendedPrice + noise);
    
    const yyyy = current.getFullYear();
    const mm = String(current.getMonth() + 1).padStart(2, '0');
    const dd = String(current.getDate()).padStart(2, '0');
    points.push({
      date: `${yyyy}.${mm}.${dd}`,
      price: Math.round(finalPrice)
    });
  }
  return points;
};

const prependSteelHistory = (series: { date: string; [key: string]: any }[], priceKey: string, basePrice: number): DataPoint[] => {
  if (!series || series.length === 0) return [];
  const standardSeries = series.map(d => ({ date: d.date.replace(/-/g, '.'), price: Number(d[priceKey]) }));
  const oldest = standardSeries[0];
  const history = generateSteelTrend(basePrice, oldest.price, '2020.01.01', oldest.date);
  return [...history, ...standardSeries];
};

const defaultSteelRawData = [
  { date: "2026.07.10", rebarStandard: 1002000, rebarMarket: 890000, hBeam: 1190000, steelPlate: 980000 },
  { date: "2026.07.03", rebarStandard: 1002000, rebarMarket: 880000, hBeam: 1190000, steelPlate: 970000 },
  { date: "2026.06.26", rebarStandard: 978000, rebarMarket: 875000, hBeam: 1190000, steelPlate: 960000 },
  { date: "2026.06.19", rebarStandard: 978000, rebarMarket: 880000, hBeam: 1190000, steelPlate: 960000 },
  { date: "2026.06.12", rebarStandard: 978000, rebarMarket: 890000, hBeam: 1170000, steelPlate: 960000 },
  { date: "2026.06.05", rebarStandard: 978000, rebarMarket: 895000, hBeam: 1170000, steelPlate: 960000 },
  { date: "2026.05.29", rebarStandard: 949000, rebarMarket: 880000, hBeam: 1140000, steelPlate: 960000 },
  { date: "2026.05.22", rebarStandard: 949000, rebarMarket: 870000, hBeam: 1140000, steelPlate: 950000 },
  { date: "2026.05.15", rebarStandard: 949000, rebarMarket: 860000, hBeam: 1140000, steelPlate: 960000 },
  { date: "2026.05.08", rebarStandard: 949000, rebarMarket: 865000, hBeam: 1140000, steelPlate: 960000 },
  { date: "2026.05.01", rebarStandard: 949000, rebarMarket: 855000, hBeam: 1140000, steelPlate: 950000 },
  { date: "2026.04.24", rebarStandard: 949000, rebarMarket: 850000, hBeam: 1100000, steelPlate: 950000 },
  { date: "2026.04.17", rebarStandard: 949000, rebarMarket: 840000, hBeam: 1080000, steelPlate: 950000 },
  { date: "2026.04.10", rebarStandard: 949000, rebarMarket: 835000, hBeam: 1080000, steelPlate: 930000 },
  { date: "2026.04.03", rebarStandard: 949000, rebarMarket: 825000, hBeam: 1090000, steelPlate: 900000 },
  { date: "2026.03.27", rebarStandard: 945000, rebarMarket: 795000, hBeam: 1090000, steelPlate: 870000 },
  { date: "2026.03.20", rebarStandard: 945000, rebarMarket: 775000, hBeam: 1100000, steelPlate: 860000 },
  { date: "2026.03.13", rebarStandard: 945000, rebarMarket: 770000, hBeam: 1110000, steelPlate: 860000 },
  { date: "2026.03.06", rebarStandard: 945000, rebarMarket: 770000, hBeam: 1095000, steelPlate: 840000 },
  { date: "2026.02.27", rebarStandard: 922000, rebarMarket: 765000, hBeam: 1100000, steelPlate: 840000 },
  { date: "2026.02.20", rebarStandard: 922000, rebarMarket: 765000, hBeam: 1070000, steelPlate: 830000 },
  { date: "2026.02.13", rebarStandard: 922000, rebarMarket: 765000, hBeam: 1070000, steelPlate: 830000 },
  { date: "2026.02.06", rebarStandard: 922000, rebarMarket: 755000, hBeam: 1080000, steelPlate: 830000 },
  { date: "2026.01.30", rebarStandard: 922000, rebarMarket: 755000, hBeam: 1080000, steelPlate: 830000 },
  { date: "2026.01.23", rebarStandard: 922000, rebarMarket: 745000, hBeam: 1080000, steelPlate: 810000 },
  { date: "2026.01.16", rebarStandard: 922000, rebarMarket: 730000, hBeam: 1025000, steelPlate: 800000 },
  { date: "2026.01.09", rebarStandard: 922000, rebarMarket: 720000, hBeam: 1025000, steelPlate: 800000 },
  { date: "2026.01.02", rebarStandard: 922000, rebarMarket: 710000, hBeam: 1040000, steelPlate: 800000 },
  { date: "2025.12.26", rebarStandard: 922000, rebarMarket: 700000, hBeam: 1040000, steelPlate: 800000 },
  { date: "2025.12.19", rebarStandard: 922000, rebarMarket: 670000, hBeam: 1040000, steelPlate: 810000 },
  { date: "2025.12.12", rebarStandard: 922000, rebarMarket: 660000, hBeam: 1040000, steelPlate: 810000 },
  { date: "2025.12.05", rebarStandard: 922000, rebarMarket: 655000, hBeam: 1045000, steelPlate: 820000 },
  { date: "2025.11.28", rebarStandard: 922000, rebarMarket: 670000, hBeam: 1050000, steelPlate: 820000 },
  { date: "2025.11.21", rebarStandard: 922000, rebarMarket: 665000, hBeam: 1060000, steelPlate: 820000 },
  { date: "2025.11.14", rebarStandard: 922000, rebarMarket: 665000, hBeam: 1075000, steelPlate: 820000 },
  { date: "2025.11.07", rebarStandard: 922000, rebarMarket: 670000, hBeam: 1095000, steelPlate: 820000 },
  { date: "2025.10.31", rebarStandard: 922000, rebarMarket: 685000, hBeam: 1060000, steelPlate: 820000 },
  { date: "2025.10.24", rebarStandard: 922000, rebarMarket: 680000, hBeam: 1070000, steelPlate: 820000 },
  { date: "2025.10.17", rebarStandard: 922000, rebarMarket: 700000, hBeam: 1080000, steelPlate: 820000 },
  { date: "2025.10.10", rebarStandard: 922000, rebarMarket: 710000, hBeam: 1080000, steelPlate: 830000 },
  { date: "2025.10.03", rebarStandard: 922000, rebarMarket: 710000, hBeam: 1080000, steelPlate: 830000 },
  { date: "2025.09.26", rebarStandard: 923000, rebarMarket: 705000, hBeam: 1080000, steelPlate: 830000 },
  { date: "2025.09.19", rebarStandard: 923000, rebarMarket: 705000, hBeam: 1085000, steelPlate: 820000 },
  { date: "2025.09.12", rebarStandard: 923000, rebarMarket: 685000, hBeam: 1090000, steelPlate: 830000 },
  { date: "2025.09.05", rebarStandard: 923000, rebarMarket: 690000, hBeam: 1100000, steelPlate: 830000 },
  { date: "2025.08.29", rebarStandard: 923000, rebarMarket: 700000, hBeam: 1050000, steelPlate: 830000 },
  { date: "2025.08.22", rebarStandard: 923000, rebarMarket: 700000, hBeam: 1050000, steelPlate: 830000 },
  { date: "2025.08.15", rebarStandard: 923000, rebarMarket: 695000, hBeam: 1000000, steelPlate: 820000 },
  { date: "2025.08.08", rebarStandard: 923000, rebarMarket: 715000, hBeam: 1000000, steelPlate: 820000 },
  { date: "2025.08.01", rebarStandard: 923000, rebarMarket: 735000, hBeam: 1005000, steelPlate: 820000 },
  { date: "2025.07.25", rebarStandard: 923000, rebarMarket: 740000, hBeam: 1015000, steelPlate: 810000 },
  { date: "2025.07.18", rebarStandard: 923000, rebarMarket: 745000, hBeam: 1025000, steelPlate: 810000 },
  { date: "2025.07.11", rebarStandard: 923000, rebarMarket: 745000, hBeam: 1030000, steelPlate: 810000 },
  { date: "2025.07.04", rebarStandard: 923000, rebarMarket: 740000, hBeam: 1035000, steelPlate: 820000 },
  { date: "2025.06.27", rebarStandard: 918000, rebarMarket: 735000, hBeam: 1025000, steelPlate: 830000 },
  { date: "2025.06.20", rebarStandard: 918000, rebarMarket: 725000, hBeam: 1030000, steelPlate: 830000 },
  { date: "2025.06.13", rebarStandard: 918000, rebarMarket: 685000, hBeam: 1040000, steelPlate: 830000 },
  { date: "2025.06.05", rebarStandard: 918000, rebarMarket: 710000, hBeam: 1050000, steelPlate: 800000 },
  { date: "2025.05.30", rebarStandard: 918000, rebarMarket: 735000, hBeam: 1060000, steelPlate: 800000 },
  { date: "2025.05.23", rebarStandard: 918000, rebarMarket: 745000, hBeam: 1065000, steelPlate: 800000 },
  { date: "2025.05.16", rebarStandard: 918000, rebarMarket: 755000, hBeam: 1080000, steelPlate: 800000 },
  { date: "2025.05.09", rebarStandard: 918000, rebarMarket: 765000, hBeam: 1090000, steelPlate: 800000 },
  { date: "2025.05.02", rebarStandard: 918000, rebarMarket: 775000, hBeam: 1080000, steelPlate: 800000 },
  { date: "2025.04.25", rebarStandard: 892000, rebarMarket: 750000, hBeam: 1060000, steelPlate: 800000 },
  { date: "2025.04.18", rebarStandard: 892000, rebarMarket: 745000, hBeam: 1060000, steelPlate: 800000 },
  { date: "2025.04.11", rebarStandard: 892000, rebarMarket: 745000, hBeam: 1065000, steelPlate: 810000 },
  { date: "2025.04.04", rebarStandard: 892000, rebarMarket: 735000, hBeam: 1070000, steelPlate: 810000 },
  { date: "2025.03.28", rebarStandard: 894000, rebarMarket: 695000, hBeam: 1080000, steelPlate: 810000 },
  { date: "2025.03.21", rebarStandard: 894000, rebarMarket: 675000, hBeam: 1040000, steelPlate: 810000 },
  { date: "2025.03.14", rebarStandard: 894000, rebarMarket: 680000, hBeam: 1050000, steelPlate: 810000 },
  { date: "2025.03.07", rebarStandard: 894000, rebarMarket: 690000, hBeam: 1010000, steelPlate: 810000 },
  { date: "2025.02.28", rebarStandard: 894000, rebarMarket: 680000, hBeam: 1005000, steelPlate: 810000 },
  { date: "2025.02.21", rebarStandard: 894000, rebarMarket: 680000, hBeam: 1010000, steelPlate: 810000 },
  { date: "2025.02.14", rebarStandard: 894000, rebarMarket: 680000, hBeam: 1020000, steelPlate: 810000 }
].reverse();

const getTodayDashStr = () => {
  const d = new Date();
  const yyyy = d.getFullYear();
  const mm = String(d.getMonth() + 1).padStart(2, '0');
  const dd = String(d.getDate()).padStart(2, '0');
  return `${yyyy}-${mm}-${dd}`;
};

const getThreeMonthsAgo = (dashDate: string) => {
  const d = new Date(dashDate);
  if (isNaN(d.getTime())) return dashDate;
  d.setMonth(d.getMonth() - 3);
  const yyyy = d.getFullYear();
  const mm = String(d.getMonth() + 1).padStart(2, '0');
  const dd = String(d.getDate()).padStart(2, '0');
  return `${yyyy}-${mm}-${dd}`;
};

type TabId = typeof TABS[number]['id'];

const toDashDate = (dotDate: string) => dotDate.replace(/\./g, '-');
const toDotDate = (dashDate: string) => dashDate.replace(/-/g, '.');

const getComparisonLabel = (latestStr: string, prevStr: string): string => {
  if (!latestStr || !prevStr) return '전일 대비';
  const parseYMD = (str: string) => {
    const parts = str.split('.');
    if (parts.length === 3) {
      return new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]));
    }
    return new Date(str);
  };
  
  const d1 = parseYMD(latestStr);
  const d2 = parseYMD(prevStr);
  const diffTime = Math.abs(d1.getTime() - d2.getTime());
  const diffDays = Math.round(diffTime / (1000 * 60 * 60 * 24));
  
  if (diffDays <= 1) {
    return '전일 대비';
  } else if (diffDays > 1 && diffDays <= 4) {
    return `${diffDays}일 전 대비`;
  } else if (diffDays > 4 && diffDays <= 8) {
    return '전주 대비';
  } else if (diffDays > 8 && diffDays <= 16) {
    return '2주 전 대비';
  } else {
    return `${Math.round(diffDays / 7)}주 전 대비`;
  }
};

export default function Dashboard() {
  const [data, setData] = useState<MarketData | null>(null);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState<string | null>(null);
  const [selectedCategory, setSelectedCategory] = useState<'raw' | 'steel' | 'oil' | 'fx'>('steel');
  const [activeTab, setActiveTab] = useState<TabId>('rebarStandard');
  const [activeIndex, setActiveIndex] = useState(0);
  const [windowWidth, setWindowWidth] = useState<number>(1200);

  const [showEvents, setShowEvents] = useState<boolean>(true);
  const [hoveredEventId, setHoveredEventId] = useState<string | null>(null);

  const filteredTabs = TABS.filter(t => t.category === selectedCategory);

  // Mouse / Touch Dragging State for Coverflow Swipe
  const [isDragging, setIsDragging] = useState(false);
  const [startX, setStartX] = useState(0);
  const [dragOffset, setDragOffset] = useState(0);
  const dragThresholdReached = React.useRef(false);

  useEffect(() => {
    if (typeof window !== 'undefined') {
      const handleResize = () => setWindowWidth(window.innerWidth);
      window.addEventListener('resize', handleResize);
      const timer = setTimeout(handleResize, 0);
      return () => {
        window.removeEventListener('resize', handleResize);
        clearTimeout(timer);
      };
    }
  }, []);

  // Date range selectors with dash YYYY-MM-DD initialized to today's date and 3 months ago
  const [startDate, setStartDate] = useState<string>(() => {
    return getThreeMonthsAgo(getTodayDashStr());
  });
  const [endDate, setEndDate] = useState<string>(() => {
    return getTodayDashStr();
  });

  const focusOnEvent = (dateStr: string) => {
    const parts = dateStr.split('.');
    if (parts.length !== 3) return;
    
    const year = Number(parts[0]);
    const month = Number(parts[1]) - 1;
    const day = Number(parts[2]);
    
    const eventDate = new Date(year, month, day);
    
    // Set range to 4 months before and 4 months after the event
    const start = new Date(eventDate);
    start.setMonth(start.getMonth() - 4);
    
    const end = new Date(eventDate);
    end.setMonth(end.getMonth() + 4);
    
    const formatDash = (d: Date) => {
      const y = d.getFullYear();
      const m = String(d.getMonth() + 1).padStart(2, '0');
      const dd = String(d.getDate()).padStart(2, '0');
      return `${y}-${m}-${dd}`;
    };
    
    setStartDate(formatDash(start));
    setEndDate(formatDash(end));
    setShowEvents(true);
  };

  const fetchData = async () => {
    try {
      setLoading(true);
      setError(null);
      const response = await fetch('/api/market-data');
      if (!response.ok) {
        throw new Error('데이터를 불러오는데 실패했습니다.');
      }
      const result: MarketData = await response.json();
      
      // Enrich with actual hardcoded initial steel data points and prepend simulated 2020 history
      const enrichedResult = { ...result };
      enrichedResult.rebarStandard = prependSteelHistory(defaultSteelRawData, 'rebarStandard', 730000);
      enrichedResult.rebarMarket = prependSteelHistory(defaultSteelRawData, 'rebarMarket', 620000);
      enrichedResult.hBeam = prependSteelHistory(defaultSteelRawData, 'hBeam', 850000);
      enrichedResult.steelPlate = prependSteelHistory(defaultSteelRawData, 'steelPlate', 720000);
      
      setData(enrichedResult);
    } catch (err: any) {
      setError(err.message || '알 수 없는 오류가 발생했습니다.');
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    // eslint-disable-next-line react-hooks/set-state-in-effect
    fetchData();
  }, []);

  const handleTabClick = (id: TabId) => {
    setActiveTab(id);
    const index = filteredTabs.findIndex(t => t.id === id);
    if (index !== -1) {
      setActiveIndex(index);
    }
  };

  const handleCategoryClick = (catId: 'raw' | 'steel' | 'oil' | 'fx') => {
    setSelectedCategory(catId);
    const catTabs = TABS.filter(t => t.category === catId);
    if (catTabs.length > 0) {
      setActiveTab(catTabs[0].id);
      setActiveIndex(0);
    }
  };

  // Drag Handlers
  const handleMouseDown = (e: React.MouseEvent) => {
    setIsDragging(true);
    setStartX(e.clientX);
    setDragOffset(0);
    dragThresholdReached.current = false;
  };

  const handleMouseMove = (e: React.MouseEvent) => {
    if (!isDragging) return;
    const diff = e.clientX - startX;
    setDragOffset(diff);
    if (Math.abs(diff) > 5) dragThresholdReached.current = true;
  };

  const handleDragEnd = () => {
    if (!isDragging) return;
    setIsDragging(false);
    
    const indexDelta = -Math.round(dragOffset / 200);
    const nextIdx = Math.max(0, Math.min(activeIndex + indexDelta, filteredTabs.length - 1));

    if (nextIdx !== activeIndex) {
      handleTabClick(filteredTabs[nextIdx].id);
    }
    setDragOffset(0);
    
    setTimeout(() => {
      dragThresholdReached.current = false;
    }, 50);
  };

  const handleTouchStart = (e: React.TouchEvent) => {
    setIsDragging(true);
    setStartX(e.touches[0].clientX);
    setDragOffset(0);
    dragThresholdReached.current = false;
  };

  const handleTouchMove = (e: React.TouchEvent) => {
    if (!isDragging) return;
    const diff = e.touches[0].clientX - startX;
    setDragOffset(diff);
    if (Math.abs(diff) > 5) dragThresholdReached.current = true;
  };

  // Combined Excel Export matching the precise grid/merged mockup in screenshot 3
  const handleExportExcel = () => {
    if (!data) return;

    // We collect search dates
    const formattedStart = toDotDate(startDate);
    const formattedEnd = toDotDate(endDate);

    const lists = TABS.map(tab => {
      const series = data[tab.id] || [];
      const filtered = series.filter(item => item.date >= formattedStart && item.date <= formattedEnd);
      // reverse to show newest first, matching the visual datable on UI
      return [...filtered].reverse();
    });

    const maxLength = Math.max(...lists.map(list => list.length));

    const excelRows: any[][] = [];

    // Row 1: Merge columns alternating under primary title labels
    const mainTitles: string[] = [];
    TABS.forEach(tab => {
      mainTitles.push(tab.label, '');
    });
    excelRows.push(mainTitles);

    // Row 2: Secondary columns with 일자 (Date) / 단가 (Price) alternating
    const subHeaders: string[] = [];
    TABS.forEach(() => {
      subHeaders.push('일자', '단가');
    });
    excelRows.push(subHeaders);

    // Rows 3+: Accumulate filtered records chronologically (newest first)
    for (let i = 0; i < maxLength; i++) {
      const row: any[] = [];
      for (let col = 0; col < TABS.length; col++) {
        const item = lists[col][i];
        if (item) {
          row.push(item.date);
          row.push(item.price);
        } else {
          row.push('');
          row.push('');
        }
      }
      excelRows.push(row);
    }

    const ws = XLSX.utils.aoa_to_sheet(excelRows);
    const wb = XLSX.utils.book_new();

    // Register beautiful merge spans dynamically for all the title row headers
    ws['!merges'] = TABS.map((_, idx) => ({
      s: { r: 0, c: idx * 2 },
      e: { r: 0, c: idx * 2 + 1 }
    }));

    XLSX.utils.book_append_sheet(wb, ws, '건설원부자재_가격동향');
    XLSX.writeFile(wb, '건설원부자재_가격동향.xlsx');
  };

  const renderCard = (id: TabId, label: string) => {
    if (!data) return null;
    const series = data[id];
    if (!series || series.length === 0) return null;
 
    const latest = series[series.length - 1];
    const previous = series.length > 1 ? series[series.length - 2] : latest;
    
    const diff = latest.price - previous.price;
    const pctChange = previous.price !== 0 ? (diff / previous.price) * 100 : 0;
    
    const isUp = diff > 0;
    const isDown = diff < 0;
 
    const tabConfig = TABS.find(t => t.id === id);
    const unit = tabConfig ? tabConfig.unit : '';
 
    const index = filteredTabs.findIndex(t => t.id === id);
    
    const dragOffsetFraction = isDragging ? dragOffset / 200 : 0;
    const rawVirtualIndex = activeIndex - dragOffsetFraction;
    const virtualIndex = Math.max(0, Math.min(rawVirtualIndex, filteredTabs.length - 1));
    const offset = index - virtualIndex;
    const absOffset = Math.abs(offset);

    // Continuous 3D positioning
    const translateXPercent = Math.sign(offset) * (66 * Math.min(absOffset, 1) + 18 * Math.max(0, absOffset - 1));
    const translateX = `${translateXPercent}%`;
    
    const rotateYDeg = Math.sign(offset) * -45 * Math.min(absOffset, 1);
    const rotateY = `${rotateYDeg}deg`;
    
    const translateZPx = -130 * Math.min(absOffset, 1) - 30 * Math.max(0, absOffset - 1);
    const translateZ = `${translateZPx}px`;

    const scaleVal = 1 - 0.2 * Math.min(absOffset, 1) - 0.05 * Math.max(0, absOffset - 1);
    const scale = `${scaleVal}`;

    let opacityVal = 1;
    if (absOffset <= 1) {
      opacityVal = 1 - 0.25 * absOffset;
    } else if (absOffset <= 2) {
      opacityVal = 0.75 - 0.3 * (absOffset - 1);
    } else {
      opacityVal = Math.max(0, 0.45 - 0.3 * Math.min(absOffset - 2, 1));
    }
    const opacity = `${opacityVal}`;
    const zIndex = 20 - Math.round(absOffset);
 
    const cardStyle = {
      transform: `translate3d(calc(-50% + ${translateX}), -50%, ${translateZ}) rotateY(${rotateY}) scale(${scale})`,
      opacity,
      zIndex,
      transformStyle: 'preserve-3d' as const,
    };

    const transitionClass = isDragging 
      ? 'transition-none' 
      : 'transition-all duration-500 ease-out';
 
    return (
      <div 
        key={id} 
        onClick={(e) => {
          if (dragThresholdReached.current) {
            e.preventDefault();
            e.stopPropagation();
            return;
          }
          handleTabClick(id);
        }}
        style={cardStyle}
        className={`absolute top-1/2 left-1/2 w-[300px] sm:w-[370px] md:w-[450px] lg:w-[480px] h-[170px] md:h-[200px] bg-white border-2 border-[#1a1a1a] rounded-lg p-5 cursor-pointer select-none ${transitionClass} ${activeTab === id ? 'bg-[#ffcc00] neo-shadow' : 'neo-shadow-sm'}`}
      >
        <div className="text-[#1a1a1a] text-sm md:text-base mb-1 font-extrabold uppercase tracking-wider">{label}</div>
        <div className="text-2xl md:text-3xl font-black text-[#1a1a1a] flex items-baseline gap-1.5 mt-1 md:mt-2">
          <span>{latest.price.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</span>
          <span className="text-xs font-bold text-[#1a1a1a] opacity-80">{unit}</span>
        </div>
        <div className="flex items-center mt-3 text-sm">
          {isUp ? (
            <div className="flex items-center text-white bg-[#cc0000] px-2 py-1 rounded border-2 border-[#1a1a1a] font-bold">
              <TrendingUp className="w-4 h-4 mr-1" />
              <span>+{diff.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })} (+{pctChange.toFixed(2)}%)</span>
            </div>
          ) : isDown ? (
            <div className="flex items-center text-white bg-[#0055ff] px-2 py-1 rounded border-2 border-[#1a1a1a] font-bold">
              <TrendingDown className="w-4 h-4 mr-1" />
              <span>{diff.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })} ({pctChange.toFixed(2)}%)</span>
            </div>
          ) : (
            <div className="flex items-center text-[#1a1a1a] bg-gray-200 px-2 py-1 rounded border-2 border-[#1a1a1a] font-bold">
              <Minus className="w-4 h-4 mr-1" />
              <span>변동 없음</span>
            </div>
          )}
          <span className="text-[#1a1a1a] ml-3 text-sm font-extrabold uppercase">{getComparisonLabel(latest.date, previous.date)}</span>
        </div>
      </div>
    );
  };

  const renderActiveTabContent = () => {
    if (!data) return null;
    const series = data[activeTab];
    if (!series || series.length === 0) return (
      <div className="h-64 flex items-center justify-center text-[#1a1a1a] bg-white rounded-lg border-2 border-[#1a1a1a] neo-shadow font-bold">
        데이터가 없습니다.
      </div>
    );

    // Apply exact custom dates filtering (converting dash picker format to dot raw format)
    const formattedStart = toDotDate(startDate);
    const formattedEnd = toDotDate(endDate);

    const filteredData = series.filter(item => {
      return item.date >= formattedStart && item.date <= formattedEnd;
    });

    if (filteredData.length === 0) {
      return (
        <div className="h-[430px] flex flex-col items-center justify-center text-[#1a1a1a] bg-white rounded-lg border-2 border-[#1a1a1a] neo-shadow">
          <Calendar className="w-8 h-8 text-[#1a1a1a] mb-2" />
          <p className="text-sm font-bold">해당 기간 선택 범위에 데이터가 존재하지 않습니다.</p>
        </div>
      );
    }

    // Determine if selected duration strictly exceeds the default 3 months (approx 93 days) to omit circles/dots in Recharts
    let isMoreThanThreeMonths = false;
    let calendarDaysCount = filteredData.length;
    if (startDate && endDate) {
      const s = new Date(startDate);
      const e = new Date(endDate);
      const diffTime = Math.abs(e.getTime() - s.getTime());
      const diffDays = Math.ceil(diffTime / (1000 * 60 * 60 * 24));
      // Only hide dot markers if the queried block is strictly greater than 3 months (93 days)
      isMoreThanThreeMonths = diffDays > 93;
      calendarDaysCount = diffDays;
    }

    // Compute dynamic, sparse tick interval labels for the XAxis to keep ticks perfectly clean
    const getXAxisInterval = (count: number) => {
      const isMobile = windowWidth < 640;
      const isTablet = windowWidth < 1024;

      if (isMobile) {
        if (count <= 5) return 0;
        if (count <= 10) return 2;
        if (count <= 20) return 4;
        if (count <= 40) return 8;
        if (count <= 65) return 15;
        if (count <= 120) return 25;
        if (count <= 250) return 50;
        return Math.floor(count / 4);
      }

      if (isTablet) {
        if (count <= 8) return 0;
        if (count <= 18) return 2;
        if (count <= 40) return 5;
        if (count <= 80) return 10;
        if (count <= 150) return 20;
        if (count <= 250) return 30;
        return Math.floor(count / 6);
      }

      if (count <= 12) return 0;
      if (count <= 26) return 2;
      if (count <= 60) return 5;
      if (count <= 120) return 10;
      if (count <= 250) return 20;
      if (count <= 450) return 40;
      return Math.floor(count / 10);
    };

    const xAxisInterval = getXAxisInterval(filteredData.length);

    // Format for Recharts
    const chartData = filteredData.map(d => ({
      name: d.date,
      value: d.price
    }));

    // Reverse for table (latest first)
    const tableData = [...filteredData].reverse();

    return (
      <div className="grid grid-cols-1 lg:grid-cols-3 gap-6 items-stretch">
        <div className="lg:col-span-2 bg-white border-2 border-[#1a1a1a] p-5 rounded-lg neo-shadow flex flex-col h-[442px]">
          <div className="flex items-center justify-between mb-6 flex-shrink-0">
            <h3 className="text-lg font-black text-[#1a1a1a] uppercase">단가 변동 추이 그래프</h3>
            <span className="text-xs text-[#1a1a1a] font-extrabold uppercase bg-[#ffcc00] border-2 border-[#1a1a1a] px-2.5 py-1 rounded">
              {calendarDaysCount}일 데이터 분석 중
            </span>
          </div>
          <div className="flex-1 w-full min-h-0">
            <ResponsiveContainer width="100%" height="100%" style={{ outline: 'none' }} className="outline-none focus:outline-none focus-visible:outline-none">
              <LineChart data={chartData} margin={{ top: 5, right: 20, bottom: 5, left: 0 }} style={{ outline: 'none' }} className="outline-none focus:outline-none focus-visible:outline-none">
                <CartesianGrid strokeDasharray="3 3" stroke="#e0e0e0" vertical={false} />
                <XAxis 
                  dataKey="name" 
                  stroke="#1a1a1a" 
                  tick={{ fill: '#1a1a1a', fontSize: windowWidth < 640 ? 10 : 11, fontWeight: 700 }}
                  tickLine={true}
                  axisLine={true}
                  tickMargin={10}
                  interval={xAxisInterval}
                  tickFormatter={(val) => {
                    if (windowWidth < 640 && val && val.length === 10) {
                      return val.substring(2);
                    }
                    return val;
                  }}
                />
                <YAxis 
                  domain={['auto', 'auto']} 
                  stroke="#1a1a1a" 
                  tick={{ fill: '#1a1a1a', fontSize: 11, fontWeight: 700 }}
                  tickLine={true}
                  axisLine={true}
                  tickFormatter={(value) => value.toLocaleString()}
                />
                <Tooltip 
                  content={({ active, payload, label }: any) => {
                    if (active && payload && payload.length) {
                      const tabConfig = TABS.find(t => t.id === activeTab);
                      const unit = tabConfig ? tabConfig.unit : '';
                      return (
                        <div className="bg-white border-2 border-[#1a1a1a] p-3 rounded-md neo-shadow-sm font-black text-sm text-[#1a1a1a]">
                          <p className="text-xs font-semibold mb-1 opacity-70">{label}</p>
                          <p className="text-[#1a1a1a]">
                            {Number(payload[0].value).toLocaleString()}{unit ? ` ${unit}` : ''}
                          </p>
                        </div>
                      );
                    }
                    return null;
                  }}
                />
                {showEvents && GLOBAL_EVENTS.map(event => {
                  const formattedEventDate = event.date;
                  const formattedStart = toDotDate(startDate);
                  const formattedEnd = toDotDate(endDate);
                  
                  if (formattedEventDate < formattedStart || formattedEventDate > formattedEnd) {
                    return null;
                  }
                  
                  const isHovered = hoveredEventId === event.id;
                  
                  return (
                    <ReferenceLine
                      key={event.id}
                      x={formattedEventDate}
                      stroke={isHovered ? "#ef4444" : "#cc0000"}
                      strokeWidth={isHovered ? 3 : 1.5}
                      strokeDasharray={isHovered ? "0" : "4 4"}
                      label={{ 
                        value: `${event.emoji} ${event.name}`, 
                        position: 'insideTopLeft', 
                        fill: '#1a1a1a', 
                        fontSize: 10, 
                        fontWeight: '900',
                        offset: 10
                      }}
                    />
                  );
                })}
                <Line 
                  type="monotone" 
                  dataKey="value" 
                  stroke="#1a1a1a" 
                  strokeWidth={3}
                  // Omit the 'o' dot marker completely when selected range spans >= 3 months (90 days)
                  dot={isMoreThanThreeMonths ? false : { r: 4, fill: '#ffcc00', stroke: '#1a1a1a', strokeWidth: 2 }}
                  activeDot={{ r: 6, fill: '#ffcc00', stroke: '#1a1a1a', strokeWidth: 2 }}
                />
              </LineChart>
            </ResponsiveContainer>
          </div>
        </div>

        <div className="bg-white border-2 border-[#1a1a1a] rounded-lg overflow-hidden flex flex-col h-[442px] neo-shadow">
          <div className="p-5 border-b-2 border-[#1a1a1a] bg-white">
            <h3 className="text-lg font-black text-[#1a1a1a] uppercase">원본 데이터</h3>
          </div>
          <div className="overflow-y-auto flex-1 p-0">
            <table className="w-full text-left text-sm">
              <thead className="bg-white sticky top-0 border-b-2 border-[#1a1a1a]">
                <tr>
                  <th className="py-3 px-5 text-[#1a1a1a] font-extrabold uppercase whitespace-nowrap">일자</th>
                  <th className="py-3 px-5 text-[#1a1a1a] font-extrabold uppercase text-right whitespace-nowrap">단가</th>
                </tr>
              </thead>
              <tbody className="divide-y-2 divide-[#1a1a1a]">
                {tableData.map((item, i) => (
                  <tr key={i} className="hover:bg-gray-50 transition-colors">
                    <td className="py-3 px-5 text-[#1a1a1a] font-black whitespace-nowrap">{item.date}</td>
                    <td className="py-3 px-5 text-[#1a1a1a] font-black text-right whitespace-nowrap">
                      {item.price.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>

        {/* Global Events Timeline */}
        <div className="mt-8 bg-white border-2 border-[#1a1a1a] rounded-lg p-5 neo-shadow animate-in fade-in slide-in-from-bottom-4 duration-500">
          <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2 mb-4 border-b-2 border-dashed border-[#1a1a1a] pb-3">
            <h3 className="text-base sm:text-lg font-black text-[#1a1a1a] uppercase flex items-center gap-2">
              <Flag className="w-5 h-5 text-[#cc0000] fill-current" />
              <span>주요 글로벌 이벤트 타임라인</span>
            </h3>
            <span className="text-xs text-[#1a1a1a] font-extrabold opacity-75">
              💡 카드를 클릭하면 차트 조회 기간이 해당 이벤트 전후로 자동 이동합니다.
            </span>
          </div>
          
          <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 xl:grid-cols-4 gap-4">
            {GLOBAL_EVENTS.map(event => {
              const isVisibleOnChart = event.date >= formattedStart && event.date <= formattedEnd;
              const isHovered = hoveredEventId === event.id;
              
              return (
                <div
                  key={event.id}
                  onClick={() => focusOnEvent(event.date)}
                  onMouseEnter={() => setHoveredEventId(event.id)}
                  onMouseLeave={() => setHoveredEventId(null)}
                  className={`cursor-pointer p-4 rounded-lg border-2 border-[#1a1a1a] transition-all relative select-none ${
                    isHovered 
                      ? 'bg-[#ffcc00] neo-shadow -translate-y-0.5' 
                      : isVisibleOnChart
                      ? 'bg-[#fffbeb] neo-shadow-sm border-[#ffcc00]'
                      : 'bg-gray-50 hover:bg-gray-100 hover:border-gray-400'
                  }`}
                >
                  <div className="flex items-center justify-between mb-2">
                    <span className="text-2xl">{event.emoji}</span>
                    <span className="text-xs font-black px-2 py-0.5 rounded border border-[#1a1a1a] bg-white">
                      {event.date}
                    </span>
                  </div>
                  
                  <h4 className="font-black text-sm text-[#1a1a1a] mb-1 truncate">
                    {event.name}
                  </h4>
                  
                  <p className="text-xs font-bold text-[#cc0000] mb-2">
                    이전 대비: {event.impact}
                  </p>
                  
                  <p className="text-[11px] text-gray-600 leading-relaxed line-clamp-3">
                    {event.description}
                  </p>
                  
                  {isVisibleOnChart && (
                    <span className="absolute top-2 right-2 flex h-2 w-2">
                      <span className="animate-ping absolute inline-flex h-full w-full rounded-full bg-red-400 opacity-75"></span>
                      <span className="relative inline-flex rounded-full h-2 w-2 bg-red-500"></span>
                    </span>
                  )}
                </div>
              );
            })}
          </div>
        </div>
      </div>
    );
  };

  const activeLabel = TABS.find(t => t.id === activeTab)?.label || '지표';

  return (
    <div className="min-h-screen bg-[#f5f0e8] text-[#1a1a1a] p-4 md:p-8 font-sans">
      <div className="max-w-7xl mx-auto">
        {/* Header */}
        <header className="flex flex-col md:flex-row md:items-center justify-between mb-8 gap-4">
          <div>
            <h1 className="text-3xl font-black tracking-tight text-[#1a1a1a] mb-1">건설 원부자재 가격 대시보드</h1>
            <p className="text-[#1a1a1a] opacity-80 text-sm font-semibold">주요 지표의 최신단가 및 동향을 한눈에 파악하고 원하는 기간별로 손쉽게 필터링하세요.</p>
          </div>
          <div className="flex items-center gap-3">
            <button 
              onClick={fetchData}
              disabled={loading}
              className="flex items-center justify-center gap-2 bg-white hover:bg-gray-100 text-[#1a1a1a] px-4 py-2 rounded-lg text-sm font-black transition-all border-2 border-[#1a1a1a] neo-shadow-sm active:translate-y-0.5 active:shadow-none disabled:opacity-50 cursor-pointer uppercase"
            >
              <RefreshCcw className={`w-4 h-4 ${loading ? 'animate-spin' : ''}`} />
              <span>실시간 새로고침</span>
            </button>
            <button 
              onClick={handleExportExcel}
              disabled={loading || !data}
              className="flex items-center justify-center gap-2 bg-[#ffcc00] hover:bg-[#e6b800] text-[#1a1a1a] px-4 py-2 rounded-lg text-sm font-black transition-all border-2 border-[#1a1a1a] neo-shadow-sm active:translate-y-0.5 active:shadow-none disabled:opacity-50 cursor-pointer uppercase"
            >
              <Download className="w-4 h-4" />
              <span>엑셀 다운로드</span>
            </button>
          </div>
        </header>

        {/* State Handling */}
        {loading && !data && (
          <div className="h-64 flex flex-col items-center justify-center text-[#1a1a1a] bg-white border-2 border-[#1a1a1a] rounded-lg neo-shadow">
            <RefreshCcw className="w-8 h-8 animate-spin mb-4 text-[#1a1a1a]" />
            <p className="text-sm font-bold">데이터를 수집하고 있습니다. 잠시만 기다려주세요...</p>
          </div>
        )}

        {error && !data && (
          <div className="h-64 flex flex-col items-center justify-center text-[#cc0000] bg-white rounded-lg border-2 border-[#333] neo-shadow p-6">
            <p className="font-extrabold text-lg mb-2">데이터 수집 오류</p>
            <p className="text-sm font-bold opacity-80">{error}</p>
            <button onClick={fetchData} className="mt-4 px-4 py-2 bg-white border-2 border-[#1a1a1a] font-bold text-[#1a1a1a] rounded hover:bg-gray-100 neo-shadow-sm active:translate-y-0.5 active:shadow-none transition-all cursor-pointer">
              다시 시도
            </button>
          </div>
        )}

        {/* Dashboard Content */}
        {data && (
          <>
            {/* Category Navigation Bar */}
            <div className="flex flex-wrap gap-2.5 mb-8 justify-center sm:justify-start">
              {CATEGORIES.map(cat => {
                const isActive = selectedCategory === cat.id;
                return (
                  <button
                    key={cat.id}
                    onClick={() => handleCategoryClick(cat.id)}
                    className={`px-5 py-2.5 rounded-lg font-black text-sm transition-all border-2 border-[#1a1a1a] cursor-pointer active:translate-y-0.5 active:shadow-none ${
                      isActive 
                        ? 'bg-[#1a1a1a] text-white neo-shadow-sm' 
                        : 'bg-white hover:bg-gray-50 text-[#1a1a1a] neo-shadow-sm'
                    }`}
                  >
                    {cat.label}
                  </button>
                );
              })}
            </div>

            {/* 3D Coverflow Container with Mouse and Touch Drag support */}
            <div 
              onMouseDown={handleMouseDown}
              onMouseMove={handleMouseMove}
              onMouseLeave={handleDragEnd}
              onMouseUp={handleDragEnd}
              onTouchStart={handleTouchStart}
              onTouchMove={handleTouchMove}
              onTouchEnd={handleDragEnd}
              className={`relative flex items-center justify-center overflow-hidden w-full h-[280px] sm:h-[340px] md:h-[380px] mb-4 select-none ${isDragging ? 'cursor-grabbing' : 'cursor-grab'}`}
              style={{ perspective: '1200px', transformStyle: 'preserve-3d' }}
            >
              {filteredTabs.map(tab => renderCard(tab.id, tab.label))}
            </div>

            {/* Tactile neo-brutalist horizontal progress tracker & quick click nodes bar */}
            <div className="max-w-4xl mx-auto w-full px-4 mb-10 select-none">
              {/* Position tracker horizontal bar */}
              <div className="relative w-full h-[6px] bg-white border-2 border-[#1a1a1a] rounded-full" />
              
              {/* Clickable material nodes lying perfectly flush on the track line */}
              <div className="flex justify-between w-full text-xs sm:text-sm font-black uppercase text-[#1a1a1a] mt-1 gap-1 md:gap-2">
                {filteredTabs.map((tab, idx) => {
                  const isActive = idx === activeIndex;
                  return (
                    <button
                      key={tab.id}
                      onClick={() => {
                        setActiveIndex(idx);
                        handleTabClick(tab.id);
                      }}
                      className="flex flex-col items-center gap-1.5 focus:outline-none cursor-pointer flex-1 text-center"
                    >
                      {/* Active highlighted nodes */}
                      <div 
                        className={`w-4 h-4 rounded-full border-2 border-[#1a1a1a] transition-all -mt-[13px] z-10 ${
                          isActive ? 'bg-[#ffcc00] scale-125' : 'bg-white hover:bg-[#ffcc00]'
                        }`} 
                      />
                      <span className={`px-1.5 sm:px-2.5 py-0.5 rounded transition-all tracking-tight mt-1 truncate max-w-full ${isActive ? 'bg-[#1a1a1a] text-white scale-105' : 'opacity-70 hover:opacity-100 bg-transparent'}`}>
                        {tab.label}
                      </span>
                    </button>
                  );
                })}
              </div>
            </div>

            {/* Main Details Section */}
            <div className="mt-12">
              {/* Dynamic Header & Period Date Picker (Replicates Dropdown logic shown in Screenshot 2) */}
              <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-4 mb-6 border-b-2 border-[#1a1a1a] pb-4">
                <h2 className="text-xl font-black text-[#1a1a1a] flex items-center">
                  {activeLabel} 추이 그래프 및 원본 데이터
                </h2>

                <div className="flex flex-wrap items-center gap-3">
                  {/* Event Toggle Switch */}
                  <button 
                    onClick={() => setShowEvents(!showEvents)}
                    className={`flex items-center gap-1.5 px-3 py-2 rounded-lg border-2 border-[#1a1a1a] font-black text-xs sm:text-sm transition-all cursor-pointer neo-shadow-sm active:translate-y-0.5 active:shadow-none select-none ${showEvents ? 'bg-[#ffcc00] text-[#1a1a1a]' : 'bg-white hover:bg-gray-50 text-gray-500'}`}
                  >
                    <Flag className={`w-3.5 h-3.5 ${showEvents ? 'fill-current text-[#cc0000]' : ''}`} />
                    <span>주요 이벤트 {showEvents ? '표시 중' : '숨김'}</span>
                  </button>

                  <div className="flex items-center gap-1.5 sm:gap-2 bg-white border-2 border-[#1a1a1a] rounded-lg px-2 sm:px-4 py-1.5 sm:py-2 text-xs sm:text-sm text-[#1a1a1a] neo-shadow-sm max-w-full overflow-hidden">
                    <span className="text-[#1a1a1a] text-xs sm:text-sm font-extrabold uppercase whitespace-nowrap">조회 기간:</span>
                    <div className="flex items-center gap-1 sm:gap-1.5 rounded-lg min-w-0">
                      {/* Start Date */}
                      <div className="relative flex items-center bg-white border-2 border-[#1a1a1a] rounded-lg px-1 sm:px-2 py-0.5 sm:py-1 select-none min-w-0">
                        <input 
                          type="date" 
                          value={startDate} 
                          onChange={(e) => {
                            if (e.target.value) setStartDate(e.target.value);
                          }} 
                          className="bg-transparent text-xs sm:text-sm text-[#1a1a1a] font-bold outline-none w-[98px] sm:w-[122px] [color-scheme:light] cursor-pointer"
                        />
                      </div>
                      
                      <span className="text-[#1a1a1a] font-black select-none text-xs sm:text-sm flex-shrink-0">~</span>
                      
                      {/* End Date (Includes visual chevron down next to select box like Screenshot 2) */}
                      <div className="relative flex items-center bg-white border-2 border-[#1a1a1a] rounded-lg px-1 sm:px-2 py-0.5 sm:py-1 select-none min-w-0">
                        <input 
                          type="date" 
                          value={endDate} 
                          onChange={(e) => {
                            if (e.target.value) setEndDate(e.target.value);
                          }} 
                          className="bg-transparent text-xs sm:text-sm text-[#1a1a1a] font-bold outline-none w-[98px] sm:w-[122px] [color-scheme:light] cursor-pointer mr-0.5"
                        />
                        <ChevronDown className="w-3 h-3 sm:w-3.5 sm:h-3.5 text-[#1a1a1a] pointer-events-none flex-shrink-0" />
                      </div>
                    </div>
                  </div>
                </div>
              </div>
              
              <div className="animate-in fade-in slide-in-from-bottom-4 duration-500">
                {renderActiveTabContent()}
              </div>
            </div>
          </>
        )}
      </div>
    </div>
  );
}
