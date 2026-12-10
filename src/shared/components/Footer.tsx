import * as React from 'react';
import type { SPHttpClient } from '@microsoft/sp-http';
import { type IHoliday } from './data/holidaysMockData';
import { loadUpcomingHolidays } from './holidaysApi';
import { pickEuronextEntry, pickNasdaqEntry, type IQuoteEntry } from './stockQuotes';
import styles from './Footer.module.scss';
import starbulkIcon from './assets/footerLinks/starbulk.png';
import linkedinIcon from './assets/footerLinks/linkedin.webp';
import youtubeIcon from './assets/footerLinks/youtube.png';

export interface IFooterProps {
  companyName: string;
  /** Real quote endpoint (GetStockPrice) on the same Azure Function App as the fleet API. Tickers stay hidden when absent or unreachable — no placeholder numbers are shown. */
  stockApiUrl?: string;
  /** Optional override. By default the Euronext quote is read from the same stock API as NASDAQ (stockApiUrl) as soon as that API lists it; set this only to point Euronext at a different endpoint instead (e.g. the euronextStock proxy). Hidden when no quote is available. */
  euronextApiUrl?: string;
  /** Shifts Stay Connected/the ticker right (or left, negative) without moving the blue background — editable from the web part's property pane since the real page's exact alignment can't be verified until it's live. */
  contentOffsetX?: number;
  /** Both needed for the Public Holidays column (same SharePoint list as the standalone Public Holidays web part); the column stays hidden without them or when no holidays are upcoming. */
  spHttpClient?: SPHttpClient;
  siteUrl?: string;
}

export interface IFooterState {
  tickers: IStockTicker[];
  holidays: IHoliday[];
}

interface IFooterLink {
  label: string;
  href: string;
  icon: string;
}

const STAY_CONNECTED: IFooterLink[] = [
  { label: 'Star Bulk Website', href: 'https://www.starbulk.com/', icon: starbulkIcon },
  { label: 'Star Bulk LinkedIn', href: 'https://www.linkedin.com/company/star-bulk/posts/?feedView=all', icon: linkedinIcon },
  { label: 'Star Bulk YouTube', href: 'https://www.youtube.com/channel/UCoCJVt108j-WcdKfbxhtTiA', icon: youtubeIcon }
];

interface IStockTicker {
  symbol: string;
  changePct: string;
  price: string;
}

interface IStockApiResponse {
  data?: IQuoteEntry[];
}

// Reply shapes of the optional euronextApiUrl override: the euronextStock
// proxy (numbers as strings) or the raw InBroker feed.
interface IEuronextApiResponse {
  lastTrade?: string;
  changePercent?: string;
  'inbroker-transactions'?: { row?: { price?: number; pricePrevClosePricePDelta?: number; currCode?: string } };
}

function formatPrice(lastTrade: number, currencySymbol: string): string {
  return `${currencySymbol}${lastTrade.toFixed(2)}`;
}

function formatChangePct(pct: number): string {
  const arrow = pct >= 0 ? '↑' : '↓';
  const sign = pct >= 0 ? '+' : '';
  return `${sign}${pct.toFixed(1).replace('.', ',')}% ${arrow}`;
}

export default class Footer extends React.Component<IFooterProps, IFooterState> {
  constructor(props: IFooterProps) {
    super(props);
    this.state = { tickers: [], holidays: [] };
  }

  public componentDidMount(): void {
    this._loadHolidays().catch(() => {
      // No list access — the holidays column just stays hidden.
    });
    this._loadTickers().catch(() => {
      // Real quotes unavailable — leave tickers empty rather than show
      // placeholder numbers that would look like a working live feed.
    });
  }

  private async _loadHolidays(): Promise<void> {
    const { spHttpClient, siteUrl } = this.props;
    if (!spHttpClient || !siteUrl) {
      return;
    }
    const holidays = await loadUpcomingHolidays(spHttpClient, siteUrl);
    if (holidays.length > 0) {
      this.setState({ holidays });
    }
  }

  private async _loadTickers(): Promise<void> {
    // NASDAQ and (once the API lists it) Euronext come from the same quotes
    // response, so it's fetched once. A failure there hides both rather than
    // showing stale or placeholder numbers; the optional Euronext override
    // below is independent of it.
    const entries = await this._loadQuoteEntries().catch(() => undefined);

    const nasdaqEntry = pickNasdaqEntry(entries);
    const nasdaq: IStockTicker | undefined = nasdaqEntry && {
      symbol: 'NASDAQ:SBLK',
      changePct: formatChangePct(nasdaqEntry.changePercent as number),
      price: formatPrice(nasdaqEntry.lastTrade as number, '$')
    };

    let euronext: IStockTicker | undefined;
    if (this.props.euronextApiUrl) {
      euronext = await this._loadEuronextOverride().catch((err: unknown) => {
        // Hidden on failure like every other ticker, but leave a trace in the
        // console: a browser blocking a direct call to a feed (CORS) is
        // otherwise indistinguishable from "nothing configured".
        console.warn('[Compass Footer] Euronext quote unavailable:', err);
        return undefined;
      });
    } else {
      const entry = pickEuronextEntry(entries);
      euronext = entry && {
        symbol: 'EURONEXT:SBLK',
        changePct: formatChangePct(entry.changePercent as number),
        price: formatPrice(entry.lastTrade as number, '€')
      };
    }

    const tickers = [nasdaq, euronext].filter((t): t is IStockTicker => !!t);
    if (tickers.length > 0) {
      this.setState({ tickers });
    }
  }

  private async _loadQuoteEntries(): Promise<IQuoteEntry[] | undefined> {
    const { stockApiUrl } = this.props;
    if (!stockApiUrl) {
      return undefined;
    }

    const response = await fetch(stockApiUrl);
    if (!response.ok) {
      return undefined;
    }

    const data: IStockApiResponse = await response.json();
    return Array.isArray(data.data) ? data.data : undefined;
  }

  private async _loadEuronextOverride(): Promise<IStockTicker | undefined> {
    const { euronextApiUrl } = this.props;
    if (!euronextApiUrl) {
      return undefined;
    }

    const response = await fetch(euronextApiUrl);
    if (!response.ok) {
      return undefined;
    }

    const data: IEuronextApiResponse = await response.json();
    const row = data['inbroker-transactions']?.row;
    const lastTrade = row ? Number(row.price) : parseFloat(data.lastTrade || '');
    const changePercent = row ? Number(row.pricePrevClosePricePDelta) : parseFloat(data.changePercent || '');
    if (isNaN(lastTrade) || isNaN(changePercent)) {
      return undefined;
    }

    return { symbol: 'EURONEXT:SBLK', changePct: formatChangePct(changePercent), price: formatPrice(lastTrade, '€') };
  }

  public render(): React.ReactElement<IFooterProps> {
    const { tickers, holidays } = this.state;
    const { contentOffsetX } = this.props;

    return (
      <footer className={styles.footer}>
        <div className={styles.outer}>
        <div className={styles.inner} style={contentOffsetX ? ({ '--compass-footer-offset': `${contentOffsetX}px` } as React.CSSProperties) : undefined}>
          <div className={styles.linksGroup}>
            <div className={styles.column}>
              <span className={styles.columnLabel}>STAY CONNECTED</span>
              <div className={styles.iconRow}>
                {STAY_CONNECTED.map(item => (
                  <a
                    className={styles.iconLink}
                    key={item.label}
                    href={item.href}
                    target="_blank"
                    rel="noopener noreferrer"
                    title={item.label}
                  >
                    <img src={item.icon} alt={item.label} />
                  </a>
                ))}
              </div>
            </div>
          </div>

          <div className={styles.infoBlock}>
          {holidays.length > 0 && (
            <div className={styles.holidays}>
              <span className={styles.holidaysLabel}>PUBLIC HOLIDAYS</span>
              <div className={styles.holidayList}>
                {holidays.map(h => (
                  <div className={styles.holidayRow} key={h.date + h.label}>
                    <span className={styles.holidayDate}>{h.date}</span>
                    <span className={styles.holidayLabel}>{h.label}</span>
                  </div>
                ))}
              </div>
            </div>
          )}

          {tickers.length > 0 && (
            <div className={styles.tickers}>
              {tickers.map(t => (
                <div className={styles.tickerRow} key={t.symbol}>
                  <span className={styles.tickerSymbol}>{t.symbol}</span>
                  <span className={styles.tickerChange}>{t.changePct}</span>
                  <span className={styles.tickerPrice}>{t.price}</span>
                </div>
              ))}
            </div>
          )}
          </div>
        </div>
        </div>
      </footer>
    );
  }
}
