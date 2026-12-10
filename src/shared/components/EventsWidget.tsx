import * as React from 'react';
import { SPHttpClient, type SPHttpClientResponse } from '@microsoft/sp-http';
import styles from './EventsWidget.module.scss';
import ArrowIcon from './ArrowIcon';
import { type IEvent } from './data/eventsMockData';
import { originalImageUrl } from './newsApi';
import { EVENT_MONTHS_AHEAD, eventUrl, eventWindowEnd } from '../events/eventsApi';

export interface IEventsWidgetProps {
  spHttpClient: SPHttpClient;
  siteUrl: string;
  /** The page that shows one event (Event Image + Event Details); "Read more" opens it with ?ItemId=<event>. */
  eventPageUrl?: string;
}

export interface IEventsWidgetState {
  index: number;
  events: IEvent[];
}

// The real "Upcoming Events" widget on the live site reads from a plain
// SharePoint Events list (Title + EventDate) — this is that list's GUID,
// found in the page's own web part configuration.
const UPCOMING_EVENTS_LIST_ID = 'dd3316a0-3bc0-4d4c-acff-71851299dad7';
const PAGE_SIZE = 10;
// How long each event stays before the card moves to the next one by itself.
const AUTO_ROTATE_MS = 5000;

interface IThumbnailField {
  Description?: string;
  Url?: string;
  serverRelativeUrl?: string;
}

interface ISpEventItem {
  Id: number;
  Title: string;
  EventDate: string;
  // "Thumbnail"-type column. Classic REST has been observed returning this
  // both as a JSON-encoded blob (serverRelativeUrl, crop info, ...) and as
  // an already-parsed { Description, Url } object — handle both shapes.
  BannerUrl?: string | IThumbnailField;
}

interface ISpListItemsResponse {
  value: ISpEventItem[];
}

function parseThumbnailUrl(raw?: string | IThumbnailField): string | undefined {
  if (!raw) {
    return undefined;
  }
  if (typeof raw === 'object') {
    return raw.Url || raw.serverRelativeUrl || raw.Description || undefined;
  }
  const trimmed = raw.trim();
  if (!trimmed) {
    return undefined;
  }
  if (trimmed.charAt(0) === '{') {
    try {
      const parsed: IThumbnailField = JSON.parse(trimmed);
      return parsed.Url || parsed.serverRelativeUrl || parsed.Description || undefined;
    } catch {
      return undefined;
    }
  }
  return trimmed;
}

/**
 * The banner is often stored as SharePoint's small generated preview, which
 * looks pixelated. This gives the address of the file it was made from.
 */
function fullImageUrl(siteUrl: string, url: string | undefined): string | undefined {
  const byId = url && /getpreview\.ashx\?.*\bguidFile=([0-9a-f-]{32,36})/i.exec(url);
  return byId ? `${siteUrl}/_layouts/15/download.aspx?UniqueId=${byId[1]}` : originalImageUrl(url);
}

function pad2(n: number): string {
  return n < 10 ? `0${n}` : `${n}`;
}

function formatDisplayDate(iso: string): string {
  const d = new Date(iso);
  return `${pad2(d.getDate())}.${pad2(d.getMonth() + 1)}.${d.getFullYear()}`;
}

function initialsFor(title: string): string {
  const initials = title
    .trim()
    .split(/\s+/)
    .slice(0, 2)
    .map(w => w.charAt(0).toUpperCase())
    .join('');
  return initials || 'EV';
}

export default class EventsWidget extends React.Component<IEventsWidgetProps, IEventsWidgetState> {
  private _rotateTimer?: number;
  private _wrapRef = React.createRef<HTMLDivElement>();

  constructor(props: IEventsWidgetProps) {
    super(props);
    this.state = { index: 0, events: [] };
  }

  public componentDidMount(): void {
    this._loadEvents().catch(() => {
      // Real list couldn't be loaded — leave events empty rather than
      // show fabricated ones.
    });
  }

  public componentWillUnmount(): void {
    this._stopAutoRotate();
  }

  private async _loadEvents(): Promise<void> {
    const { spHttpClient, siteUrl } = this.props;
    const eventPage = this.props.eventPageUrl || `${siteUrl}/SitePages/Event.aspx`;
    const today = new Date().toISOString();
    const endpoint =
      `${siteUrl}/_api/web/lists(guid'${UPCOMING_EVENTS_LIST_ID}')/items` +
      `?$select=Id,Title,EventDate,BannerUrl&$filter=EventDate ge datetime'${today}' and EventDate lt datetime'${eventWindowEnd(EVENT_MONTHS_AHEAD).toISOString()}'&$orderby=EventDate asc&$top=${PAGE_SIZE}`;

    const response: SPHttpClientResponse = await spHttpClient.get(endpoint, SPHttpClient.configurations.v1);
    if (!response.ok) {
      return;
    }

    const data: ISpListItemsResponse = await response.json();
    if (!data.value || data.value.length === 0) {
      return;
    }

    const events: IEvent[] = data.value.map(item => ({
      date: formatDisplayDate(item.EventDate),
      title: item.Title,
      initials: initialsFor(item.Title),
      imageUrl: fullImageUrl(siteUrl, parseThumbnailUrl(item.BannerUrl)),
      previewUrl: parseThumbnailUrl(item.BannerUrl),
      // Opens the site's own event page (Event Image + Event Details web parts).
      url: eventUrl(eventPage, item.Id)
    }));

    this.setState({ events, index: 0 }, this._startAutoRotate);
  }

  // The full-size file couldn't be opened: use the preview SharePoint gave, or the initials.
  private _imageFailed(failed: IEvent): void {
    this.setState(prev => ({
      events: prev.events.map(e => (e === failed ? { ...e, imageUrl: e.imageUrl !== e.previewUrl ? e.previewUrl : undefined } : e))
    }));
  }

  private _stopAutoRotate(): void {
    if (this._rotateTimer !== undefined) {
      window.clearInterval(this._rotateTimer);
      this._rotateTimer = undefined;
    }
  }

  // (Re)starts the 5-second countdown. Called after the events load and after
  // every manual click, so a click is never followed by an instant jump.
  private _startAutoRotate = (): void => {
    this._stopAutoRotate();
    const reduceMotion = typeof window.matchMedia === 'function' && window.matchMedia('(prefers-reduced-motion: reduce)').matches;
    if (this.state.events.length < 2 || reduceMotion) {
      return;
    }
    this._rotateTimer = window.setInterval(() => {
      if (!document.hidden && !this._isBeingUsed()) {
        this.setState(prev => ({ index: (prev.index + 1) % prev.events.length }));
      }
    }, AUTO_ROTATE_MS);
  };

  // Asked fresh at every tick (rather than tracked from mouse/focus events, which
  // can go missing): the event someone is pointing at, or has focused, never
  // changes under them.
  private _isBeingUsed(): boolean {
    const el = this._wrapRef.current;
    return !!el && (el.matches(':hover') || el.contains(document.activeElement));
  }

  private _prev = (): void => {
    if (this.state.events.length === 0) {
      return;
    }
    this.setState(prev => ({ index: (prev.index - 1 + prev.events.length) % prev.events.length }));
    this._startAutoRotate();
  };

  private _next = (): void => {
    if (this.state.events.length === 0) {
      return;
    }
    this.setState(prev => ({ index: (prev.index + 1) % prev.events.length }));
    this._startAutoRotate();
  };

  public render(): React.ReactElement {
    const { events, index } = this.state;
    const event = events[index];
    // With only one (or zero) upcoming events, cycling always lands back on
    // the same index — the arrows would look broken rather than just idle,
    // so hide them instead of showing dead controls.
    const hasMultiple = events.length > 1;

    return (
      <div className={styles.wrap} ref={this._wrapRef}>
        {event ? (
          <div className={styles.eventCard}>
            <div className={styles.textGroup}>
              <p className={styles.eventDate}>{event.date}</p>
              <p className={styles.eventTitle}>{event.title}</p>
            </div>
            <div className={styles.mediaRow} style={hasMultiple ? undefined : { justifyContent: 'center' }}>
              {hasMultiple && (
                <button className={styles.arrowButton} onClick={this._prev} aria-label="Previous event"><ArrowIcon direction="left" /></button>
              )}
              <div className={styles.eventImage}>
                {event.imageUrl
                  ? <img key={event.imageUrl} src={event.imageUrl} alt="" onError={() => this._imageFailed(event)} />
                  : event.initials}
              </div>
              {hasMultiple && (
                <button className={styles.arrowButton} onClick={this._next} aria-label="Next event"><ArrowIcon direction="right" /></button>
              )}
            </div>
            <div className={styles.eventFooter}>
              <a className={styles.pill} href={event.url}>Read more</a>
            </div>
          </div>
        ) : (
          <div className={styles.eventCard}>
            <p className={styles.eventDate}>No upcoming events</p>
          </div>
        )}
      </div>
    );
  }
}
