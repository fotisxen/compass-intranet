import * as React from 'react';
import type { SPHttpClient } from '@microsoft/sp-http';
import styles from './Poll.module.scss';
import ResultsPanel from './ResultsPanel';
import { loadAllResults, type IPollResult } from '../pollApi';

export interface IPollHistoryProps {
  spHttpClient: SPHttpClient;
  siteUrl: string;
  /** The poll that is open now; it is listed first, marked "Current". */
  currentPollId?: number;
}

export interface IPollHistoryState {
  open: boolean;
  loading: boolean;
  failed: boolean;
  polls?: IPollResult[];
}

/** One button, for admins only: the current and earlier polls with their results, under it. */
export default class PollHistory extends React.Component<IPollHistoryProps, IPollHistoryState> {
  private _isMounted = false;

  constructor(props: IPollHistoryProps) {
    super(props);
    this.state = { open: false, loading: false, failed: false };
  }

  public componentDidMount(): void {
    this._isMounted = true;
  }

  public componentWillUnmount(): void {
    this._isMounted = false;
  }

  private _toggle = (): void => {
    const { open } = this.state;
    this.setState({ open: !open });
    if (open) {
      return;
    }
    // Read afresh every time it is opened.
    const { spHttpClient, siteUrl, currentPollId } = this.props;
    this.setState({ loading: true, failed: false });
    loadAllResults(spHttpClient, siteUrl, currentPollId)
      .then(polls => {
        if (this._isMounted) {
          this.setState({ loading: false, polls });
        }
      })
      .catch((error: unknown) => {
        console.warn('[Compass Poll] The poll results could not be loaded:', error);
        if (this._isMounted) {
          this.setState({ loading: false, failed: true });
        }
      });
  };

  public render(): React.ReactElement {
    const { open, loading, failed, polls } = this.state;

    return (
      <div className={styles.history}>
        <button type="button" className={styles.historyButton} onClick={this._toggle} aria-expanded={open} title="Only site editors see this">
          {open ? 'Hide poll results' : 'Poll results'}
        </button>
        {open && (
          <>
            {loading && !polls && <div className={styles.historyNote}>Loading…</div>}
            {failed && <div className={styles.historyNote} role="alert">The results could not be loaded. Please try again.</div>}
            {!loading && !failed && polls && polls.length === 0 && <div className={styles.historyNote}>There are no polls yet.</div>}
            {!failed && polls && polls.length > 0 && (
              // scrolls inside itself, so many polls don't stretch the page
              <div className={styles.historyList} role="group" aria-label="Poll results" tabIndex={0}>
                {polls.map(item => <ResultsPanel key={item.poll.id} title={item.poll.id === this.props.currentPollId ? `Current · ${item.poll.question}` : item.poll.question} poll={item.poll} votes={item.votes} />)}
              </div>
            )}
          </>
        )}
      </div>
    );
  }
}
