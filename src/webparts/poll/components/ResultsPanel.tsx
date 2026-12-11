import * as React from 'react';
import styles from './Poll.module.scss';
import type { IPoll, IPollVotes } from '../pollApi';

export interface IResultsPanelProps {
  poll: IPoll;
  votes: IPollVotes;
  /** Heading of the box; the list of all results uses the poll's question. */
  title?: string;
}

// More options than this are shown side by side, in two columns.
const ONE_COLUMN_MAX = 3;

/** One poll's results in the page. Only admins see these boxes. */
export default function ResultsPanel(props: IResultsPanelProps): React.ReactElement {
  const { poll, votes } = props;
  const most = Math.max(...votes.counts);
  const closes = poll.closes && poll.closes.toLocaleDateString('en-GB', { day: 'numeric', month: 'long', year: 'numeric' });

  const closed = !!poll.closes && poll.closes.getTime() < Date.now();

  return (
    <div className={styles.panel} role="region" aria-label={props.title || 'Poll results'}>
      <div className={styles.panelHeader}>
        <span className={styles.panelTitle}>{props.title || 'Results'}</span>
        <span className={styles.panelMeta}>
          {votes.total} {votes.total === 1 ? 'vote' : 'votes'}{closes ? ` · ${closed ? 'closed' : 'closes'} ${closes}` : ''}
        </span>
      </div>

      <div className={`${styles.tiles} ${poll.options.length > ONE_COLUMN_MAX ? styles.tilesTwo : ''}`}>
        {poll.options.map((option, i) => {
          const share = votes.total > 0 ? Math.round((votes.counts[i] / votes.total) * 100) : 0;
          const leads = most > 0 && votes.counts[i] === most;
          return (
            <div className={`${styles.tile} ${leads ? styles.tileLeading : ''}`} key={i}>
              <div className={styles.tileFill} style={{ width: `${share}%` }} />
              <span className={styles.tileLabel}>{option}</span>
              <span className={styles.tileCount}>{votes.counts[i]} {votes.counts[i] === 1 ? 'vote' : 'votes'}</span>
              <span className={styles.tileShare}>{share}%</span>
            </div>
          );
        })}
      </div>
    </div>
  );
}
