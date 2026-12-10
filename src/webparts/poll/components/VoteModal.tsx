import * as React from 'react';
import * as ReactDom from 'react-dom';
import styles from './Poll.module.scss';
import type { IPoll, IPollVotes } from '../pollApi';

export interface IVoteModalProps {
  poll: IPoll;
  votes: IPollVotes;
  /** Saves the vote; rejects when it couldn't be saved. */
  onVote: (choice: number) => Promise<void>;
  onClose: () => void;
}

export interface IVoteModalState {
  selected?: number;
  saving: boolean;
  failed: boolean;
}

// Up to this many options sit in one column; more are split into two.
const ONE_COLUMN_MAX = 3;

function letter(index: number): string {
  return String.fromCharCode(65 + (index % 26));
}

export default class VoteModal extends React.Component<IVoteModalProps, IVoteModalState> {
  private _dialog = React.createRef<HTMLDivElement>();
  private _opener: Element | undefined;
  private _isMounted = false;

  constructor(props: IVoteModalProps) {
    super(props);
    this.state = { saving: false, failed: false };
  }

  public componentDidMount(): void {
    this._isMounted = true;
    this._opener = document.activeElement || undefined;
    document.addEventListener('keydown', this._onKey);
    this._dialog.current?.focus();
  }

  public componentWillUnmount(): void {
    this._isMounted = false;
    document.removeEventListener('keydown', this._onKey);
    (this._opener as HTMLElement | undefined)?.focus?.();
  }

  // Escape closes; Tab stays inside the dialog while it is open.
  private _onKey = (event: KeyboardEvent): void => {
    if (event.key === 'Escape') {
      this.props.onClose();
      return;
    }
    const dialog = this._dialog.current;
    if (event.key !== 'Tab' || !dialog) {
      return;
    }
    const items = Array.prototype.slice.call(dialog.querySelectorAll('button:not([disabled]), input:not([disabled])')) as HTMLElement[];
    if (items.length === 0) {
      return;
    }
    const first = items[0];
    const last = items[items.length - 1];
    const inside = dialog.contains(document.activeElement) && document.activeElement !== dialog;
    if (event.shiftKey && (!inside || document.activeElement === first)) {
      event.preventDefault();
      last.focus();
    } else if (!event.shiftKey && (!inside || document.activeElement === last)) {
      event.preventDefault();
      first.focus();
    }
  };

  private _submit = (): void => {
    const { selected, saving } = this.state;
    if (selected === undefined || saving) {
      return;
    }
    this.setState({ saving: true, failed: false });
    this.props.onVote(selected)
      .then(() => {
        if (this._isMounted) {
          this.setState({ saving: false });
        }
      })
      .catch((error: unknown) => {
        console.warn('[Compass Poll] The vote could not be saved:', error);
        if (this._isMounted) {
          this.setState({ saving: false, failed: true });
        }
      });
  };

  private _renderOptions(): React.ReactElement {
    const { poll } = this.props;
    const { selected, saving } = this.state;
    const perColumn = poll.options.length > ONE_COLUMN_MAX ? Math.ceil(poll.options.length / 2) : poll.options.length;
    const columns: number[][] = [];
    poll.options.forEach((_, i) => {
      if (i % perColumn === 0) {
        columns.push([]);
      }
      columns[columns.length - 1].push(i);
    });

    return (
      <div className={styles.body} role="radiogroup" aria-label={poll.question}>
        {columns.map(column => (
          <div className={styles.options} key={column[0]}>
            {column.map(i => (
              <label className={styles.option} key={i}>
                <span className={styles.optionIndex}>{letter(i)}</span>
                <span className={styles.optionLabel}>{poll.options[i]}</span>
                <input
                  type="radio"
                  className={styles.radio}
                  name={`compass-poll-${poll.id}`}
                  checked={selected === i}
                  disabled={saving}
                  onChange={() => this.setState({ selected: i, failed: false })}
                />
              </label>
            ))}
          </div>
        ))}
      </div>
    );
  }

  private _renderResults(): React.ReactElement {
    const { poll, votes } = this.props;
    return (
      <div className={styles.results}>
        {poll.options.map((option, i) => {
          const share = votes.total > 0 ? Math.round((votes.counts[i] / votes.total) * 100) : 0;
          return (
            <div className={styles.result} key={i}>
              <div className={styles.resultRow}>
                <span className={styles.optionIndex}>{letter(i)}</span>
                <span className={styles.resultLabel}>
                  {option}
                  {votes.mine === i && <span className={styles.yourVote}>your vote</span>}
                </span>
                <span className={styles.resultCount}>{votes.counts[i]} {votes.counts[i] === 1 ? 'vote' : 'votes'} · {share}%</span>
              </div>
              <div className={styles.barTrack}><div className={styles.barFill} style={{ width: `${share}%` }} /></div>
            </div>
          );
        })}
        <div className={styles.total}>{votes.total} {votes.total === 1 ? 'person has' : 'people have'} voted so far.</div>
      </div>
    );
  }

  public render(): React.ReactPortal {
    const { poll, votes, onClose } = this.props;
    const { selected, saving, failed } = this.state;
    const voted = votes.mine !== undefined;
    const closes = poll.closes && poll.closes.toLocaleDateString('en-GB', { day: 'numeric', month: 'long', year: 'numeric' });

    return ReactDom.createPortal(
      <div
        className={styles.overlay}
        // a click on the blurred page around the dialog closes it
        onMouseDown={event => event.target === event.currentTarget && onClose()}
      >
        <div className={styles.modal} role="dialog" aria-modal="true" aria-label={poll.question} tabIndex={-1} ref={this._dialog}>
          <div className={styles.modalHeader}>
            <div>
              <div className={styles.eyebrow}>{voted ? 'Poll' : 'New poll'}</div>
              {closes && <div className={styles.closesText}>closes {closes}</div>}
            </div>
            <button type="button" className={styles.close} onClick={onClose} aria-label="Close">×</button>
          </div>

          <h2 className={styles.modalQuestion}>{poll.question}</h2>
          {poll.description && <p className={styles.description}>{poll.description}</p>}

          {!voted && this._renderOptions()}
          {voted && poll.showResults && this._renderResults()}
          {voted && !poll.showResults && <p className={styles.thanks} role="status">Thank you for your vote!</p>}

          {failed && <div className={styles.error} role="alert">Your vote could not be saved. Please try again.</div>}

          <div className={styles.actions}>
            {voted ? (
              <button type="button" className={styles.primaryPill} onClick={onClose}>Close</button>
            ) : (
              <>
                <button type="button" className={styles.primaryPill} onClick={this._submit} disabled={selected === undefined || saving}>
                  {saving ? 'Sending…' : 'Submit vote'}
                </button>
                <button type="button" className={styles.outlinePill} onClick={onClose}>Not now</button>
              </>
            )}
          </div>
        </div>
      </div>,
      document.body
    );
  }
}
