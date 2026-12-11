import * as React from 'react';
import type { SPHttpClient } from '@microsoft/sp-http';
import styles from './Poll.module.scss';
import VoteModal from './VoteModal';
import ResultsPanel from './ResultsPanel';
import PollHistory from './PollHistory';
import { ensureInterFont } from '../../../shared/components/ensureFonts';
import { castVote, getCurrentUserId, loadActivePoll, loadVotes, setUpPollLists, POLLS_LIST_TITLE, type IPoll, type IPollVotes } from '../pollApi';

export interface IPollProps {
  spHttpClient: SPHttpClient;
  siteUrl: string;
  isEditMode: boolean;
  /** Whether the current user may create the lists and add polls. */
  canManageLists: boolean;
}

export interface IPollState {
  loaded: boolean;
  missing: boolean;
  poll?: IPoll;
  votes?: IPollVotes;
  open: boolean;
  settingUp: boolean;
  setupError?: string;
}

export default class Poll extends React.Component<IPollProps, IPollState> {
  private _userId = 0;
  private _isMounted = false;

  constructor(props: IPollProps) {
    super(props);
    this.state = { loaded: false, missing: false, open: false, settingUp: false };
  }

  public componentDidMount(): void {
    this._isMounted = true;
    ensureInterFont();
    this._reload();
  }

  public componentDidUpdate(prev: IPollProps): void {
    // The owner may have added or changed a poll meanwhile.
    if (prev.isEditMode !== this.props.isEditMode) {
      this._reload();
    }
  }

  public componentWillUnmount(): void {
    this._isMounted = false;
  }

  private _reload(): void {
    this._load().catch((error: unknown) => {
      // Nothing is shown to visitors when the poll can't be read.
      console.warn('[Compass Poll] The poll could not be loaded:', error);
      if (this._isMounted) {
        this.setState({ loaded: true, poll: undefined, votes: undefined });
      }
    });
  }

  private async _load(): Promise<void> {
    const { spHttpClient, siteUrl } = this.props;
    const poll = await loadActivePoll(spHttpClient, siteUrl);
    let votes: IPollVotes | undefined;
    if (poll && poll !== 'missing') {
      this._userId = await getCurrentUserId(spHttpClient, siteUrl);
      votes = await loadVotes(spHttpClient, siteUrl, poll, this._userId);
    }
    if (this._isMounted) {
      this.setState({ loaded: true, missing: poll === 'missing', poll: poll === 'missing' ? undefined : poll, votes });
    }
  }

  private _vote = async (choice: number): Promise<void> => {
    const { spHttpClient, siteUrl } = this.props;
    const poll = this.state.poll as IPoll;
    let failure: unknown;
    await castVote(spHttpClient, siteUrl, poll, this._userId, choice).catch((error: unknown) => {
      failure = error;
    });
    const votes = await loadVotes(spHttpClient, siteUrl, poll, this._userId);
    // A refused second vote (e.g. already voted in another tab) simply shows as voted.
    if (votes.mine === undefined) {
      throw failure || new Error('The vote was not saved');
    }
    if (this._isMounted) {
      this.setState({ votes });
    }
  };

  private _open = (): void => {
    this.setState({ open: true });
    // Fresh counts for the results.
    const { spHttpClient, siteUrl } = this.props;
    const { poll } = this.state;
    if (poll) {
      loadVotes(spHttpClient, siteUrl, poll, this._userId)
        .then(votes => this._isMounted && this.setState({ votes }))
        .catch(() => {
          // Keep the counts already loaded.
        });
    }
  };

  private _close = (): void => {
    this.setState({ open: false });
  };

  private _setUp = (): void => {
    this.setState({ settingUp: true, setupError: undefined });
    setUpPollLists(this.props.spHttpClient, this.props.siteUrl)
      .then(() => {
        if (this._isMounted) {
          this.setState({ settingUp: false });
          this._reload();
        }
      })
      .catch((error: Error) => {
        if (this._isMounted) {
          this.setState({ settingUp: false, setupError: error.message });
        }
      });
  };

  // What the page editor sees under the bar; visitors never do.
  private _renderEditorNote(): React.ReactElement {
    const { siteUrl, canManageLists } = this.props;
    const { missing, poll, settingUp, setupError } = this.state;
    const listUrl = `${siteUrl}/Lists/${encodeURIComponent(POLLS_LIST_TITLE)}`;

    if (missing) {
      return (
        <div className={styles.editorNote}>
          <strong>Compass Poll</strong> is not set up on this site yet.
          {canManageLists ? (
            <button type="button" className={styles.setupButton} onClick={this._setUp} disabled={settingUp}>
              {settingUp ? 'Setting up…' : 'Set up the poll lists'}
            </button>
          ) : ' A site owner needs to set it up.'}
          {setupError && <div className={styles.error}>{setupError}</div>}
        </div>
      );
    }

    return (
      <div className={styles.editorNote}>
        {!poll && <><strong>No open poll</strong> — visitors see nothing here. </>}
        <a href={`${listUrl}/NewForm.aspx`} target="_blank" rel="noopener noreferrer">Add a new poll</a>
        {' · '}
        <a href={`${listUrl}/AllItems.aspx`} target="_blank" rel="noopener noreferrer">Manage polls</a>
        {' — reload the page afterwards.'}
      </div>
    );
  }

  public render(): React.ReactElement {
    const { isEditMode, canManageLists, spHttpClient, siteUrl } = this.props;
    const { loaded, missing, poll, votes, open } = this.state;
    const voted = !!votes && votes.mine !== undefined;
    // Once someone has voted on a poll with no results to show, there is nothing left for them to do.
    const showBar = !!poll && !!votes && (!voted || poll.showResults || open || isEditMode);

    // Admins can always reach the earlier polls, even when none is open now.
    const showHistory = canManageLists && !missing;

    if (!loaded || (!showBar && !isEditMode && !showHistory)) {
      return <></>;
    }

    return (
      <div className={styles.page}>
        <div className={styles.main}>
          {showBar && poll && (
            <div className={styles.bar}>
              <span className={styles.barKicker}>Poll</span>
              <span className={styles.barQuestion}>{poll.question}</span>
              <button type="button" className={styles.barButton} onClick={this._open}>
                {voted ? (poll.showResults ? 'Results' : 'Voted') : 'Vote'}
              </button>
            </div>
          )}
          {isEditMode && poll && votes && <ResultsPanel poll={poll} votes={votes} />}
          {isEditMode && this._renderEditorNote()}
          {showHistory && <PollHistory spHttpClient={spHttpClient} siteUrl={siteUrl} currentPollId={poll?.id} />}
        </div>
        {open && poll && votes && <VoteModal key={poll.id} poll={poll} votes={votes} onVote={this._vote} onClose={this._close} />}
      </div>
    );
  }
}
