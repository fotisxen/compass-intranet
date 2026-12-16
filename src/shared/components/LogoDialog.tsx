import * as React from 'react';
import styles from './LogoDialog.module.scss';
import { fileToLogoImage, type ILogoSettings } from './logoSettings';

export interface ILogoDialogProps {
  /** The logo in use now; undefined = the built-in one. */
  current?: ILogoSettings;
  /** Saves for the whole site (undefined = back to the built-in logo); rejects when it couldn't. */
  onSave: (logo: ILogoSettings | undefined) => Promise<void>;
  onClose: () => void;
}

export interface ILogoDialogState {
  image?: string;
  showName: boolean;
  saving: boolean;
  error?: string;
}

/** Owners only: pick a new header logo, or go back to the original one. */
export default class LogoDialog extends React.Component<ILogoDialogProps, ILogoDialogState> {
  private _dialog = React.createRef<HTMLDivElement>();
  private _isMounted = false;

  constructor(props: ILogoDialogProps) {
    super(props);
    this.state = { image: props.current?.image, showName: props.current ? props.current.showName : false, saving: false };
  }

  public componentDidMount(): void {
    this._isMounted = true;
    document.addEventListener('keydown', this._onKey);
    this._dialog.current?.focus();
  }

  public componentWillUnmount(): void {
    this._isMounted = false;
    document.removeEventListener('keydown', this._onKey);
  }

  private _onKey = (event: KeyboardEvent): void => {
    if (event.key === 'Escape' && !this.state.saving) {
      this.props.onClose();
    }
  };

  private _pick = (event: React.ChangeEvent<HTMLInputElement>): void => {
    const file = event.target.files?.[0];
    event.target.value = '';
    if (!file) {
      return;
    }
    this.setState({ error: undefined });
    fileToLogoImage(file)
      .then(image => this._isMounted && this.setState({ image }))
      .catch((error: Error) => this._isMounted && this.setState({ error: error.message }));
  };

  private _save(logo: ILogoSettings | undefined): void {
    this.setState({ saving: true, error: undefined });
    this.props.onSave(logo)
      .then(() => this.props.onClose())
      .catch((error: Error) => this._isMounted && this.setState({ saving: false, error: error.message || 'The logo could not be saved.' }));
  }

  public render(): React.ReactElement {
    const { current, onClose } = this.props;
    const { image, showName, saving, error } = this.state;

    return (
      <div className={styles.overlay} onMouseDown={event => event.target === event.currentTarget && !saving && onClose()}>
        <div className={styles.dialog} role="dialog" aria-modal="true" aria-label="Change logo" tabIndex={-1} ref={this._dialog}>
          <h2 className={styles.title}>Change logo</h2>
          <p className={styles.hint}>SVG or PNG with a transparent background works best. The logo changes on all pages, for everyone.</p>

          <div className={styles.preview}>
            {image ? (
              <>
                <img className={styles.previewImage} src={image} alt="New logo" />
                {showName && <span className={styles.previewName}>Compass</span>}
              </>
            ) : (
              <span className={styles.previewEmpty}>Using the original Compass logo</span>
            )}
          </div>

          <label className={styles.pick}>
            {image ? 'Choose another picture' : 'Choose a picture'}
            <input type="file" accept=".svg,.png,.jpg,.jpeg,.webp,image/svg+xml,image/png,image/jpeg,image/webp" onChange={this._pick} disabled={saving} />
          </label>

          <label className={styles.check}>
            <input type="checkbox" checked={showName} onChange={event => this.setState({ showName: event.target.checked })} disabled={!image || saving} />
            Show the word &quot;Compass&quot; next to the logo
          </label>

          {error && <div className={styles.error} role="alert">{error}</div>}

          <div className={styles.actions}>
            <button type="button" className={styles.primary} disabled={!image || saving} onClick={() => image && this._save({ image, showName })}>
              {saving ? 'Saving…' : 'Save'}
            </button>
            <button type="button" className={styles.secondary} disabled={saving} onClick={onClose}>Cancel</button>
            {current && (
              <button type="button" className={styles.reset} disabled={saving} onClick={() => this._save(undefined)}>Reset to original</button>
            )}
          </div>
        </div>
      </div>
    );
  }
}
