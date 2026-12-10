import * as React from 'react';
import styles from './PersonSpotlightCard.module.scss';
import ArrowIcon from '../../../shared/components/ArrowIcon';
import type { IPersonSpotlight } from './data/mockData';

// Same pace as the home page events card.
const AUTO_ROTATE_MS = 5000;

export interface IPersonSpotlightCardProps {
  heading: string;
  /** Welcome Aboard and Promotions show this heading at different sizes — 20px and 18px respectively at the 1440px reference width. */
  headingFontSize: number;
  background: string;
  /** Hand-authored list (see data/mockData.ts) — shown one at a time, changing by themselves or with the arrows. */
  people: IPersonSpotlight[];
}

export interface IPersonSpotlightCardState {
  index: number;
  photoFailed: boolean;
}

/**
 * Long employee names/titles must stay on one line, side by side with the
 * details column (never wrap below it), so instead of truncating or
 * wrapping, the font shrinks based on how long the text actually is.
 */
function fitFontSize(text: string, base: number, min: number, startShrinkingAt: number, pxPerChar: number): number {
  if (text.length <= startShrinkingAt) {
    return base;
  }
  const size = base - (text.length - startShrinkingAt) * pxPerChar;
  return Math.max(min, Math.round(size * 10) / 10);
}

export default class PersonSpotlightCard extends React.Component<IPersonSpotlightCardProps, IPersonSpotlightCardState> {
  private _rotateTimer?: number;
  private _cardRef = React.createRef<HTMLDivElement>();

  constructor(props: IPersonSpotlightCardProps) {
    super(props);
    this.state = { index: 0, photoFailed: false };
  }

  public componentDidMount(): void {
    this._startAutoRotate();
  }

  public componentDidUpdate(prevProps: IPersonSpotlightCardProps): void {
    // The list can change while the page is being edited.
    if (prevProps.people.length !== this.props.people.length) {
      this.setState({ index: 0, photoFailed: false });
      this._startAutoRotate();
    }
  }

  public componentWillUnmount(): void {
    this._stopAutoRotate();
  }

  private _stopAutoRotate(): void {
    if (this._rotateTimer !== undefined) {
      window.clearInterval(this._rotateTimer);
      this._rotateTimer = undefined;
    }
  }

  // (Re)starts the countdown, also after a click on an arrow, so a click is
  // never followed by an instant jump.
  private _startAutoRotate(): void {
    this._stopAutoRotate();
    const reduceMotion = typeof window.matchMedia === 'function' && window.matchMedia('(prefers-reduced-motion: reduce)').matches;
    if (this.props.people.length < 2 || reduceMotion) {
      return;
    }
    this._rotateTimer = window.setInterval(() => {
      // The person someone is pointing at, or has focused, stays.
      const el = this._cardRef.current;
      const inUse = !!el && (el.matches(':hover') || el.contains(document.activeElement));
      if (!document.hidden && !inUse) {
        this._step(1);
      }
    }, AUTO_ROTATE_MS);
  }

  private _step(by: number): void {
    const count = this.props.people.length;
    this.setState(prev => ({ index: (prev.index + by + count) % count, photoFailed: false }));
  }

  private _prev = (): void => {
    this._step(-1);
    this._startAutoRotate();
  };

  private _next = (): void => {
    this._step(1);
    this._startAutoRotate();
  };

  private _onPhotoError = (): void => {
    this.setState({ photoFailed: true });
  };

  public render(): React.ReactElement {
    const { heading, headingFontSize, background, people } = this.props;
    const { photoFailed } = this.state;
    const person = people[this.state.index];
    if (!person) {
      // Author deleted every entry via the property pane's collection editor.
      return <></>;
    }

    const titleFontSize = 15;
    const newTitleFontSize = person.newTitle ? 15 : undefined;

    return (
      <div className={styles.card} style={{ background }} ref={this._cardRef}>
        {people.length > 1 && (
          <button className={`${styles.arrowButton} ${styles.arrowLeft}`} onClick={this._prev} aria-label="Previous"><ArrowIcon direction="left" /></button>
        )}

        <p className={styles.heading} style={{ fontSize: headingFontSize }}>{heading}</p>

        {person.photoUrl && !photoFailed ? (
          <img className={styles.avatarPhoto} src={person.photoUrl} alt={person.name} onError={this._onPhotoError} />
        ) : (
          <span className={styles.avatar}>{person.initials}</span>
        )}
        <div className={styles.nameBlock}>
          <p className={styles.name}>{person.name}</p>
          <p className={styles.title} style={{ fontSize: titleFontSize }}>{person.title}</p>
          {person.newTitle && (
            <p className={styles.newTitle} style={{ fontSize: newTitleFontSize }}>→ {person.newTitle}</p>
          )}
        </div>

        <div className={styles.details}>
          {person.fields.map(f => (
            <div className={styles.field} key={f.label}>
              <span className={styles.fieldLabel}>{f.label}</span>
              <span className={styles.fieldValue} style={{ fontSize: fitFontSize(f.value, 14, 11, 12, 0.2) }}>
                {f.value}
              </span>
            </div>
          ))}
        </div>

        {people.length > 1 && (
          <button className={`${styles.arrowButton} ${styles.arrowRight}`} onClick={this._next} aria-label="Next"><ArrowIcon direction="right" /></button>
        )}
      </div>
    );
  }
}
