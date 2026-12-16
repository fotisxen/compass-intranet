import * as React from 'react';
import styles from './Header.module.scss';
import ArrowIcon from './ArrowIcon';
import { NAV_ITEMS, type INavItem } from './navData';
import type { ILogoSettings } from './logoSettings';
import whistleblowingIcon from './assets/footerLinks/whistleblowing.png';

export interface IHeaderProps {
  onOpenAssistant: () => void;
  /** Site's home page URL — the logo/brand links here. Defaults to '/' when omitted (standalone preview). */
  homeUrl?: string;
  /** The menu to show. Defaults to the built-in one (see navData.ts) when omitted. */
  navItems?: INavItem[];
  /** A logo chosen by an owner; the built-in one is shown without it. */
  logo?: ILogoSettings;
  /** Given only to owners: shows the "Change logo" button. */
  onEditLogo?: () => void;
}

export interface IHeaderState {
  openItem?: string;
  /** Phone layout: whether the burger menu panel is open. */
  mobileOpen?: boolean;
  /** Phone layout: which section of the burger menu is expanded. */
  mobileSection?: string;
  /** A chosen logo that failed to draw; the built-in one takes its place. */
  brokenLogo?: string;
}

export default class Header extends React.Component<IHeaderProps, IHeaderState> {
  private _closeTimeout?: number;

  constructor(props: IHeaderProps) {
    super(props);
    this.state = {};
  }

  public componentWillUnmount(): void {
    if (this._closeTimeout) {
      window.clearTimeout(this._closeTimeout);
    }
  }

  private _open = (label: string): void => {
    if (this._closeTimeout) {
      window.clearTimeout(this._closeTimeout);
      this._closeTimeout = undefined;
    }
    this.setState({ openItem: label });
  };

  // Closing on a short delay (instead of immediately) tolerates the brief
  // moment the cursor is between the nav link and the dropdown panel —
  // without it, fast or slightly-off-course mouse movement closes the menu
  // before the pointer ever reaches it.
  private _scheduleClose = (): void => {
    this._closeTimeout = window.setTimeout(() => {
      this.setState({ openItem: undefined });
    }, 200);
  };

  private _toggle = (label: string): void => {
    this.setState(prev => ({ openItem: prev.openItem === label ? undefined : label }));
  };

  private _toggleMobile = (): void => {
    this.setState(prev => ({ mobileOpen: !prev.mobileOpen, mobileSection: undefined }));
  };

  private _toggleMobileSection = (label: string): void => {
    this.setState(prev => ({ mobileSection: prev.mobileSection === label ? undefined : label }));
  };

  private _renderBrand(): React.ReactElement {
    const { homeUrl, onEditLogo } = this.props;
    const logo = this.props.logo && this.props.logo.image !== this.state.brokenLogo ? this.props.logo : undefined;
    const brand = (
      <a className={styles.brand} href={homeUrl || '/'} aria-label="Compass home">
        {logo ? (
          <img className={styles.brandLogo} src={logo.image} alt="" onError={() => this.setState({ brokenLogo: logo.image })} />
        ) : (
          <svg className={styles.brandMark} width="24" height="23" viewBox="0 0 24 23" fill="none" aria-hidden="true">
            <path d="M4 23H0V0H24L19.1111 9.11321H16.8889L12.8889 1.30189L9.33333 9.11321H1.33333L7.55556 15.6226L4 23Z" fill="#be002b" />
          </svg>
        )}
        {(!logo || logo.showName) && <span className={styles.brandName}>Compass</span>}
      </a>
    );
    if (!onEditLogo) {
      return brand;
    }
    return (
      <div className={styles.brandWrap}>
        {brand}
        <button type="button" className={styles.editLogo} onClick={onEditLogo} aria-label="Change logo" title="Change logo (only site owners see this)">
          <svg viewBox="0 0 16 16" width="12" height="12" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true">
            <path d="M11 2.5l2.5 2.5L5.5 13H3v-2.5L11 2.5z" />
          </svg>
        </button>
      </div>
    );
  }

  public render(): React.ReactElement<IHeaderProps> {
    const { openItem, mobileOpen, mobileSection } = this.state;
    const navItems = this.props.navItems || NAV_ITEMS;

    return (
      <header className={styles.header}>
        <div className={styles.bar}>
          {this._renderBrand()}

          <ul className={styles.nav}>
            {navItems.map(item => (
              <li
                key={item.label}
                className={styles.navItem}
                onMouseEnter={() => item.columns && this._open(item.label)}
                onMouseLeave={() => item.columns && this._scheduleClose()}
              >
                {item.columns ? (
                  <a
                    href="#"
                    className={`${styles.navLink} ${openItem === item.label ? styles.navLinkActive : ''}`}
                    onClick={e => {
                      e.preventDefault();
                      this._toggle(item.label);
                    }}
                  >
                    {item.label}
                  </a>
                ) : (
                  <a href={item.href || '#'} className={styles.navLink}>
                    {item.label}
                  </a>
                )}

                {item.columns && openItem === item.label && (
                  <div className={styles.dropdown}>
                    <div className={styles.dropdownInner}>
                      {item.columns.map((column, columnIndex) => (
                        <div className={styles.dropdownColumn} key={columnIndex}>
                          {column.map((group, groupIndex) => (
                            <div className={styles.dropdownGroup} key={groupIndex}>
                              {group.heading && (
                                group.headingHref ? (
                                  <a href={group.headingHref} className={styles.dropdownHeading}>
                                    {group.heading}
                                  </a>
                                ) : (
                                  <div className={styles.dropdownHeading}>{group.heading}</div>
                                )
                              )}
                              {group.items.map(link => (
                                <a
                                  key={link.label}
                                  href={link.href}
                                  className={styles.dropdownLink}
                                >
                                  {link.label}
                                </a>
                              ))}
                            </div>
                          ))}
                        </div>
                      ))}
                    </div>
                  </div>
                )}
              </li>
            ))}
          </ul>

          <div className={styles.actions}>
            <a className={styles.whistle} href="https://whistleblowersoftware.com/secure/Starbulk" target="_blank" rel="noopener noreferrer" title="Whistleblowing Software">
              <span className={styles.whistleLabel}>Whistleblowing</span>
              <img className={styles.whistleIcon} src={whistleblowingIcon} alt="Whistleblowing" />
            </a>

            <button type="button" className={styles.assistant} onClick={this.props.onOpenAssistant}>
              <span className={styles.assistantLabel}>Ask Your AI Assistant</span>
              <span className={styles.assistantSubmit} aria-hidden="true"><ArrowIcon direction="right" /></span>
            </button>
          </div>

          <button
            type="button"
            className={styles.burger}
            onClick={this._toggleMobile}
            aria-label={mobileOpen ? 'Close menu' : 'Open menu'}
            aria-expanded={!!mobileOpen}
          >
            <span className={`${styles.burgerLine} ${mobileOpen ? styles.burgerLineTop : ''}`} />
            <span className={`${styles.burgerLine} ${mobileOpen ? styles.burgerLineMiddle : ''}`} />
            <span className={`${styles.burgerLine} ${mobileOpen ? styles.burgerLineBottom : ''}`} />
          </button>
        </div>

        {mobileOpen && (
          <nav className={styles.mobilePanel} aria-label="Main menu">
            {navItems.map(item => (
              <div className={styles.mobileItem} key={item.label}>
                {item.columns ? (
                  <>
                    <button
                      type="button"
                      className={styles.mobileSectionButton}
                      onClick={() => this._toggleMobileSection(item.label)}
                      aria-expanded={mobileSection === item.label}
                    >
                      <span>{item.label}</span>
                      <span className={`${styles.mobileChevron} ${mobileSection === item.label ? styles.mobileChevronOpen : ''}`} aria-hidden="true">›</span>
                    </button>
                    {mobileSection === item.label && (
                      <div className={styles.mobileSectionBody}>
                        {item.columns.map(column => column.map((group, groupIndex) => (
                          <div className={styles.mobileGroup} key={`${group.heading || ''}-${groupIndex}`}>
                            {group.heading && (
                              group.headingHref ? (
                                <a href={group.headingHref} className={styles.mobileGroupHeading}>{group.heading}</a>
                              ) : (
                                <div className={styles.mobileGroupHeading}>{group.heading}</div>
                              )
                            )}
                            {group.items.map(link => (
                              <a key={link.label} href={link.href} className={styles.mobileLink}>{link.label}</a>
                            ))}
                          </div>
                        )))}
                      </div>
                    )}
                  </>
                ) : (
                  <a href={item.href || '#'} className={styles.mobileSectionLink}>{item.label}</a>
                )}
              </div>
            ))}
          </nav>
        )}
      </header>
    );
  }
}
