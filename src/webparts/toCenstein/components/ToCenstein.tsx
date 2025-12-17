/**
 * ToCenstein.tsx
 * ----------------
 * SPFx/React web part that builds a Table of Contents (TOC) from H2/H3/H4 headings on the page.
 */

import * as React from 'react';
import { WebPartTitle } from "@pnp/spfx-controls-react/lib/WebPartTitle";
import { DisplayMode } from '@microsoft/sp-core-library';

import styles from './ToCenstein.module.scss';
import { IToCensteinProps } from './IToCensteinProps';

/** Internal node used to build the hierarchical TOC tree */
interface Link {
  element: HTMLElement | undefined;
  childNodes: Link[];
  parent: Link | undefined;
}

/** Component state: current active heading id for highlighting */
interface ToCState {
  activeId?: string;
}

export default class ToCenstein extends React.Component<IToCensteinProps, ToCState> {
  private static readonly DEBUG = true;
  private static readonly POLL_MS = 1000;
  private static h2Tag = "h2";
  private static h3Tag = "h3";
  private static h4Tag = "h4";

  private intervalId: number | undefined;
  private lastSignature: string = "";
  private io?: IntersectionObserver;

  private wrapperRef = React.createRef<HTMLElement>();
  private panelRef = React.createRef<HTMLDivElement>();

  // DEBUG note за визуализация в панела (само в Edit + DEBUG)


  public state: ToCState = {};

  // =============== LOGGING ===============
  private log(...args: unknown[]): void {
    if (ToCenstein.DEBUG) {
      console.info('[ToCenstein]', ...args);
    }
  }

  // =============== HELPERS ===============

  /** Root на основното съдържание (избягва preview DOM в Edit mode) */
  private getContentRoot(): Element | null {
    return (
      document.querySelector('.od-Layout-main') ||
      document.querySelector('[data-automation-id="CanvasLayout"]') ||
      document.querySelector('.CanvasZone') ||
      document.querySelector('main')
    );
  }

  /** Query & cast NodeList into HTMLElement[] (safe for empty selector), ограничено до content root */
  private getHtmlElements(querySelector: string): HTMLElement[] {
    if (!querySelector) return [];
    const root: Element | null = this.getContentRoot();
    const elements: NodeListOf<Element> = (root ? root.querySelectorAll(querySelector) : document.querySelectorAll(querySelector));
    const htmlElements: HTMLElement[] = [];
    for (let i = 0; i < elements.length; i++) htmlElements.push(elements[i] as HTMLElement);
    return htmlElements;
  }

  /** Compose a query selector based on current props (H2/H3/H4 toggles) */
  private getQuerySelector(props: IToCensteinProps): string {
    const queryParts: string[] = [];
    if (props.showHeading2) queryParts.push(ToCenstein.h2Tag);
    if (props.showHeading3) queryParts.push(ToCenstein.h3Tag);
    if (props.showHeading4) queryParts.push(ToCenstein.h4Tag);
    return queryParts.join(',');
  }

  /** Filter: ignore empty headings */
  private filterEmpty = (el: HTMLElement): boolean => el.innerText.trim() !== '';

  /** Filter: ignore headings that live inside <aside> */
  private filterAside = (el: HTMLElement): boolean => {
    let p: HTMLElement | null = el.parentElement;
    while (p) {
      if (p.tagName.toLowerCase() === 'aside') return false;
      p = p.parentElement;
    }
    return true;
  };

  /** Filter: игнорирай preview/ghosted DOM-ове в Edit mode */
  private filterPreview = (el: HTMLElement): boolean => {
    return !el.closest(
      '[data-automationid="CanvasLayoutPreview"], ' +
      '[data-automation-id="CanvasLayoutPreview"], ' +
      '[aria-hidden="true"], ' +
      '[data-sp-ghosted="true"]'
    );
  };

  /** In Edit mode: drop every second header (1-based even indices) + лог/бейдж */
  private dropEverySecondInEdit = (arr: HTMLElement[]): HTMLElement[] => {
    if (this.props.displayMode === DisplayMode.Edit) {
      const filtered: HTMLElement[] = arr.filter((_, i) => i % 2 === 0);
      const note = `Edit dedup → original=${arr.length} kept=${filtered.length}`;
      this.log(note);
      console.info('[ToCenstein]', note);
      return filtered;
    }
    return arr;
  };

  /** Builds a hierarchical list of links from a flat array of heading elements. */
  private getLinks(headers: HTMLElement[]): Link[] {
    const root: Link = { childNodes: [], parent: undefined, element: undefined };
    let prevLink: Link | null = null;

    for (let i = 0; i < headers.length; i++) {
      const header = headers[i];
      const link: Link = { childNodes: [], parent: undefined, element: header };

      if (i === 0) {
        link.parent = root;
        root.childNodes.push(link);
      } else {
        const prevHeader = headers[i - 1];
        const compare = this.getHeaderWeight(header.tagName) - this.getHeaderWeight(prevHeader.tagName);

        if (compare === 0) {
          // same level → same parent
          link.parent = prevLink!.parent;
          prevLink!.parent!.childNodes.push(link);
        } else if (compare < 0) {
          // current tag higher level (e.g. H2 vs H3/H4) → bubble up
          let targetParent: Link = prevLink!.parent!;
          while ((targetParent !== root) && (this.getHeaderWeight(header.tagName) <= this.getHeaderWeight(targetParent.element!.tagName))) {
            targetParent = targetParent.parent!;
          }
          link.parent = targetParent;
          targetParent.childNodes.push(link);
        } else {
          // current is deeper (e.g. H4 under H3) → child of prevLink
          link.parent = prevLink!;
          prevLink!.childNodes.push(link);
        }
      }
      prevLink = link;
    }
    return root.childNodes;
  }

  private getHeaderWeight(tag: string): number {
    switch (tag.toLowerCase()) {
      case 'h2': return 2;
      case 'h3': return 3;
      case 'h4': return 4;
      default: return 99;
    }
  }

  /** Returns a click handler that smooth-scrolls to the target heading */
  private scrollToHeader(target: HTMLElement): (e: React.MouseEvent<HTMLAnchorElement>) => void {
    return (e: React.MouseEvent<HTMLAnchorElement>): void => {
      e.preventDefault();
      document.location.hash = target.id;
      target.scrollIntoView({ behavior: 'smooth', block: 'start', inline: 'nearest' });
    };
  }

  /** Render a nested <ul> tree from the Link[] structure */
  private renderLinks(links: Link[]): JSX.Element[] {
    return links.map((link, index) => {
      const tag = link.element!.tagName.toLowerCase();
      const isCurrent: boolean = !!this.state.activeId && link.element!.id === this.state.activeId;

      return (
        <li key={index} className={tag === 'h2' ? styles.tocH2 : undefined}>
          <a
            onClick={this.scrollToHeader(link.element!)}
            href={'#' + link.element!.id}
            className={`${styles.tocItem} ${isCurrent ? styles.current : ''}`}
          >
            {link.element!.innerText}
          </a>
          {link.childNodes.length > 0 ? (
            <ul className={styles.tocList}>{this.renderLinks(link.childNodes)}</ul>
          ) : ''}
        </li>
      );
    });
  }

  // =============== OBSERVER / SIGNATURE ===============

  /** Attaches an IntersectionObserver to currently rendered headings. */
  private attachActiveObserver(): void {
    if (this.io) this.io.disconnect();

    const qs: string = this.getQuerySelector(this.props);
    const headers: HTMLElement[] = this.dropEverySecondInEdit(
      this.getHtmlElements(qs).filter(this.filterEmpty).filter(this.filterAside).filter(this.filterPreview)
    );

    if (headers.length === 0) return;

    this.io = new IntersectionObserver((entries: IntersectionObserverEntry[]): void => {
      let best: IntersectionObserverEntry | null = null;
      for (const e of entries) {
        if (e.isIntersecting && (!best || e.intersectionRatio > best.intersectionRatio)) {
          best = e;
        }
      }
      if (best) {
        const id = (best.target as HTMLElement).id;
        if (id && id !== this.state.activeId) {
          this.setState({ activeId: id });
        }
      }
    }, {
      root: null,
      rootMargin: '0px 0px -60% 0px',
      threshold: [0, 0.25, 0.5, 0.75, 1]
    });

    headers.forEach((h: HTMLElement): void => this.io!.observe(h));
  }

  /** Computes a “signature” string for the current headings set. */
  private computeSignature(): string {
    const qs: string = this.getQuerySelector(this.props);
    const headers: HTMLElement[] = this.dropEverySecondInEdit(
      this.getHtmlElements(qs).filter(this.filterEmpty).filter(this.filterAside).filter(this.filterPreview)
    );
    return headers.map((h: HTMLElement): string => `${h.id || ''}|${h.innerText.trim()}|${h.offsetTop}`).join('||');
  }

  /** Poll handler: only re-render if signature changed */
  private checkForActualChanges = (): void => {
    const sig: string = this.computeSignature();
    if (sig !== this.lastSignature) {
      this.log('change detected → rerender');
      this.lastSignature = sig;
      this.setState({});
      this.attachActiveObserver();
      this.applySectionGeometry();
    }
  };

  /** Start polling in EDIT mode; stop in READ mode */
  private startPollingIfEdit(): void {
    if (this.props.displayMode === DisplayMode.Edit) {
      if (!this.intervalId) {
        this.intervalId = window.setInterval(this.checkForActualChanges, ToCenstein.POLL_MS);
        this.log(`polling STARTED (every ${ToCenstein.POLL_MS}ms)`);
      }
    } else {
      this.stopPolling();
    }
  }

  /** Stop polling (if running) */
  private stopPolling(): void {
    if (this.intervalId) {
      clearInterval(this.intervalId);
      this.intervalId = undefined;
      this.log('polling STOPPED');
    }
  }

  // =============== LAYOUT ===============

  /**
   * Computes the sticky panel geometry:
   *  - Sets wrapper min-height to the nearest Canvas section height (so sticky has a proper containing block).
   *  - Calculates the height of SuiteNav + SiteHeader and sets CSS var --panel-top on the panel.
   */
  private applySectionGeometry(): void {
    const wrap: HTMLElement | null = this.wrapperRef.current;
    const panel: HTMLDivElement | null = this.panelRef.current;
    if (!wrap || !panel) return;

    const nearestSection = wrap.closest('.CanvasSection, [data-automation-id="CanvasSection"], .CanvasZone, [data-automation-id="CanvasZone"]') as HTMLElement | null;
    const rect: DOMRect = (nearestSection || wrap).getBoundingClientRect();
    (wrap as HTMLElement).style.minHeight = Math.ceil(rect.height) + 'px';

    const suite: HTMLElement | null = document.getElementById('SuiteNavPlaceHolder');
    const siteHeader = document.querySelector('[data-automationid="SiteHeader"], [data-automation-id="SiteHeader"]') as HTMLElement | null;
    const topBars: number = (suite?.offsetHeight || 0) + (siteHeader?.offsetHeight || 0);
    const extraTop = 12;
    panel.style.setProperty('--panel-top', `${topBars + extraTop}px`);

    this.log('sticky geometry applied:', { sectionH: rect.height, topBars });
  }

  private onLayoutChange = (): void => {
    this.applySectionGeometry();
  };

  // =============== LIFECYCLE ===============

  public componentDidMount(): void {
    this.lastSignature = this.computeSignature();
    this.attachActiveObserver();
    this.applySectionGeometry();
    this.startPollingIfEdit();

    window.addEventListener('load', this.onLayoutChange as EventListener, { passive: true } as AddEventListenerOptions);
    window.addEventListener('resize', this.onLayoutChange as EventListener, { passive: true } as AddEventListenerOptions);

    this.log('mounted; mode =', this.props.displayMode === DisplayMode.Edit ? 'EDIT' : 'READ');
  }

  public componentDidUpdate(prevProps: IToCensteinProps): void {
    // Mode switched → (re)start/stop polling, recompute geometry
    if (prevProps.displayMode !== this.props.displayMode) {
      this.log('displayMode changed →', this.props.displayMode === DisplayMode.Edit ? 'EDIT' : 'READ');
      this.startPollingIfEdit();
      this.applySectionGeometry();
    }

    // Heading-level filters changed → recompute signature & re-render
    if (
      prevProps.showHeading2 !== this.props.showHeading2 ||
      prevProps.showHeading3 !== this.props.showHeading3 ||
      prevProps.showHeading4 !== this.props.showHeading4
    ) {
      this.log('header-level filters changed (H2/H3/H4) → rerender');
      this.lastSignature = this.computeSignature();
      this.setState({});
      this.attachActiveObserver();
      this.applySectionGeometry();
    }
  }

  public componentWillUnmount(): void {
    this.stopPolling();
    if (this.io) this.io.disconnect();
    window.removeEventListener('load', this.onLayoutChange as EventListener);
    window.removeEventListener('resize', this.onLayoutChange as EventListener);
  }

  // =============== RENDER ===============

  public render(): JSX.Element {
    const querySelector: string = this.getQuerySelector(this.props);
    const headers: HTMLElement[] = this.dropEverySecondInEdit(
      this.getHtmlElements(querySelector).filter(this.filterEmpty).filter(this.filterAside).filter(this.filterPreview)
    );
    const links: Link[] = this.getLinks(headers);


    return (
      <section ref={this.wrapperRef} className={`${styles.toCenstein} ${styles.root}`}>
        <div ref={this.panelRef} className={`${styles.cardLook} ${styles.stickyPanel}`}>
          <div className={styles.tocHeader}>
            <WebPartTitle
              displayMode={this.props.displayMode}
              title={this.props.title}
              updateProperty={this.props.updateProperty}
            />
          </div>
          <nav role="navigation" aria-label="Table of contents">
            <ul className={styles.tocList}>{this.renderLinks(links)}</ul>
          </nav>

        </div>
      </section>
    );
  }
}
