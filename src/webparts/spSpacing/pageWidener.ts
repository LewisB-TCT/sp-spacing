import { DisplayMode } from '@microsoft/sp-core-library';

export interface IWidthSettings {
  /** Widest the page content may go, in pixels. Ignored when fullWidth is on. */
  maxWidth: number;
  /** Let content run the whole width of the window. */
  fullWidth: boolean;
  /** Space kept clear at the left and right window edges, in pixels. */
  sideMargin: number;
}

/** Ancestors capped narrower than this are columns, not the page's width limit, so they are left alone. */
const MIN_CAP_TO_WIDEN = 800;

/** True when the element is held to a fixed pixel width wide enough to be the page's width limit. */
function isWidthCap(el: HTMLElement): boolean {
  const max = getComputedStyle(el).maxWidth;
  return max.endsWith('px') && parseFloat(max) >= MIN_CAP_TO_WIDEN;
}

/**
 * Widens the page's sections into the white space either side. Rather than relying on SharePoint's
 * class names, it walks up from every web part on the page and finds the containers SharePoint caps at a
 * fixed pixel width (around 1250px), tags them, and lifts the cap. The outermost of those gets the new
 * limit, which still shrinks with the window so the page stays responsive. Re-scans as SharePoint loads
 * more of the page and on resize. Applies while editing too, so the page looks the same as it will when
 * published.
 */
export class PageWidener {
  private readonly styleId: string;
  private readonly outerClass: string;
  private readonly innerClass: string;
  private observer: MutationObserver | undefined;
  private scanQueued = false;
  private rescanTimers: number[] = [];
  /** Set while this tells the page it has resized, so it doesn't answer itself. */
  private nudging = false;
  /** The widths last applied, so a nudge only happens when something actually changed. */
  private lastLayout = '';
  private found = 0;
  private readonly onResize = (): void => {
    if (!this.nudging) {
      this.queueScan();
    }
  };

  /** `prefix` names the style and classes it adds to the page, e.g. "sp-spacing". */
  constructor(prefix: string, private readonly onFound?: (count: number) => void) {
    this.styleId = `${prefix}-width`;
    this.outerClass = `${prefix}-width-outer`;
    this.innerClass = `${prefix}-width-inner`;
  }

  /** Widens the page as set; null = SharePoint's normal width (undoes any widening). */
  public apply(settings: IWidthSettings | null): void {
    if (!settings) {
      this.dispose();
      return;
    }
    let style = document.getElementById(this.styleId) as HTMLStyleElement | null;
    if (!style) {
      style = document.createElement('style');
      style.id = this.styleId;
      document.head.appendChild(style);
    }
    const room = `calc(100% - ${settings.sideMargin * 2}px)`;
    style.textContent = `
.${this.outerClass} {
  max-width: ${settings.fullWidth ? room : `min(${settings.maxWidth}px, ${room})`} !important;
}
.${this.innerClass} {
  max-width: none !important;
}`;
    this.startWatching();
    this.scan();
    // Switching between editing, preview and reading restyles the page after this runs, without adding
    // or removing elements (so the watcher doesn't notice): look again once it has settled.
    this.rescanTimers.forEach(t => window.clearTimeout(t));
    this.rescanTimers = [300, 1000, 2500, 5000].map(ms => window.setTimeout(() => this.scan(), ms));
  }

  /** How many containers were widened at the last look. */
  public get count(): number {
    return this.found;
  }

  /** Gives the page its normal width back. */
  public dispose(): void {
    this.rescanTimers.forEach(t => window.clearTimeout(t));
    this.rescanTimers = [];
    this.observer?.disconnect();
    this.observer = undefined;
    window.removeEventListener('resize', this.onResize);
    document.querySelectorAll(`.${this.outerClass}, .${this.innerClass}`).forEach(el => el.classList.remove(this.outerClass, this.innerClass));
    document.getElementById(this.styleId)?.remove();
    this.lastLayout = '';
  }

  /**
   * For working out why a page isn't widening: the containers around each web part, with their sizes and
   * width limits, as text to paste into a message.
   */
  public report(mode: DisplayMode): string {
    const lines = [`Page width report — ${window.location.href.split('?')[0]} — window ${window.innerWidth}px — mode ${DisplayMode[mode]}`];
    const seen = new Set<Element>();
    document.querySelectorAll<HTMLElement>('[data-automation-id="CanvasControl"]').forEach((control, i) => {
      lines.push('', `Web part ${i + 1}:`);
      for (let el = control.parentElement; el && el !== document.body; el = el.parentElement) {
        if (seen.has(el)) {
          lines.push('  (same as above from here)');
          break;
        }
        seen.add(el);
        const cs = getComputedStyle(el);
        const classes = Array.from(el.classList).join('.');
        const auto = el.getAttribute('data-automation-id');
        lines.push(
          `  ${el.tagName.toLowerCase()}${el.id ? `#${el.id}` : ''}${classes ? `.${classes}` : ''}${auto ? ` [${auto}]` : ''}` +
            ` | rendered ${el.offsetWidth}px of parent ${el.parentElement ? el.parentElement.clientWidth : 0}px` +
            ` | width ${cs.width} max ${cs.maxWidth} | ${cs.display}${cs.flex !== '0 1 auto' ? ` flex ${cs.flex}` : ''}` +
            ` | margin ${cs.marginLeft}/${cs.marginRight} padding ${cs.paddingLeft}/${cs.paddingRight}` +
            (el.style.width || el.style.maxWidth ? ` | inline width ${el.style.width || '-'} max ${el.style.maxWidth || '-'}` : '')
        );
      }
    });
    return lines.join('\n');
  }

  /** Finds the width-capped containers around every web part and tags them. */
  private scan(): void {
    this.scanQueued = false;
    const capped = new Set<HTMLElement>();
    document.querySelectorAll<HTMLElement>('[data-automation-id="CanvasControl"]').forEach(control => {
      for (let el = control.parentElement; el && el !== document.body; el = el.parentElement) {
        if (el.classList.contains(this.outerClass) || el.classList.contains(this.innerClass) || isWidthCap(el)) {
          capped.add(el);
        }
      }
    });
    capped.forEach(el => {
      let outer = true;
      for (let up = el.parentElement; up && outer; up = up.parentElement) {
        if (capped.has(up)) {
          outer = false;
        }
      }
      el.classList.toggle(this.outerClass, outer);
      el.classList.toggle(this.innerClass, !outer);
    });
    if (capped.size !== this.found) {
      this.found = capped.size;
      if (this.onFound) {
        this.onFound(capped.size);
      }
    }
    this.nudgeLayout(capped);
  }

  /**
   * Flexible sections (and some other parts of the page) work out their size in script, from the width
   * they measured when they loaded, and only measure again when the window resizes — so after widening,
   * their drop area stopped at the old width even though the grid was drawn across the window. Telling
   * the page it has resized makes them measure the new width.
   */
  private nudgeLayout(capped: Set<HTMLElement>): void {
    const style = document.getElementById(this.styleId);
    const layout = `${window.innerWidth}|${style ? style.textContent : ''}|${Array.from(capped)
      .map(el => el.offsetWidth)
      .join(',')}`;
    if (layout === this.lastLayout) {
      return;
    }
    this.lastLayout = layout;
    window.requestAnimationFrame(() => {
      this.nudging = true;
      try {
        window.dispatchEvent(new Event('resize'));
      } finally {
        this.nudging = false;
      }
    });
  }

  private queueScan(): void {
    if (this.scanQueued) {
      return;
    }
    this.scanQueued = true;
    window.requestAnimationFrame(() => this.scan());
  }

  /** SharePoint renders sections as they scroll into view, so keep scanning as the page grows. */
  private startWatching(): void {
    if (this.observer) {
      return;
    }
    this.observer = new MutationObserver(() => this.queueScan());
    this.observer.observe(document.body, { childList: true, subtree: true });
    window.addEventListener('resize', this.onResize);
  }
}
