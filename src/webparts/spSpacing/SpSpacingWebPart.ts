import { DisplayMode, Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  IPropertyPaneField,
  PropertyPaneButton,
  PropertyPaneButtonType,
  PropertyPaneDropdown,
  PropertyPaneLabel,
  PropertyPaneSlider,
  PropertyPaneTextField,
  PropertyPaneToggle
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import * as strings from 'SpSpacingWebPartStrings';
import { PageWidener } from './pageWidener';

export interface ISpSpacingWebPartProps {
  /** Space between web parts, in pixels, wherever they are on the page. */
  gap?: number;
  /** Space between columns, in pixels; blank = SharePoint's own. Only between columns, never at the outer edges. */
  columnGap?: number;
  /** A line between columns, down the middle of the space. */
  columnLines?: boolean;
  /** The line's colour: one of LINE_COLOURS, or 'custom' for `lineColourCustom`. */
  lineColour?: string;
  lineColourCustom?: string;
  lineWidth?: number;
  /** Widen the page's sections (off = SharePoint's normal width). */
  widen?: boolean;
  /** Widest the page content may go, in pixels. Ignored when fullWidth is on. */
  maxWidth?: number;
  /** Let content run the whole width of the window. */
  fullWidth?: boolean;
  /** Space kept clear at the left and right window edges, in pixels. */
  sideMargin?: number;
}

/** SharePoint's own: 24px margin + 8px padding above and below every web part. */
const SHAREPOINT_GAP = 64;
const DEFAULT_GAP = 16;
/** SharePoint's own space between columns (12px each side). */
const SHAREPOINT_COLUMN_GAP = 24;
/** Roughly where SharePoint caps a section's width. */
const SHAREPOINT_WIDTH = 1250;
const DEFAULT_WIDTH = 1600;
const DEFAULT_MARGIN = 16;
const STYLE_ID = 'sp-spacing';
const MARKER_CLASS = 'sp-spacing-marker';
const BADGE_ID = 'sp-spacing-badge';
/** While editing: one slim line, enough to find, select and remove the part by. */
const NOTE_STYLE =
  'display:flex;align-items:center;gap:6px;padding:3px 10px;border-left:3px solid #0078d4;background:#f3f2f1;color:#484644;font-size:12px;line-height:1.4;transition:box-shadow .2s';
/** Below this width SharePoint puts columns under each other, so there's nothing between them. */
const COLUMNS_FROM = 640;

const LINE_COLOURS = [
  { key: '#E1DFDD', text: 'Light grey' },
  { key: '#C8C6C4', text: 'Grey' },
  { key: '#8A8886', text: 'Dark grey' },
  { key: '#004E8C', text: 'Dark blue' },
  { key: '#0078D4', text: 'Blue' },
  { key: 'custom', text: 'Another colour (type it below)' }
];
const HEX = /^#[0-9a-f]{6}$/i;

/**
 * SP Spacing: the space between web parts and between columns, a line between columns, and how wide the
 * page's sections go.
 *
 * Spacing restyles SharePoint's web part containers (".ControlZone", which each add 24px margin and 8px
 * padding top and bottom) and columns (".CanvasSection", each padded 12px each side), only when the page
 * is being read, so editing keeps room for the toolbars. If SharePoint renames those classes, the page
 * simply falls back to its normal spacing. Width is PageWidener's (applies while editing too).
 */
export default class SpSpacingWebPart extends BaseClientSideWebPart<ISpSpacingWebPartProps> {
  private widener: PageWidener | undefined;

  protected onInit(): Promise<void> {
    this.widener = new PageWidener('sp-spacing', () => this.renderNote());
    return super.onInit();
  }

  public render(): void {
    const gap = this.gap();
    let style = document.getElementById(STYLE_ID) as HTMLStyleElement | null;
    if (!style) {
      style = document.createElement('style');
      style.id = STYLE_ID;
      document.head.appendChild(style);
    }
    const half = gap / 2;
    const isEdit = this.displayMode === DisplayMode.Edit;
    style.textContent = `
.CanvasZone--read .ControlZone[data-automation-id="CanvasControl"] {
  margin-top: 0 !important;
  margin-bottom: 0 !important;
  padding-top: ${half}px !important;
  padding-bottom: ${half}px !important;
}${
      isEdit
        ? ''
        : `
/* This web part shows nothing to readers, so it takes no space either. */
.ControlZone[data-automation-id="CanvasControl"]:has(.${MARKER_CLASS}) {
  display: none !important;
}`
    }${this.columnCss()}`;

    this.widener?.apply(
      this.properties.widen ? { maxWidth: this.maxWidth(), fullWidth: !!this.properties.fullWidth, sideMargin: this.sideMargin() } : null
    );
    this.renderNote();
    this.renderBadge(isEdit);
  }

  /** Editing: one line saying what's set. Reading: an empty marker, hidden along with its container. */
  private renderNote(): void {
    if (this.displayMode !== DisplayMode.Edit) {
      this.domElement.innerHTML = `<div class="${MARKER_CLASS}"></div>`;
      return;
    }
    const widened = this.properties.widen && this.widener ? ` (${this.widener.count} container${this.widener.count === 1 ? '' : 's'} widened)` : '';
    this.domElement.innerHTML =
      `<div class="${MARKER_CLASS}" style="${NOTE_STYLE}"><span aria-hidden="true">&#x2195;</span>` +
      `<span><strong>SP Spacing:</strong> ${this.escape(this.summary())}${widened}. Hidden from readers; change it in this web part's settings.</span></div>`;
  }

  private escape(s: string): string {
    return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  }

  /** E.g. "16px between web parts, a line between columns, up to 1600px wide". */
  private summary(): string {
    const parts = [`${this.gap()}px between web parts`];
    const columnGap = this.columnGap();
    if (columnGap !== undefined) {
      parts.push(`${columnGap}px between columns`);
    }
    if (this.lineColour()) {
      parts.push('a line between columns');
    }
    parts.push(this.widthLabel());
    return parts.join(', ');
  }

  private widthLabel(): string {
    if (!this.properties.widen) {
      return 'normal width';
    }
    return this.properties.fullWidth ? 'full window width' : `up to ${this.maxWidth()}px wide`;
  }

  /**
   * Space and lines between side-by-side columns: only on the sides where two columns meet, so the
   * page's outer edges stay where SharePoint puts them. Lines show while editing too, so they can be seen.
   */
  private columnCss(): string {
    const columnGap = this.columnGap();
    const line = this.lineColour();
    let css = '';
    if (columnGap !== undefined) {
      const side = columnGap / 2;
      css += `
.CanvasZone--read .CanvasSection + .CanvasSection { padding-left: ${side}px !important; }
.CanvasZone--read .CanvasSection:has(+ .CanvasSection) { padding-right: ${side}px !important; }`;
    }
    if (line) {
      css += `
.CanvasZone .CanvasSection + .CanvasSection { border-left: ${this.lineWidth()}px solid ${line} !important; }`;
    }
    return css ? `\n@media (min-width: ${COLUMNS_FROM}px) {${css}\n}` : '';
  }

  /**
   * While editing, a button pinned to the bottom-left corner of the window, so this (otherwise easy to
   * lose) web part can always be found: it scrolls to it, flashes it and opens its settings.
   */
  private renderBadge(isEdit: boolean): void {
    let badge = document.getElementById(BADGE_ID) as HTMLButtonElement | null;
    if (!isEdit) {
      badge?.remove();
      return;
    }
    if (!badge) {
      badge = document.createElement('button');
      badge.id = BADGE_ID;
      badge.type = 'button';
      badge.title = 'Go to the SP Spacing web part and open its settings';
      badge.style.cssText =
        'position:fixed;left:16px;bottom:16px;z-index:1000;padding:8px 14px;border:none;border-radius:16px;' +
        'background:#0078d4;color:#fff;font:600 13px/1.2 inherit;box-shadow:0 2px 8px rgba(0,0,0,.25);cursor:pointer';
      document.body.appendChild(badge);
    }
    badge.textContent = `↕ SP Spacing: ${this.gap()}px · ${this.widthLabel()}`;
    badge.onclick = () => {
      this.domElement.scrollIntoView({ behavior: 'smooth', block: 'center' });
      const note = this.domElement.firstElementChild as HTMLElement | null;
      if (note) {
        note.style.boxShadow = '0 0 0 4px #f2c94c';
        window.setTimeout(() => (note.style.boxShadow = ''), 1500);
      }
      this.context.propertyPane.open();
    };
  }

  private gap(): number {
    return typeof this.properties.gap === 'number' ? this.properties.gap : DEFAULT_GAP;
  }

  /** Undefined = SharePoint's own spacing between columns. */
  private columnGap(): number | undefined {
    const g = this.properties.columnGap;
    return typeof g === 'number' && isFinite(g) && g !== SHAREPOINT_COLUMN_GAP ? Math.max(0, Math.min(120, g)) : undefined;
  }

  /** The line's colour, or undefined for no line. */
  private lineColour(): string | undefined {
    if (!this.properties.columnLines) {
      return undefined;
    }
    const chosen = this.properties.lineColour || LINE_COLOURS[0].key;
    const colour = chosen === 'custom' ? (this.properties.lineColourCustom || '').trim() : chosen;
    return HEX.test(colour) ? colour : LINE_COLOURS[0].key;
  }

  private lineWidth(): number {
    const w = this.properties.lineWidth;
    return typeof w === 'number' && isFinite(w) ? Math.max(1, Math.min(6, w)) : 1;
  }

  private maxWidth(): number {
    return typeof this.properties.maxWidth === 'number' ? this.properties.maxWidth : DEFAULT_WIDTH;
  }

  private sideMargin(): number {
    return typeof this.properties.sideMargin === 'number' ? this.properties.sideMargin : DEFAULT_MARGIN;
  }

  /** Copies the width report (for working out why a page isn't widening) to the clipboard. */
  private copyReport(): string {
    if (this.widener) {
      navigator.clipboard.writeText(this.widener.report(this.displayMode)).catch(() => undefined);
    }
    return '';
  }

  protected onDispose(): void {
    // Removed from the page (or navigated away): give the page its normal spacing and width back.
    document.getElementById(STYLE_ID)?.remove();
    document.getElementById(BADGE_ID)?.remove();
    this.widener?.dispose();
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    const p = this.properties;
    const lineFields: IPropertyPaneField<unknown>[] = p.columnLines
      ? [
          PropertyPaneDropdown('lineColour', { label: strings.LineColourLabel, options: LINE_COLOURS, selectedKey: p.lineColour || LINE_COLOURS[0].key }),
          ...(p.lineColour === 'custom'
            ? [
                PropertyPaneTextField('lineColourCustom', {
                  label: strings.LineColourCustomLabel,
                  placeholder: '#0078D4',
                  onGetErrorMessage: (v: string) => (!v || HEX.test(v.trim()) ? '' : strings.LineColourCustomError)
                })
              ]
            : []),
          PropertyPaneSlider('lineWidth', { label: strings.LineWidthLabel, min: 1, max: 6, step: 1, value: this.lineWidth() })
        ]
      : [];
    const widthFields: IPropertyPaneField<unknown>[] = p.widen
      ? [
          PropertyPaneToggle('fullWidth', { label: strings.FullWidthFieldLabel }),
          PropertyPaneSlider('maxWidth', {
            label: strings.MaxWidthFieldLabel,
            min: 1200,
            max: 2560,
            step: 40,
            value: this.maxWidth(),
            disabled: !!p.fullWidth
          }),
          PropertyPaneSlider('sideMargin', { label: strings.SideMarginFieldLabel, min: 0, max: 96, step: 4, value: this.sideMargin() }),
          PropertyPaneButton('report', {
            text: strings.ReportButton,
            buttonType: PropertyPaneButtonType.Normal,
            onClick: () => this.copyReport()
          })
        ]
      : [];
    return {
      pages: [
        {
          header: { description: strings.PropertyPaneDescription },
          groups: [
            {
              groupName: strings.SpacingGroupName,
              groupFields: [
                PropertyPaneSlider('gap', { label: strings.GapFieldLabel, min: 0, max: SHAREPOINT_GAP, step: 2, value: this.gap() }),
                PropertyPaneLabel('hint', { text: strings.Hint })
              ]
            },
            {
              groupName: strings.ColumnsGroupName,
              groupFields: [
                PropertyPaneSlider('columnGap', {
                  label: strings.ColumnGapLabel,
                  min: 0,
                  max: 120,
                  step: 4,
                  value: typeof p.columnGap === 'number' ? p.columnGap : SHAREPOINT_COLUMN_GAP
                }),
                PropertyPaneToggle('columnLines', { label: strings.ColumnLinesLabel, onText: 'On', offText: 'Off' }),
                ...lineFields,
                PropertyPaneLabel('columnsHint', { text: strings.ColumnsHint })
              ] as IPropertyPaneField<unknown>[]
            },
            {
              groupName: strings.WidthGroupName,
              groupFields: [
                PropertyPaneToggle('widen', {
                  label: strings.WidenFieldLabel.replace('{0}', String(SHAREPOINT_WIDTH)),
                  onText: 'Wider',
                  offText: 'Normal'
                }),
                ...widthFields,
                PropertyPaneLabel('widthHint', { text: strings.WidthHint })
              ] as IPropertyPaneField<unknown>[]
            }
          ]
        }
      ]
    };
  }
}
