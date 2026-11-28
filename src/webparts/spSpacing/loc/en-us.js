define([], function () {
  return {
    PropertyPaneDescription: 'SP Spacing: the space between web parts and columns, a line between columns, and how wide the page goes.',
    SpacingGroupName: 'Spacing',
    GapFieldLabel: 'Space between web parts (pixels). SharePoint normally uses 64.',
    Hint: 'Applies to every web part on this page, in every section, when the page is published or previewed. Editing keeps the normal spacing so the toolbars have room. Add this web part once per page; remove it to go back to normal spacing.',
    ColumnsGroupName: 'Columns',
    ColumnGapLabel: 'Space between columns (pixels). SharePoint normally uses 24.',
    ColumnLinesLabel: 'Line between columns',
    LineColourLabel: 'Line colour',
    LineColourCustomLabel: 'Line colour (hex)',
    LineColourCustomError: 'Use a hex colour like #0078D4.',
    LineWidthLabel: 'Line thickness (pixels)',
    WidthGroupName: 'Width',
    WidenFieldLabel: 'Widen the page into the white space either side (SharePoint normally stops at about {0}px)',
    FullWidthFieldLabel: 'Use the full width of the window',
    MaxWidthFieldLabel: 'Widest the page content may go (pixels)',
    SideMarginFieldLabel: 'Space kept clear at the left and right edges of the window (pixels)',
    ReportButton: "Copy layout report (if the page doesn't widen)",
    WidthHint: 'Applies to every section on this page (except full-width ones, which are already full width) while editing, previewing and reading. Content still shrinks to fit smaller windows, tablets and phones.',
    ColumnsHint: "Only where two columns meet: the page's outer edges stay the same. Every section with columns on this page gets it. On phones, where columns go under each other, there's no space or line. The space applies when the page is published or previewed; lines show while editing too."
  };
});
