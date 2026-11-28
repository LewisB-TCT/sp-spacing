declare interface ISpSpacingWebPartStrings {
  PropertyPaneDescription: string;
  SpacingGroupName: string;
  GapFieldLabel: string;
  Hint: string;
  ColumnsGroupName: string;
  ColumnGapLabel: string;
  ColumnLinesLabel: string;
  LineColourLabel: string;
  LineColourCustomLabel: string;
  LineColourCustomError: string;
  LineWidthLabel: string;
  ColumnsHint: string;
  WidthGroupName: string;
  WidenFieldLabel: string;
  FullWidthFieldLabel: string;
  MaxWidthFieldLabel: string;
  SideMarginFieldLabel: string;
  ReportButton: string;
  WidthHint: string;
}

declare module 'SpSpacingWebPartStrings' {
  const strings: ISpSpacingWebPartStrings;
  export = strings;
}
