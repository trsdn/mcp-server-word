namespace WordMcp.ComInterop;

/// <summary>
/// Constants for Microsoft Word COM interop operations.
/// </summary>
public static class ComInteropConstants
{
    #region Timeouts

    /// <summary>
    /// Timeout for the Word.Quit() operation (30 seconds).
    /// With DisplayAlerts disabled Word quits quickly; this timeout catches hung scenarios.
    /// </summary>
    public static readonly TimeSpan WordQuitTimeout = TimeSpan.FromSeconds(30);

    /// <summary>
    /// Timeout for joining the STA thread after quit.
    /// Must be greater than <see cref="WordQuitTimeout"/> so Dispose waits for shutdown to finish.
    /// </summary>
    public static readonly TimeSpan StaThreadJoinTimeout = WordQuitTimeout + TimeSpan.FromSeconds(15);

    /// <summary>
    /// Default timeout for a single Word operation (5 minutes).
    /// </summary>
    public static readonly TimeSpan DefaultOperationTimeout = TimeSpan.FromMinutes(5);

    /// <summary>
    /// Timeout for starting Word and opening the initial documents.
    /// </summary>
    public static readonly TimeSpan StartupTimeout = TimeSpan.FromMinutes(2);

    /// <summary>
    /// Poll interval used while waiting for a freshly started Word to accept COM calls.
    /// </summary>
    public static readonly TimeSpan WarmupPollInterval = TimeSpan.FromMilliseconds(250);

    #endregion

    #region Word file formats (WdSaveFormat)

    /// <summary>Word 97-2003 binary document (.doc). WdSaveFormat.wdFormatDocument97 = 0.</summary>
    public const int WdFormatDocument97 = 0;

    /// <summary>Plain text (.txt). WdSaveFormat.wdFormatText = 2.</summary>
    public const int WdFormatText = 2;

    /// <summary>Rich Text Format (.rtf). WdSaveFormat.wdFormatRTF = 6.</summary>
    public const int WdFormatRtf = 6;

    /// <summary>Filtered HTML (.html). WdSaveFormat.wdFormatFilteredHTML = 10.</summary>
    public const int WdFormatFilteredHtml = 10;

    /// <summary>Open XML document (.docx). WdSaveFormat.wdFormatXMLDocument = 12.</summary>
    public const int WdFormatXmlDocument = 12;

    /// <summary>Macro-enabled Open XML document (.docm). WdSaveFormat.wdFormatXMLDocumentMacroEnabled = 13.</summary>
    public const int WdFormatXmlDocumentMacroEnabled = 13;

    /// <summary>PDF (.pdf). WdSaveFormat.wdFormatPDF = 17.</summary>
    public const int WdFormatPdf = 17;

    /// <summary>XPS (.xps). WdSaveFormat.wdFormatXPS = 18.</summary>
    public const int WdFormatXps = 18;

    /// <summary>Open XML Flat XML (.xml). WdSaveFormat.wdFormatFlatXML = 19.</summary>
    public const int WdFormatFlatXml = 19;

    /// <summary>OpenDocument Text (.odt). WdSaveFormat.wdFormatOpenDocumentText = 23.</summary>
    public const int WdFormatOpenDocumentText = 23;

    #endregion

    #region Word enumerations

    /// <summary>WdAlertLevel.wdAlertsNone = 0 — suppress all Word dialogs.</summary>
    public const int WdAlertsNone = 0;

    /// <summary>WdStatistic.wdStatisticWords = 0.</summary>
    public const int WdStatisticWords = 0;

    /// <summary>WdStatistic.wdStatisticPages = 2.</summary>
    public const int WdStatisticPages = 2;

    /// <summary>WdStatistic.wdStatisticCharacters = 3.</summary>
    public const int WdStatisticCharacters = 3;

    /// <summary>WdStatistic.wdStatisticParagraphs = 4.</summary>
    public const int WdStatisticParagraphs = 4;

    /// <summary>WdExportFormat.wdExportFormatPDF = 17.</summary>
    public const int WdExportFormatPdf = 17;

    /// <summary>WdExportOptimizeFor.wdExportOptimizeForPrint = 0.</summary>
    public const int WdExportOptimizeForPrint = 0;

    /// <summary>WdExportRange.wdExportAllDocument = 0.</summary>
    public const int WdExportAllDocument = 0;

    /// <summary>WdExportRange.wdExportFromTo = 3 — export a page range.</summary>
    public const int WdExportFromTo = 3;

    /// <summary>WdExportItem.wdExportDocumentContent = 0 — export without markup.</summary>
    public const int WdExportDocumentContent = 0;

    /// <summary>WdCollapseDirection.wdCollapseEnd = 0.</summary>
    public const int WdCollapseEnd = 0;

    /// <summary>WdCollapseDirection.wdCollapseStart = 1.</summary>
    public const int WdCollapseStart = 1;

    /// <summary>WdParagraphAlignment.wdAlignParagraphLeft = 0.</summary>
    public const int WdAlignParagraphLeft = 0;

    /// <summary>WdParagraphAlignment.wdAlignParagraphCenter = 1.</summary>
    public const int WdAlignParagraphCenter = 1;

    /// <summary>WdParagraphAlignment.wdAlignParagraphRight = 2.</summary>
    public const int WdAlignParagraphRight = 2;

    /// <summary>WdParagraphAlignment.wdAlignParagraphJustify = 3.</summary>
    public const int WdAlignParagraphJustify = 3;

    /// <summary>WdReplace.wdReplaceNone = 0.</summary>
    public const int WdReplaceNone = 0;

    /// <summary>WdReplace.wdReplaceOne = 1.</summary>
    public const int WdReplaceOne = 1;

    /// <summary>WdReplace.wdReplaceAll = 2.</summary>
    public const int WdReplaceAll = 2;

    /// <summary>WdFindWrap.wdFindStop = 0.</summary>
    public const int WdFindStop = 0;

    /// <summary>WdFindWrap.wdFindContinue = 1.</summary>
    public const int WdFindContinue = 1;

    /// <summary>WdFieldType.wdFieldTOC = 13.</summary>
    public const int WdFieldToc = 13;

    /// <summary>WdFieldType.wdFieldNumPages = 26.</summary>
    public const int WdFieldNumPages = 26;

    /// <summary>WdFieldType.wdFieldPage = 33.</summary>
    public const int WdFieldPage = 33;

    /// <summary>WdHeaderFooterIndex.wdHeaderFooterPrimary = 1.</summary>
    public const int WdHeaderFooterPrimary = 1;

    /// <summary>WdInlineShapeType.wdInlineShapePicture = 3.</summary>
    public const int WdInlineShapePicture = 3;

    /// <summary>WdInlineShapeType.wdInlineShapeLinkedPicture = 4.</summary>
    public const int WdInlineShapeLinkedPicture = 4;

    /// <summary>MsoTriState.msoTrue = -1.</summary>
    public const int MsoTrue = -1;

    /// <summary>MsoTriState.msoFalse = 0.</summary>
    public const int MsoFalse = 0;

    /// <summary>WdCaptionLabelID.wdCaptionFigure = -1.</summary>
    public const int WdCaptionFigure = -1;

    /// <summary>WdCaptionPosition.wdCaptionPositionBelow = 1.</summary>
    public const int WdCaptionPositionBelow = 1;

    /// <summary>WdHeaderFooterIndex.wdHeaderFooterFirstPage = 2.</summary>
    public const int WdHeaderFooterFirstPage = 2;

    /// <summary>WdHeaderFooterIndex.wdHeaderFooterEvenPages = 3.</summary>
    public const int WdHeaderFooterEvenPages = 3;

    /// <summary>WdSectionStart.wdSectionContinuous = 0.</summary>
    public const int WdSectionContinuous = 0;

    /// <summary>WdSectionStart.wdSectionNewColumn = 1.</summary>
    public const int WdSectionNewColumn = 1;

    /// <summary>WdSectionStart.wdSectionNewPage = 2.</summary>
    public const int WdSectionNewPage = 2;

    /// <summary>WdSectionStart.wdSectionEvenPage = 3.</summary>
    public const int WdSectionEvenPage = 3;

    /// <summary>WdSectionStart.wdSectionOddPage = 4.</summary>
    public const int WdSectionOddPage = 4;

    /// <summary>WdBreakType.wdSectionBreakNextPage = 2.</summary>
    public const int WdSectionBreakNextPage = 2;

    /// <summary>WdBreakType.wdSectionBreakContinuous = 3.</summary>
    public const int WdSectionBreakContinuous = 3;

    /// <summary>WdBreakType.wdSectionBreakEvenPage = 4.</summary>
    public const int WdSectionBreakEvenPage = 4;

    /// <summary>WdBreakType.wdSectionBreakOddPage = 5.</summary>
    public const int WdSectionBreakOddPage = 5;

    /// <summary>WdOrientation.wdOrientPortrait = 0.</summary>
    public const int WdOrientPortrait = 0;

    /// <summary>WdOrientation.wdOrientLandscape = 1.</summary>
    public const int WdOrientLandscape = 1;

    /// <summary>WdPaperSize.wdPaperA4 = 7.</summary>
    public const int WdPaperA4 = 7;

    /// <summary>WdPaperSize.wdPaperA3 = 6.</summary>
    public const int WdPaperA3 = 6;

    /// <summary>WdPaperSize.wdPaperA5 = 8.</summary>
    public const int WdPaperA5 = 8;

    /// <summary>WdPaperSize.wdPaperLetter = 2.</summary>
    public const int WdPaperLetter = 2;

    /// <summary>WdPaperSize.wdPaperLegal = 5.</summary>
    public const int WdPaperLegal = 5;

    /// <summary>WdPaperSize.wdPaperTabloid = 16.</summary>
    public const int WdPaperTabloid = 16;

    #endregion

    #region Styles

    /// <summary>WdStyleType.wdStyleTypeParagraph = 1.</summary>
    public const int WdStyleTypeParagraph = 1;

    /// <summary>WdStyleType.wdStyleTypeCharacter = 2.</summary>
    public const int WdStyleTypeCharacter = 2;

    /// <summary>WdStyleType.wdStyleTypeTable = 3.</summary>
    public const int WdStyleTypeTable = 3;

    /// <summary>WdStyleType.wdStyleTypeList = 4.</summary>
    public const int WdStyleTypeList = 4;

    /// <summary>WdLineSpacing.wdLineSpaceExactly = 4, used when line spacing is given in points.</summary>
    public const int WdLineSpaceExactly = 4;

    #endregion

    #region Lists

    /// <summary>WdListGalleryType.wdBulletGallery = 1.</summary>
    public const int WdBulletGallery = 1;

    /// <summary>WdListGalleryType.wdNumberGallery = 2.</summary>
    public const int WdNumberGallery = 2;

    /// <summary>WdListGalleryType.wdOutlineNumberGallery = 3.</summary>
    public const int WdOutlineNumberGallery = 3;

    /// <summary>WdListApplyTo.wdListApplyToWholeList = 0.</summary>
    public const int WdListApplyToWholeList = 0;

    /// <summary>WdListApplyTo.wdListApplyToSelection = 2.</summary>
    public const int WdListApplyToSelection = 2;

    /// <summary>
    /// WdDefaultListBehavior.wdWord10ListBehavior = 2. The modern behaviour, which is the only one
    /// that keeps multi-level lists intact.
    /// </summary>
    public const int WdWord10ListBehavior = 2;

    /// <summary>WdNumberType.wdNumberParagraph = 1.</summary>
    public const int WdNumberParagraph = 1;

    /// <summary>WdNumberType.wdNumberAllNumbers = 3.</summary>
    public const int WdNumberAllNumbers = 3;

    /// <summary>WdListType.wdListNoNumbering = 0.</summary>
    public const int WdListNoNumbering = 0;

    /// <summary>WdListType.wdListListNumOnly = 1.</summary>
    public const int WdListListNumOnly = 1;

    /// <summary>WdListType.wdListBullet = 2.</summary>
    public const int WdListBullet = 2;

    /// <summary>WdListType.wdListSimpleNumbering = 3.</summary>
    public const int WdListSimpleNumbering = 3;

    /// <summary>WdListType.wdListOutlineNumbering = 4.</summary>
    public const int WdListOutlineNumbering = 4;

    /// <summary>WdListType.wdListMixedNumbering = 5.</summary>
    public const int WdListMixedNumbering = 5;

    /// <summary>Highest list level Word supports.</summary>
    public const int MaxListLevel = 9;

    #endregion

    #region Revisions

    /// <summary>WdRevisionType.wdNoRevision = 0.</summary>
    public const int WdNoRevision = 0;

    /// <summary>WdRevisionType.wdRevisionInsert = 1.</summary>
    public const int WdRevisionInsert = 1;

    /// <summary>WdRevisionType.wdRevisionDelete = 2.</summary>
    public const int WdRevisionDelete = 2;

    /// <summary>WdRevisionType.wdRevisionProperty = 3.</summary>
    public const int WdRevisionProperty = 3;

    /// <summary>WdRevisionType.wdRevisionStyle = 8.</summary>
    public const int WdRevisionStyle = 8;

    /// <summary>WdRevisionType.wdRevisionReplace = 9.</summary>
    public const int WdRevisionReplace = 9;

    /// <summary>WdRevisionType.wdRevisionParagraphProperty = 10.</summary>
    public const int WdRevisionParagraphProperty = 10;

    /// <summary>WdRevisionType.wdRevisionTableProperty = 11.</summary>
    public const int WdRevisionTableProperty = 11;

    /// <summary>WdRevisionType.wdRevisionSectionProperty = 12.</summary>
    public const int WdRevisionSectionProperty = 12;

    /// <summary>WdRevisionType.wdRevisionStyleDefinition = 13.</summary>
    public const int WdRevisionStyleDefinition = 13;

    /// <summary>WdRevisionType.wdRevisionMovedFrom = 14.</summary>
    public const int WdRevisionMovedFrom = 14;

    /// <summary>WdRevisionType.wdRevisionMovedTo = 15.</summary>
    public const int WdRevisionMovedTo = 15;

    #endregion

    #region Content controls

    /// <summary>WdContentControlType.wdContentControlRichText = 0.</summary>
    public const int WdContentControlRichText = 0;

    /// <summary>WdContentControlType.wdContentControlText = 1.</summary>
    public const int WdContentControlText = 1;

    /// <summary>WdContentControlType.wdContentControlPicture = 2.</summary>
    public const int WdContentControlPicture = 2;

    /// <summary>WdContentControlType.wdContentControlComboBox = 3.</summary>
    public const int WdContentControlComboBox = 3;

    /// <summary>WdContentControlType.wdContentControlDropdownList = 4.</summary>
    public const int WdContentControlDropdownList = 4;

    /// <summary>WdContentControlType.wdContentControlBuildingBlockGallery = 5.</summary>
    public const int WdContentControlBuildingBlockGallery = 5;

    /// <summary>WdContentControlType.wdContentControlDate = 6.</summary>
    public const int WdContentControlDate = 6;

    /// <summary>WdContentControlType.wdContentControlGroup = 7.</summary>
    public const int WdContentControlGroup = 7;

    /// <summary>WdContentControlType.wdContentControlCheckBox = 8.</summary>
    public const int WdContentControlCheckBox = 8;

    /// <summary>WdContentControlType.wdContentControlRepeatingSection = 9.</summary>
    public const int WdContentControlRepeatingSection = 9;

    #endregion

    #region Breaks, formatting, tabs and layout

    /// <summary>WdBreakType.wdLineBreak = 6.</summary>
    public const int WdLineBreak = 6;

    /// <summary>WdBreakType.wdPageBreak = 7.</summary>
    public const int WdPageBreak = 7;

    /// <summary>WdBreakType.wdColumnBreak = 8.</summary>
    public const int WdColumnBreak = 8;

    /// <summary>WdLineSpacing.wdLineSpaceSingle = 0.</summary>
    public const int WdLineSpaceSingle = 0;

    /// <summary>WdLineSpacing.wdLineSpace1pt5 = 1.</summary>
    public const int WdLineSpace1pt5 = 1;

    /// <summary>WdLineSpacing.wdLineSpaceDouble = 2.</summary>
    public const int WdLineSpaceDouble = 2;

    /// <summary>WdLineSpacing.wdLineSpaceAtLeast = 3.</summary>
    public const int WdLineSpaceAtLeast = 3;

    /// <summary>WdLineSpacing.wdLineSpaceMultiple = 5.</summary>
    public const int WdLineSpaceMultiple = 5;

    /// <summary>WdTabAlignment.wdAlignTabLeft = 0.</summary>
    public const int WdAlignTabLeft = 0;

    /// <summary>WdTabAlignment.wdAlignTabCenter = 1.</summary>
    public const int WdAlignTabCenter = 1;

    /// <summary>WdTabAlignment.wdAlignTabRight = 2.</summary>
    public const int WdAlignTabRight = 2;

    /// <summary>WdTabAlignment.wdAlignTabDecimal = 3.</summary>
    public const int WdAlignTabDecimal = 3;

    /// <summary>WdTabAlignment.wdAlignTabBar = 4.</summary>
    public const int WdAlignTabBar = 4;

    /// <summary>WdTabLeader.wdTabLeaderSpaces = 0.</summary>
    public const int WdTabLeaderSpaces = 0;

    /// <summary>WdTabLeader.wdTabLeaderDots = 1.</summary>
    public const int WdTabLeaderDots = 1;

    /// <summary>WdTabLeader.wdTabLeaderDashes = 2.</summary>
    public const int WdTabLeaderDashes = 2;

    /// <summary>WdTabLeader.wdTabLeaderLines = 3.</summary>
    public const int WdTabLeaderLines = 3;

    /// <summary>WdNumberingRule.wdRestartContinuous = 0.</summary>
    public const int WdRestartContinuous = 0;

    /// <summary>WdNumberingRule.wdRestartSection = 1.</summary>
    public const int WdRestartSection = 1;

    /// <summary>WdNumberingRule.wdRestartPage = 2.</summary>
    public const int WdRestartPage = 2;

    #endregion

    #region Tables (borders, alignment, sort, convert)

    /// <summary>WdLineStyle.wdLineStyleNone = 0.</summary>
    public const int WdLineStyleNone = 0;

    /// <summary>WdLineStyle.wdLineStyleSingle = 1.</summary>
    public const int WdLineStyleSingle = 1;

    /// <summary>WdLineStyle.wdLineStyleDot = 2.</summary>
    public const int WdLineStyleDot = 2;

    /// <summary>WdLineStyle.wdLineStyleDashSmallGap = 3.</summary>
    public const int WdLineStyleDashSmallGap = 3;

    /// <summary>WdLineStyle.wdLineStyleDouble = 7.</summary>
    public const int WdLineStyleDouble = 7;

    /// <summary>WdCellVerticalAlignment.wdCellAlignVerticalTop = 0.</summary>
    public const int WdCellAlignVerticalTop = 0;

    /// <summary>WdCellVerticalAlignment.wdCellAlignVerticalCenter = 1.</summary>
    public const int WdCellAlignVerticalCenter = 1;

    /// <summary>WdCellVerticalAlignment.wdCellAlignVerticalBottom = 3.</summary>
    public const int WdCellAlignVerticalBottom = 3;

    /// <summary>WdSortOrder.wdSortOrderAscending = 0.</summary>
    public const int WdSortOrderAscending = 0;

    /// <summary>WdSortOrder.wdSortOrderDescending = 1.</summary>
    public const int WdSortOrderDescending = 1;

    /// <summary>WdSortFieldType.wdSortFieldAlphanumeric = 0.</summary>
    public const int WdSortFieldAlphanumeric = 0;

    /// <summary>WdSortFieldType.wdSortFieldNumeric = 1.</summary>
    public const int WdSortFieldNumeric = 1;

    /// <summary>WdSortFieldType.wdSortFieldDate = 2.</summary>
    public const int WdSortFieldDate = 2;

    /// <summary>WdTableFieldSeparator.wdSeparateByParagraphs = 0.</summary>
    public const int WdSeparateByParagraphs = 0;

    /// <summary>WdTableFieldSeparator.wdSeparateByTabs = 1.</summary>
    public const int WdSeparateByTabs = 1;

    /// <summary>WdTableFieldSeparator.wdSeparateByCommas = 2.</summary>
    public const int WdSeparateByCommas = 2;

    #endregion

    #region References, views, protection and inspection

    /// <summary>WdFieldType.wdFieldMergeField = 59.</summary>
    public const int WdFieldMergeField = 59;

    /// <summary>WdFieldType.wdFieldBibliography = 97.</summary>
    public const int WdFieldBibliography = 97;

    /// <summary>WdReferenceType.wdRefTypeNumberedItem = 0.</summary>
    public const int WdRefTypeNumberedItem = 0;

    /// <summary>WdReferenceType.wdRefTypeHeading = 1.</summary>
    public const int WdRefTypeHeading = 1;

    /// <summary>WdReferenceType.wdRefTypeBookmark = 2.</summary>
    public const int WdRefTypeBookmark = 2;

    /// <summary>WdReferenceType.wdRefTypeFootnote = 3.</summary>
    public const int WdRefTypeFootnote = 3;

    /// <summary>WdReferenceType.wdRefTypeEndnote = 4.</summary>
    public const int WdRefTypeEndnote = 4;

    /// <summary>WdReferenceKind.wdContentText = -1.</summary>
    public const int WdRefKindContentText = -1;

    /// <summary>WdReferenceKind.wdNumberFullContext = -4.</summary>
    public const int WdRefKindNumberFullContext = -4;

    /// <summary>WdReferenceKind.wdEntireCaption = 2.</summary>
    public const int WdRefKindEntireCaption = 2;

    /// <summary>WdReferenceKind.wdPageNumber = 7.</summary>
    public const int WdRefKindPageNumber = 7;

    /// <summary>WdReferenceKind.wdPosition = 15.</summary>
    public const int WdRefKindPosition = 15;

    /// <summary>WdHeadingSeparator.wdHeadingSeparatorNone = 0.</summary>
    public const int WdHeadingSeparatorNone = 0;

    /// <summary>WdHeadingSeparator.wdHeadingSeparatorBlankLine = 1.</summary>
    public const int WdHeadingSeparatorBlankLine = 1;

    /// <summary>WdHeadingSeparator.wdHeadingSeparatorLetter = 2.</summary>
    public const int WdHeadingSeparatorLetter = 2;

    /// <summary>WdViewType.wdNormalView (Draft) = 1.</summary>
    public const int WdNormalView = 1;

    /// <summary>WdViewType.wdOutlineView = 2.</summary>
    public const int WdOutlineView = 2;

    /// <summary>WdViewType.wdPrintView = 3.</summary>
    public const int WdPrintView = 3;

    /// <summary>WdViewType.wdWebView = 6.</summary>
    public const int WdWebView = 6;

    /// <summary>WdViewType.wdReadView = 7.</summary>
    public const int WdReadView = 7;

    /// <summary>WdProtectionType.wdNoProtection = -1.</summary>
    public const int WdNoProtection = -1;

    /// <summary>WdProtectionType.wdAllowOnlyRevisions = 0.</summary>
    public const int WdAllowOnlyRevisions = 0;

    /// <summary>WdProtectionType.wdAllowOnlyComments = 1.</summary>
    public const int WdAllowOnlyComments = 1;

    /// <summary>WdProtectionType.wdAllowOnlyFormFields = 2.</summary>
    public const int WdAllowOnlyFormFields = 2;

    /// <summary>WdProtectionType.wdAllowOnlyReading = 3.</summary>
    public const int WdAllowOnlyReading = 3;

    /// <summary>WdRemoveDocInfoType.wdRDIComments = 1.</summary>
    public const int WdRdiComments = 1;

    /// <summary>WdRemoveDocInfoType.wdRDIRevisions = 2.</summary>
    public const int WdRdiRevisions = 2;

    /// <summary>WdRemoveDocInfoType.wdRDIRemovePersonalInformation = 4.</summary>
    public const int WdRdiPersonalInfo = 4;

    /// <summary>WdRemoveDocInfoType.wdRDIDocumentProperties = 8.</summary>
    public const int WdRdiDocumentProperties = 8;

    /// <summary>WdRemoveDocInfoType.wdRDIInkAnnotations = 11.</summary>
    public const int WdRdiInkAnnotations = 11;

    /// <summary>WdRemoveDocInfoType.wdRDIAll = 99.</summary>
    public const int WdRdiAll = 99;

    /// <summary>WdMailMergeDestination.wdSendToNewDocument = 0.</summary>
    public const int WdSendToNewDocument = 0;

    #endregion

    #region Shapes, charts, building blocks and VBA

    /// <summary>MsoTextOrientation.msoTextOrientationHorizontal = 1.</summary>
    public const int MsoTextOrientationHorizontal = 1;

    /// <summary>MsoAutoShapeType.msoShapeRectangle = 1.</summary>
    public const int MsoShapeRectangle = 1;

    /// <summary>MsoAutoShapeType.msoShapeDiamond = 4.</summary>
    public const int MsoShapeDiamond = 4;

    /// <summary>MsoAutoShapeType.msoShapeRoundedRectangle = 5.</summary>
    public const int MsoShapeRoundedRectangle = 5;

    /// <summary>MsoAutoShapeType.msoShapeOval = 9.</summary>
    public const int MsoShapeOval = 9;

    /// <summary>MsoAutoShapeType.msoShapeRightArrow = 33.</summary>
    public const int MsoShapeRightArrow = 33;

    /// <summary>MsoAutoShapeType.msoShapeLeftArrow = 34.</summary>
    public const int MsoShapeLeftArrow = 34;

    /// <summary>MsoAutoShapeType.msoShapeUpArrow = 35.</summary>
    public const int MsoShapeUpArrow = 35;

    /// <summary>MsoAutoShapeType.msoShapeDownArrow = 36.</summary>
    public const int MsoShapeDownArrow = 36;

    /// <summary>MsoAutoShapeType.msoShapeRectangularCallout = 105.</summary>
    public const int MsoShapeRectangularCallout = 105;

    /// <summary>XlChartType.xlArea = 1.</summary>
    public const int XlChartArea = 1;

    /// <summary>XlChartType.xlLine = 4.</summary>
    public const int XlChartLine = 4;

    /// <summary>XlChartType.xlPie = 5.</summary>
    public const int XlChartPie = 5;

    /// <summary>XlChartType.xlColumnClustered = 51.</summary>
    public const int XlChartColumnClustered = 51;

    /// <summary>XlChartType.xlBarClustered = 57.</summary>
    public const int XlChartBarClustered = 57;

    /// <summary>XlChartType.xlXYScatter = -4169.</summary>
    public const int XlChartScatter = -4169;

    /// <summary>WdBuildingBlockTypes.wdTypeQuickParts = 1.</summary>
    public const int WdTypeQuickParts = 1;

    /// <summary>WdBuildingBlockTypes.wdTypeCoverPage = 2.</summary>
    public const int WdTypeCoverPage = 2;

    /// <summary>WdBuildingBlockTypes.wdTypeHeaders = 5.</summary>
    public const int WdTypeHeaders = 5;

    /// <summary>WdBuildingBlockTypes.wdTypeFooters = 6.</summary>
    public const int WdTypeFooters = 6;

    /// <summary>WdBuildingBlockTypes.wdTypeAutoText = 9.</summary>
    public const int WdTypeAutoText = 9;

    /// <summary>WdBuildingBlockTypes.wdTypeWatermarks = 10.</summary>
    public const int WdTypeWatermarks = 10;

    /// <summary>WdBuildingBlockTypes.wdTypeTextBox = 13.</summary>
    public const int WdTypeTextBox = 13;

    /// <summary>WdBuildingBlockTypes.wdTypeTables = 14.</summary>
    public const int WdTypeTables = 14;

    /// <summary>vbext_ComponentType.vbext_ct_StdModule = 1.</summary>
    public const int VbextStdModule = 1;

    /// <summary>vbext_ComponentType.vbext_ct_ClassModule = 2.</summary>
    public const int VbextClassModule = 2;

    /// <summary>vbext_ComponentType.vbext_ct_MSForm = 3.</summary>
    public const int VbextMsForm = 3;

    /// <summary>vbext_ComponentType.vbext_ct_Document = 100.</summary>
    public const int VbextDocument = 100;

    #endregion

    #region Supported extensions

    /// <summary>
    /// Image formats that can be inserted through <c>InlineShapes.AddPicture</c>.
    /// </summary>
    public static readonly string[] SupportedImageExtensions =
        [".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".emf", ".wmf", ".svg"];

    /// <summary>
    /// File extensions this server can open through Word COM automation.
    /// </summary>
    public static readonly string[] SupportedExtensions = [".docx", ".docm", ".doc", ".dotx", ".dotm", ".rtf"];

    /// <summary>
    /// Extensions treated as macro-enabled documents.
    /// </summary>
    public static readonly string[] MacroEnabledExtensions = [".docm", ".dotm"];

    #endregion
}
