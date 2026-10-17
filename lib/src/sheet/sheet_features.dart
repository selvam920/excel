part of excel;

/// A link attached to a cell: either an external [url] (web, mailto:, file)
/// or an internal [location] such as `'Sheet2'!A1`.
class Hyperlink extends Equatable {
  final String? url;
  final String? location;
  final String? display;
  final String? tooltip;

  const Hyperlink({this.url, this.location, this.display, this.tooltip})
      : assert(url != null || location != null);

  const Hyperlink.url(String url, {String? display, String? tooltip})
      : this(url: url, display: display, tooltip: tooltip);

  /// Jumps to [cell] (e.g. `A1`) on [sheet] inside the same workbook.
  Hyperlink.cell(String sheet, String cell, {String? display, String? tooltip})
      : this(
            location: "'${sheet.replaceAll("'", "''")}'!$cell",
            display: display,
            tooltip: tooltip);

  @override
  List<Object?> get props => [url, location, display, tooltip];
}

enum DataValidationType { list, whole, decimal, date, time, textLength, custom }

enum DataValidationOperator {
  between,
  notBetween,
  equal,
  notEqual,
  lessThan,
  lessThanOrEqual,
  greaterThan,
  greaterThanOrEqual,
}

enum DataValidationErrorStyle { stop, warning, information }

/// A data validation rule applied to the cell range [range] (e.g. `A2:A100`).
class DataValidation extends Equatable {
  final String range;
  final DataValidationType type;
  final DataValidationOperator? operator;
  final String? formula1;
  final String? formula2;
  final bool allowBlank;
  final bool showDropDown;
  final DataValidationErrorStyle errorStyle;
  final String? errorTitle;
  final String? error;
  final String? promptTitle;
  final String? prompt;

  const DataValidation({
    required this.range,
    required this.type,
    this.operator,
    this.formula1,
    this.formula2,
    this.allowBlank = true,
    this.showDropDown = true,
    this.errorStyle = DataValidationErrorStyle.stop,
    this.errorTitle,
    this.error,
    this.promptTitle,
    this.prompt,
  });

  /// Dropdown of fixed [values]. Excel caps the joined list at 255 chars;
  /// beyond that use [DataValidation.listFromRange].
  factory DataValidation.list(String range, List<String> values,
          {String? error, String? prompt}) =>
      DataValidation(
          range: range,
          type: DataValidationType.list,
          formula1: '"${values.map((v) => v.replaceAll('"', '""')).join(',')}"',
          error: error,
          prompt: prompt);

  /// Dropdown whose options come from [source], e.g. `$D$1:$D$10`.
  factory DataValidation.listFromRange(String range, String source,
          {String? error, String? prompt}) =>
      DataValidation(
          range: range,
          type: DataValidationType.list,
          formula1: source,
          error: error,
          prompt: prompt);

  factory DataValidation.wholeNumber(String range, int min, int max,
          {String? error, String? prompt}) =>
      DataValidation(
          range: range,
          type: DataValidationType.whole,
          operator: DataValidationOperator.between,
          formula1: '$min',
          formula2: '$max',
          error: error,
          prompt: prompt);

  factory DataValidation.decimal(String range, num min, num max,
          {String? error, String? prompt}) =>
      DataValidation(
          range: range,
          type: DataValidationType.decimal,
          operator: DataValidationOperator.between,
          formula1: '$min',
          formula2: '$max',
          error: error,
          prompt: prompt);

  XmlElement _toXml() {
    final attrs = <XmlAttribute>[
      XmlAttribute(XmlName('type'), type.name),
      if (errorStyle != DataValidationErrorStyle.stop)
        XmlAttribute(XmlName('errorStyle'), errorStyle.name),
      if (operator != null && operator != DataValidationOperator.between)
        XmlAttribute(XmlName('operator'), operator!.name),
      if (allowBlank) XmlAttribute(XmlName('allowBlank'), '1'),
      // The attribute is inverted in the spec: 1 *hides* the arrow.
      if (!showDropDown) XmlAttribute(XmlName('showDropDown'), '1'),
      if (prompt != null || promptTitle != null)
        XmlAttribute(XmlName('showInputMessage'), '1'),
      XmlAttribute(XmlName('showErrorMessage'), '1'),
      if (errorTitle != null) XmlAttribute(XmlName('errorTitle'), errorTitle!),
      if (error != null) XmlAttribute(XmlName('error'), error!),
      if (promptTitle != null)
        XmlAttribute(XmlName('promptTitle'), promptTitle!),
      if (prompt != null) XmlAttribute(XmlName('prompt'), prompt!),
      XmlAttribute(XmlName('sqref'), range.replaceAll(',', ' ')),
    ];
    return XmlElement(XmlName('dataValidation'), attrs, [
      if (formula1 != null)
        XmlElement(XmlName('formula1'), [], [XmlText(formula1!)]),
      if (formula2 != null)
        XmlElement(XmlName('formula2'), [], [XmlText(formula2!)]),
    ]);
  }

  static DataValidation? _fromXml(XmlElement e) {
    final sqref = e.getAttribute('sqref');
    if (sqref == null) return null;
    T? byName<T extends Enum>(List<T> values, String? name) =>
        values.firstWhereOrNull((v) => v.name == name);
    final type = byName(DataValidationType.values, e.getAttribute('type')) ??
        DataValidationType.custom;
    // operator is omitted when it is the schema default, between; it only
    // means something for the comparison types.
    final hasOperator =
        type != DataValidationType.list && type != DataValidationType.custom;
    return DataValidation(
      range: sqref,
      type: type,
      operator: byName(
              DataValidationOperator.values, e.getAttribute('operator')) ??
          (hasOperator ? DataValidationOperator.between : null),
      formula1: e.getElement('formula1')?.innerText,
      formula2: e.getElement('formula2')?.innerText,
      allowBlank: e.getAttribute('allowBlank') == '1',
      showDropDown: e.getAttribute('showDropDown') != '1',
      errorStyle: byName(
              DataValidationErrorStyle.values, e.getAttribute('errorStyle')) ??
          DataValidationErrorStyle.stop,
      errorTitle: e.getAttribute('errorTitle'),
      error: e.getAttribute('error'),
      promptTitle: e.getAttribute('promptTitle'),
      prompt: e.getAttribute('prompt'),
    );
  }

  @override
  List<Object?> get props => [
        range,
        type,
        operator,
        formula1,
        formula2,
        allowBlank,
        showDropDown,
        errorStyle,
        errorTitle,
        error,
        promptTitle,
        prompt
      ];
}

/// Locks the sheet. Each `allowX` flag lets users still do X while protected.
class SheetProtection extends Equatable {
  final String? password;
  final bool allowSelectLockedCells;
  final bool allowSelectUnlockedCells;
  final bool allowFormatCells;
  final bool allowFormatColumns;
  final bool allowFormatRows;
  final bool allowInsertRows;
  final bool allowInsertColumns;
  final bool allowDeleteRows;
  final bool allowDeleteColumns;
  final bool allowSort;
  final bool allowAutoFilter;

  /// Legacy 16-bit hash read from an existing file, kept so re-saving does
  /// not silently drop the password.
  final String? _hash;

  const SheetProtection({
    this.password,
    this.allowSelectLockedCells = true,
    this.allowSelectUnlockedCells = true,
    this.allowFormatCells = false,
    this.allowFormatColumns = false,
    this.allowFormatRows = false,
    this.allowInsertRows = false,
    this.allowInsertColumns = false,
    this.allowDeleteRows = false,
    this.allowDeleteColumns = false,
    this.allowSort = false,
    this.allowAutoFilter = false,
  }) : _hash = null;

  const SheetProtection._parsed(
    this._hash, {
    required this.allowSelectLockedCells,
    required this.allowSelectUnlockedCells,
    required this.allowFormatCells,
    required this.allowFormatColumns,
    required this.allowFormatRows,
    required this.allowInsertRows,
    required this.allowInsertColumns,
    required this.allowDeleteRows,
    required this.allowDeleteColumns,
    required this.allowSort,
    required this.allowAutoFilter,
  }) : password = null;

  /// ECMA-376 Part 4 §14.7.1 legacy password hash.
  static String _legacyHash(String password) {
    var hash = 0;
    final chars = password.codeUnits;
    for (var i = chars.length - 1; i >= 0; i--) {
      hash = ((hash >> 14) & 1) | ((hash << 1) & 0x7fff);
      hash ^= chars[i];
    }
    hash = ((hash >> 14) & 1) | ((hash << 1) & 0x7fff);
    hash ^= chars.length;
    hash ^= 0xCE4B;
    return hash.toRadixString(16).toUpperCase().padLeft(4, '0');
  }

  XmlElement _toXml() {
    // In the XML every flag means "this action is protected", the inverse of
    // allowX -- except the two select flags, which keep their own sense.
    String inv(bool allowed) => allowed ? '0' : '1';
    final hash = password != null ? _legacyHash(password!) : _hash;
    return XmlElement(XmlName('sheetProtection'), [
      if (hash != null) XmlAttribute(XmlName('password'), hash),
      XmlAttribute(XmlName('sheet'), '1'),
      XmlAttribute(XmlName('objects'), '1'),
      XmlAttribute(XmlName('scenarios'), '1'),
      XmlAttribute(XmlName('formatCells'), inv(allowFormatCells)),
      XmlAttribute(XmlName('formatColumns'), inv(allowFormatColumns)),
      XmlAttribute(XmlName('formatRows'), inv(allowFormatRows)),
      XmlAttribute(XmlName('insertColumns'), inv(allowInsertColumns)),
      XmlAttribute(XmlName('insertRows'), inv(allowInsertRows)),
      XmlAttribute(XmlName('deleteColumns'), inv(allowDeleteColumns)),
      XmlAttribute(XmlName('deleteRows'), inv(allowDeleteRows)),
      XmlAttribute(XmlName('selectLockedCells'), inv(allowSelectLockedCells)),
      XmlAttribute(XmlName('sort'), inv(allowSort)),
      XmlAttribute(XmlName('autoFilter'), inv(allowAutoFilter)),
      XmlAttribute(
          XmlName('selectUnlockedCells'), inv(allowSelectUnlockedCells)),
    ]);
  }

  static SheetProtection? _fromXml(XmlElement e) {
    if (e.getAttribute('sheet') != '1') return null;
    // Absent attributes take the schema defaults (formatting etc. protected,
    // selection allowed).
    bool allowed(String name, {bool protectedByDefault = true}) {
      final v = e.getAttribute(name);
      return v == null ? !protectedByDefault : !(v == '1' || v == 'true');
    }

    return SheetProtection._parsed(
      e.getAttribute('password'),
      allowSelectLockedCells:
          allowed('selectLockedCells', protectedByDefault: false),
      allowSelectUnlockedCells:
          allowed('selectUnlockedCells', protectedByDefault: false),
      allowFormatCells: allowed('formatCells'),
      allowFormatColumns: allowed('formatColumns'),
      allowFormatRows: allowed('formatRows'),
      allowInsertRows: allowed('insertRows'),
      allowInsertColumns: allowed('insertColumns'),
      allowDeleteRows: allowed('deleteRows'),
      allowDeleteColumns: allowed('deleteColumns'),
      allowSort: allowed('sort'),
      allowAutoFilter: allowed('autoFilter'),
    );
  }

  @override
  List<Object?> get props => [
        password,
        _hash,
        allowSelectLockedCells,
        allowSelectUnlockedCells,
        allowFormatCells,
        allowFormatColumns,
        allowFormatRows,
        allowInsertRows,
        allowInsertColumns,
        allowDeleteRows,
        allowDeleteColumns,
        allowSort,
        allowAutoFilter
      ];
}

enum PageOrientation { portrait, landscape }

/// Common paper sizes, valued by their SpreadsheetML `paperSize` code.
enum PaperSize {
  letter(1),
  legal(5),
  a3(8),
  a4(9),
  a5(11);

  final int code;
  const PaperSize(this.code);
}

/// Print settings for a sheet. Margins are in inches.
class PageSetup extends Equatable {
  final PageOrientation? orientation;
  final PaperSize? paperSize;

  /// Print scale in percent (10-400). Ignored when [fitToWidth] or
  /// [fitToHeight] is set.
  final int? scale;

  /// Fit the printout to this many pages wide / tall; 0 means "automatic".
  final int? fitToWidth;
  final int? fitToHeight;

  final double marginLeft;
  final double marginRight;
  final double marginTop;
  final double marginBottom;
  final double marginHeader;
  final double marginFooter;

  final bool printGridLines;
  final bool printHeadings;
  final bool centerHorizontally;
  final bool centerVertically;

  const PageSetup({
    this.orientation,
    this.paperSize,
    this.scale,
    this.fitToWidth,
    this.fitToHeight,
    this.marginLeft = 0.7,
    this.marginRight = 0.7,
    this.marginTop = 0.75,
    this.marginBottom = 0.75,
    this.marginHeader = 0.3,
    this.marginFooter = 0.3,
    this.printGridLines = false,
    this.printHeadings = false,
    this.centerHorizontally = false,
    this.centerVertically = false,
  });

  bool get fitToPage => fitToWidth != null || fitToHeight != null;

  XmlElement? _printOptionsXml() {
    final attrs = <XmlAttribute>[
      if (centerHorizontally) XmlAttribute(XmlName('horizontalCentered'), '1'),
      if (centerVertically) XmlAttribute(XmlName('verticalCentered'), '1'),
      if (printHeadings) XmlAttribute(XmlName('headings'), '1'),
      if (printGridLines) XmlAttribute(XmlName('gridLines'), '1'),
    ];
    return attrs.isEmpty ? null : XmlElement(XmlName('printOptions'), attrs);
  }

  XmlElement _pageMarginsXml() => XmlElement(XmlName('pageMargins'), [
        XmlAttribute(XmlName('left'), '$marginLeft'),
        XmlAttribute(XmlName('right'), '$marginRight'),
        XmlAttribute(XmlName('top'), '$marginTop'),
        XmlAttribute(XmlName('bottom'), '$marginBottom'),
        XmlAttribute(XmlName('header'), '$marginHeader'),
        XmlAttribute(XmlName('footer'), '$marginFooter'),
      ]);

  XmlElement _pageSetupXml() => XmlElement(XmlName('pageSetup'), [
        if (paperSize != null)
          XmlAttribute(XmlName('paperSize'), '${paperSize!.code}'),
        if (scale != null) XmlAttribute(XmlName('scale'), '$scale'),
        if (fitToWidth != null)
          XmlAttribute(XmlName('fitToWidth'), '$fitToWidth'),
        if (fitToHeight != null)
          XmlAttribute(XmlName('fitToHeight'), '$fitToHeight'),
        if (orientation != null)
          XmlAttribute(XmlName('orientation'), orientation!.name),
      ]);

  static PageSetup? _fromXml(XmlElement worksheet) {
    final setup = worksheet.getElement('pageSetup');
    final margins = worksheet.getElement('pageMargins');
    final options = worksheet.getElement('printOptions');
    if (setup == null && margins == null && options == null) return null;

    double margin(String name, double fallback) =>
        double.tryParse(margins?.getAttribute(name) ?? '') ?? fallback;
    bool option(String name) {
      final v = options?.getAttribute(name);
      return v == '1' || v == 'true';
    }

    final fitToPage = worksheet
            .getElement('sheetPr')
            ?.getElement('pageSetUpPr')
            ?.getAttribute('fitToPage') ==
        '1';
    int? intAttr(String name) => int.tryParse(setup?.getAttribute(name) ?? '');
    final paperCode = intAttr('paperSize');

    return PageSetup(
      orientation: PageOrientation.values
          .firstWhereOrNull((o) => o.name == setup?.getAttribute('orientation')),
      paperSize: PaperSize.values.firstWhereOrNull((p) => p.code == paperCode),
      scale: intAttr('scale'),
      // The schema default for both is 1 when fitToPage is on.
      fitToWidth: fitToPage ? (intAttr('fitToWidth') ?? 1) : null,
      fitToHeight: fitToPage ? (intAttr('fitToHeight') ?? 1) : null,
      marginLeft: margin('left', 0.7),
      marginRight: margin('right', 0.7),
      marginTop: margin('top', 0.75),
      marginBottom: margin('bottom', 0.75),
      marginHeader: margin('header', 0.3),
      marginFooter: margin('footer', 0.3),
      printGridLines: option('gridLines'),
      printHeadings: option('headings'),
      centerHorizontally: option('horizontalCentered'),
      centerVertically: option('verticalCentered'),
    );
  }

  @override
  List<Object?> get props => [
        orientation,
        paperSize,
        scale,
        fitToWidth,
        fitToHeight,
        marginLeft,
        marginRight,
        marginTop,
        marginBottom,
        marginHeader,
        marginFooter,
        printGridLines,
        printHeadings,
        centerHorizontally,
        centerVertically
      ];
}

/// CT_Worksheet children in schema order. Excel rejects a sheet whose
/// children are out of this order, so new elements are slotted by it.
const _worksheetChildOrder = <String>[
  'sheetPr',
  'dimension',
  'sheetViews',
  'sheetFormatPr',
  'cols',
  'sheetData',
  'sheetCalcPr',
  'sheetProtection',
  'protectedRanges',
  'scenarios',
  'autoFilter',
  'sortState',
  'dataConsolidate',
  'customSheetViews',
  'mergeCells',
  'phoneticPr',
  'conditionalFormatting',
  'dataValidations',
  'hyperlinks',
  'printOptions',
  'pageMargins',
  'pageSetup',
  'headerFooter',
  'rowBreaks',
  'colBreaks',
  'customProperties',
  'cellWatches',
  'ignoredErrors',
  'smartTags',
  'drawing',
  'legacyDrawing',
  'legacyDrawingHF',
  'drawingHF',
  'picture',
  'oleObjects',
  'controls',
  'webPublishItems',
  'tableParts',
  'extLst',
];

/// Replaces the worksheet child named [name] with [element] (or just removes
/// it when [element] is null), keeping schema order.
void _replaceWorksheetChild(
    XmlElement worksheet, String name, XmlElement? element) {
  worksheet.children
      .removeWhere((n) => n is XmlElement && n.name.local == name);
  if (element == null) return;

  final rank = _worksheetChildOrder.indexOf(name);
  final follower = worksheet.children.whereType<XmlElement>().firstWhereOrNull(
      (e) => _worksheetChildOrder.indexOf(e.name.local) > rank);
  if (follower == null) {
    worksheet.children.add(element);
  } else {
    worksheet.children.insert(worksheet.children.indexOf(follower), element);
  }
}

const _hyperlinkRelType =
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink';
const _relNamespace =
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

String _sheetRelsPath(String sheetPath) {
  final slash = sheetPath.lastIndexOf('/');
  return '${sheetPath.substring(0, slash)}/_rels/${sheetPath.substring(slash + 1)}.rels';
}
