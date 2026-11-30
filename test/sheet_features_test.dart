import 'dart:convert';
import 'package:archive/archive.dart';
import 'package:excel/excel.dart';
import 'package:test/test.dart';
import 'package:xml/xml.dart';

Excel roundTrip(Excel excel) => Excel.decodeBytes(excel.save()!);

XmlElement worksheetXml(List<int> bytes) {
  final archive = ZipDecoder().decodeBytes(bytes);
  final file = archive.findFile('xl/worksheets/sheet1.xml')!;
  return XmlDocument.parse(utf8.decode(file.content)).rootElement;
}

void main() {
  late Excel excel;
  late Sheet sheet;

  setUp(() {
    excel = Excel.createExcel();
    sheet = excel['Sheet1'];
    sheet.appendRow([TextCellValue('Name'), TextCellValue('Status')]);
  });

  test('control characters are dropped so Excel can read the strings', () {
    // A GS from a scanned barcode, a vertical tab, a NUL and a lone
    // surrogate: each one is illegal XML and made Excel discard every text
    // cell. Tab, newline, CR and a real emoji pair must survive.
    sheet.appendRow([
      TextCellValue('8901\u001D234\u000B\u0000x\uD800y'),
      TextCellValue('a\tb\nc\rd \u{1F600}'),
    ]);

    final bytes = excel.save()!;
    final archive = ZipDecoder().decodeBytes(bytes);
    final sst = utf8.decode(archive.findFile('xl/sharedStrings.xml')!.content);
    expect(RegExp('[\\x00-\\x08\\x0B\\x0C\\x0E-\\x1F]').hasMatch(sst), isFalse);
    expect(() => XmlDocument.parse(sst), returnsNormally);

    final back = Excel.decodeBytes(bytes)['Sheet1'];
    expect(
        back.cell(CellIndex.indexByString('A2')).value.toString(), '8901234xy');
    expect(back.cell(CellIndex.indexByString('B2')).value.toString(),
        'a\tb\nc\rd \u{1F600}');
  });

  test('hyperlinks round-trip, external and internal', () {
    sheet.setHyperlink(CellIndex.indexByString('A1'),
        Hyperlink.url('https://example.com', tooltip: 'Go'));
    sheet.setHyperlink(
        CellIndex.indexByString('B1'), Hyperlink.cell('Sheet1', 'A1'));

    final back = roundTrip(excel)['Sheet1'].hyperlinks;
    expect(back[CellIndex.indexByString('A1')],
        Hyperlink.url('https://example.com', tooltip: 'Go'));
    expect(back[CellIndex.indexByString('B1')]!.location, "'Sheet1'!A1");

    // Saving twice must not duplicate relationships.
    final again = roundTrip(roundTrip(excel));
    expect(again['Sheet1'].hyperlinks, hasLength(2));
  });

  test('autofilter, validation, protection, page setup round-trip', () {
    sheet.setAutoFilter(
        CellIndex.indexByString('A1'), CellIndex.indexByString('B1'));
    sheet.addDataValidation(
        DataValidation.list('B2:B100', ['Open', 'Closed'], error: 'Pick one'));
    sheet.addDataValidation(DataValidation.wholeNumber('C2:C100', 1, 10));
    sheet.protection = SheetProtection(password: 'secret', allowSort: true);
    sheet.pageSetup = PageSetup(
        orientation: PageOrientation.landscape,
        paperSize: PaperSize.a4,
        fitToWidth: 1,
        fitToHeight: 0,
        printGridLines: true);
    sheet.merge(CellIndex.indexByString('D1'), CellIndex.indexByString('E1'));

    final bytes = excel.save()!;
    final back = Excel.decodeBytes(bytes)['Sheet1'];
    expect(back.autoFilter, 'A1:B1');
    expect(back.dataValidations, sheet.dataValidations);
    expect(back.protection!.allowSort, isTrue);
    expect(back.protection!.allowFormatCells, isFalse);
    expect(back.pageSetup, sheet.pageSetup);

    // Children must follow CT_Worksheet order or Excel reports damage.
    final names = worksheetXml(bytes)
        .childElements
        .map((e) => e.name.local)
        .where((n) => [
              'sheetData',
              'sheetProtection',
              'autoFilter',
              'mergeCells',
              'dataValidations',
              'printOptions',
              'pageMargins',
              'pageSetup'
            ].contains(n))
        .toList();
    expect(names, [
      'sheetData',
      'sheetProtection',
      'autoFilter',
      'mergeCells',
      'dataValidations',
      'printOptions',
      'pageMargins',
      'pageSetup'
    ]);
  });

  test('clearing features removes them', () {
    sheet.setAutoFilter(CellIndex.indexByString('A1'));
    sheet.protection = SheetProtection();
    final reopened = roundTrip(excel);
    reopened['Sheet1']
      ..setAutoFilter(null)
      ..protection = null;
    final back = roundTrip(reopened)['Sheet1'];
    expect(back.autoFilter, isNull);
    expect(back.protection, isNull);
  });
}
