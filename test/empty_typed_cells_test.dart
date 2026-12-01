import 'dart:convert';
import 'package:archive/archive.dart';
import 'package:excel/excel.dart';
import 'package:test/test.dart';
import 'package:xml/xml.dart';

/// A saved workbook with [rowXml] added to Sheet1 -- typed cells written the
/// way other tools write them, which this package's own writer never does.
List<int> withRow(String rowXml) {
  final excel = Excel.createExcel();
  excel['Sheet1'].updateCell(
      CellIndex.indexByString('A1'), TextCellValue('Name'));
  final source = ZipDecoder().decodeBytes(excel.save()!);

  final out = Archive();
  for (final file in source.files) {
    if (file.name == 'xl/worksheets/sheet1.xml') {
      final doc = XmlDocument.parse(utf8.decode(file.content));
      doc
          .findAllElements('sheetData')
          .first
          .children
          .add(XmlDocumentFragment.parse(rowXml).firstElementChild!.copy());
      out.addFile(ArchiveFile.string(file.name, doc.toXmlString()));
    } else {
      out.addFile(ArchiveFile(file.name, file.size, file.content));
    }
  }
  return ZipEncoder().encode(out)!;
}

void main() {
  test('typed cells with no value read as blank, not a crash', () {
    final excel = Excel.decodeBytes(withRow('<row r="2">'
        '<c r="A2" t="inlineStr"><is/></c>'
        '<c r="B2" t="s"/>'
        '<c r="C2" t="b"/>'
        '<c r="D2" t="str"/>'
        '<c r="E2" t="s"><v>999</v></c>'
        '<c r="F2" t="n"><v>5</v></c>'
        '</row>'));

    final sheet = excel['Sheet1'];
    for (final ref in ['A2', 'B2', 'C2', 'D2', 'E2']) {
      expect(sheet.cell(CellIndex.indexByString(ref)).value, isNull,
          reason: ref);
    }
    expect(sheet.cell(CellIndex.indexByString('F2')).value, IntCellValue(5));
    expect(sheet.cell(CellIndex.indexByString('A1')).value,
        TextCellValue('Name'));
  });

  test('a rich-text inline string reads every run', () {
    final excel = Excel.decodeBytes(withRow('<row r="2">'
        '<c r="A2" t="inlineStr"><is>'
        '<r><t>Dar</t></r><r><t xml:space="preserve">tonico</t></r>'
        '</is></c>'
        '</row>'));

    expect(excel['Sheet1'].cell(CellIndex.indexByString('A2')).value,
        TextCellValue('Dartonico'));
  });
}
