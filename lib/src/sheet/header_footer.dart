part of excel;

class HeaderFooter {
  bool? alignWithMargins;
  bool? differentFirst;
  bool? differentOddEven;
  bool? scaleWithDoc;

  String? evenFooter;
  String? evenHeader;
  String? firstFooter;
  String? firstHeader;
  String? oddFooter;
  String? oddHeader;

  HeaderFooter({
    this.alignWithMargins,
    this.differentFirst,
    this.differentOddEven,
    this.scaleWithDoc,
    this.evenFooter,
    this.evenHeader,
    this.firstFooter,
    this.firstHeader,
    this.oddFooter,
    this.oddHeader,
  });

  XmlNode toXmlElement() {
    final attributes = <XmlAttribute>[];
    if (alignWithMargins != null) {
      attributes.add(XmlAttribute(
          XmlName("alignWithMargins"), alignWithMargins.toString()));
    }
    if (differentFirst != null) {
      attributes.add(
          XmlAttribute(XmlName("differentFirst"), differentFirst.toString()));
    }
    if (differentOddEven != null) {
      attributes.add(XmlAttribute(
          XmlName("differentOddEven"), differentOddEven.toString()));
    }
    if (scaleWithDoc != null) {
      attributes
          .add(XmlAttribute(XmlName("scaleWithDoc"), scaleWithDoc.toString()));
    }

    // CT_HeaderFooter is a sequence, so the odd pair leads and the first pair
    // trails. Written in any other order Excel rejects the whole workbook as
    // damaged rather than skipping the header.
    final children = <XmlNode>[];
    void put(String name, String? value) {
      if (value == null) return;
      children.add(XmlElement(
          XmlName(name), [], [XmlText(_xmlSafe(value.simplifyText()))]));
    }

    put("oddHeader", oddHeader);
    put("oddFooter", oddFooter);
    put("evenHeader", evenHeader);
    put("evenFooter", evenFooter);
    put("firstHeader", firstHeader);
    put("firstFooter", firstFooter);

    return XmlElement(XmlName("headerFooter"), attributes, children);
  }

  static HeaderFooter fromXmlElement(XmlElement headerFooterElement) {
    return HeaderFooter(
        alignWithMargins:
            headerFooterElement.getAttribute("alignWithMargins")?.parseBool(),
        differentFirst:
            headerFooterElement.getAttribute("differentFirst")?.parseBool(),
        differentOddEven:
            headerFooterElement.getAttribute("differentOddEven")?.parseBool(),
        scaleWithDoc:
            headerFooterElement.getAttribute("scaleWithDoc")?.parseBool(),
        evenHeader: headerFooterElement.getElement("evenHeader")?.innerText,
        evenFooter: headerFooterElement.getElement("evenFooter")?.innerText,
        firstHeader: headerFooterElement.getElement("firstHeader")?.innerText,
        firstFooter: headerFooterElement.getElement("firstFooter")?.innerText,
        oddFooter: headerFooterElement.getElement("oddFooter")?.innerText,
        oddHeader: headerFooterElement.getElement("oddHeader")?.innerText);
  }
}

extension BoolParsing on String {
  bool parseBool() {
    var value = this.toLowerCase();
    if (value == 'true' || value == '1') {
      return true;
    } else if (value == 'false' || value == '0') {
      return false;
    }

    throw '"$this" can not be parsed to boolean.';
  }

  /// Normalises header/footer text to its unescaped form.
  ///
  /// The result is handed to [XmlText], which escapes on serialization, so
  /// escaping here as well wrote `&amp;amp;` and Excel printed the entity
  /// instead of reading `&` as the start of a field code -- `&L`, `&P`, `&D`.
  /// Decoding `&amp;` last leaves an escaped `&amp;quot;` as literal `&quot;`.
  String simplifyText() => replaceAll('&quot;', '"').replaceAll('&amp;', '&');
}
