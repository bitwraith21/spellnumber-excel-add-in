"""The worksheet that Excel copies into the donation reminder window."""

SHEET = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
DRAW = "http://schemas.openxmlformats.org/drawingml/2006"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
KO_FI = "https://ko-fi.com/bitwraith21"
QR_PART = "xl/media/instapay-qr.png"

PANEL_PARTS = {
    "xl/worksheets/sheet1.xml": f"""<worksheet xmlns="{SHEET}" xmlns:r="{REL}">
  <sheetPr codeName="Sheet1"/>
  <sheetViews><sheetView showGridLines="0" showRowColHeaders="0" workbookViewId="0"/></sheetViews>
  <sheetFormatPr defaultRowHeight="15"/>
  <cols><col min="1" max="1" width="4" customWidth="1"/><col min="2" max="6" width="10.5" customWidth="1"/></cols>
  <sheetData>
    <row r="1" ht="10" customHeight="1"/>
    <row r="2" ht="30" customHeight="1"><c r="B2" s="1" t="inlineStr"><is><t>Support SpellNumber</t></is></c></row>
    <row r="3" ht="21" customHeight="1"><c r="B3" s="2" t="inlineStr"><is><t>If SpellNumber helps you, consider a donation.</t></is></c></row>
    <row r="4" ht="25" customHeight="1"><c r="B4" s="3" t="inlineStr"><is><t>Donate on Ko-fi</t></is></c></row>
    <row r="5" ht="20" customHeight="1"><c r="B5" s="2" t="inlineStr"><is><t>Scan with an InstaPay-compatible banking app.</t></is></c></row>
  </sheetData>
  <mergeCells count="4"><mergeCell ref="B2:F2"/><mergeCell ref="B3:F3"/><mergeCell ref="B4:F4"/><mergeCell ref="B5:F5"/></mergeCells>
  <hyperlinks><hyperlink ref="B4" r:id="rId1" tooltip="Open Ko-fi to donate"/></hyperlinks>
  <drawing r:id="rId2"/>
</worksheet>""",
    "xl/worksheets/_rels/sheet1.xml.rels": f"""<Relationships xmlns="{PKG}">
  <Relationship Id="rId1" Type="{REL}/hyperlink" Target="{KO_FI}" TargetMode="External"/>
  <Relationship Id="rId2" Type="{REL}/drawing" Target="../drawings/drawing1.xml"/>
</Relationships>""",
    "xl/drawings/drawing1.xml": f"""<xdr:wsDr xmlns:xdr="{DRAW}/spreadsheetDrawing" xmlns:a="{DRAW}/main" xmlns:r="{REL}">
  <xdr:oneCellAnchor>
    <xdr:from><xdr:col>1</xdr:col><xdr:colOff>584200</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>12700</xdr:rowOff></xdr:from>
    <xdr:ext cx="2603500" cy="2843582"/>
    <xdr:pic>
      <xdr:nvPicPr><xdr:cNvPr id="1" name="InstaPay QR" descr="Scan with your banking app to donate via InstaPay"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>
      <xdr:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>
      <xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>
    </xdr:pic>
    <xdr:clientData/>
  </xdr:oneCellAnchor>
</xdr:wsDr>""",
    "xl/drawings/_rels/drawing1.xml.rels": f"""<Relationships xmlns="{PKG}">
  <Relationship Id="rId1" Type="{REL}/image" Target="../media/instapay-qr.png"/>
</Relationships>""",
    "xl/styles.xml": f"""<styleSheet xmlns="{SHEET}">
  <fonts count="4">
    <font><sz val="11"/><name val="Arial"/></font>
    <font><b/><sz val="19"/><color rgb="FF17364A"/><name val="Arial"/></font>
    <font><sz val="10"/><color rgb="FF344D5D"/><name val="Arial"/></font>
    <font><b/><u/><sz val="12"/><color rgb="FF005E82"/><name val="Arial"/></font>
  </fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="4">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
  </cellXfs>
  <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>""",
}
