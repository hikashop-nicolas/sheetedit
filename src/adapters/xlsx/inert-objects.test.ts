import { describe, expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { readWorkbook, writeWorkbook } from "../../core/workbook";
import { shapeSvg } from "../../core/ui/shape-layer";

// Things a workbook carries that sheetedit used to keep but not show: embedded OLE objects,
// SmartArt, WordArt, vendor ActiveX controls and external data ranges. Each is built here from
// ECMA-376 Part 1 as the smallest package that carries it.

const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const SS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const PKG = "http://schemas.openxmlformats.org/package/2006/relationships";
// A 1x1 PNG: the preview picture.
const PNG = Uint8Array.from(atob("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=="), (c) => c.charCodeAt(0));

const rels = (items: [string, string, string][]): Uint8Array =>
  strToU8(`<Relationships xmlns="${PKG}">${items.map(([id, type, target]) => `<Relationship Id="${id}" Type="${type}" Target="${target}"/>`).join("")}</Relationships>`);

function pkg(sheetBody: string, extra: Record<string, Uint8Array>, sheetRels: [string, string, string][] = []): Uint8Array {
  return zipSync({
    "[Content_Types].xml": strToU8(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>`),
    "_rels/.rels": rels([["rId1", `${R}/officeDocument`, "xl/workbook.xml"]]),
    "xl/workbook.xml": strToU8(`<workbook xmlns="${SS}" xmlns:r="${R}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`),
    "xl/_rels/workbook.xml.rels": rels([["rId1", `${R}/worksheet`, "worksheets/sheet1.xml"]]),
    "xl/worksheets/sheet1.xml": strToU8(`<worksheet xmlns="${SS}" xmlns:r="${R}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:xdr="${XDR}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>${sheetBody}</worksheet>`),
    "xl/styles.xml": strToU8(`<styleSheet xmlns="${SS}"/>`),
    ...(sheetRels.length ? { "xl/worksheets/_rels/sheet1.xml.rels": rels(sheetRels) } : {}),
    ...extra,
  });
}

const fromTo = (c1: number, r1: number, c2: number, r2: number, p = "xdr:"): string =>
  `<${p}from><${p}col>${c1}</${p}col><${p}colOff>0</${p}colOff><${p}row>${r1}</${p}row><${p}rowOff>0</${p}rowOff></${p}from>` +
  `<${p}to><${p}col>${c2}</${p}col><${p}colOff>0</${p}colOff><${p}row>${r2}</${p}row><${p}rowOff>0</${p}rowOff></${p}to>`;

const vml = (shapes: string): Uint8Array => strToU8(
  `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">${shapes}</xml>`);
const vmlShape = (id: number, relid: string, anchor: string): string =>
  `<v:shape id="_x0000_s${id}" type="#_x0000_t75"><v:imagedata o:relid="${relid}" o:title=""/><x:ClientData ObjectType="Pict"><x:SizeWithCells/><x:Anchor>${anchor}</x:Anchor><x:CF>Pict</x:CF></x:ClientData></v:shape>`;

describe("embedded OLE objects", () => {
  // The Excel 2010+ shape: objectPr carries the anchor and the preview; the VML shape and a
  // hidden DrawingML twin carry the same placement for older readers.
  function modern(): Uint8Array {
    const ole = `<oleObjects><mc:AlternateContent><mc:Choice Requires="x14"><oleObject progId="Word.Document.12" shapeId="1025" r:id="rId3"><objectPr defaultSize="0" r:id="rId4"><anchor moveWithCells="1">${fromTo(1, 2, 4, 8)}</anchor></objectPr></oleObject></mc:Choice><mc:Fallback><oleObject progId="Word.Document.12" shapeId="1025" r:id="rId3"/></mc:Fallback></mc:AlternateContent></oleObjects>`;
    const twin = `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14"><xdr:twoCellAnchor>${fromTo(1, 2, 4, 8)}<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="1025" name="Object 1" hidden="1"><a:extLst><a:ext uri="{63B3BB69-23CF-44E3-9099-C40C66FF867C}"><a14:compatExt spid="_x0000_s1025"/></a:ext></a:extLst></xdr:cNvPr><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp><xdr:clientData/></xdr:twoCellAnchor></mc:Choice><mc:Fallback/></mc:AlternateContent>`;
    return pkg(`<drawing r:id="rId1"/><legacyDrawing r:id="rId2"/>${ole}`, {
      "xl/drawings/drawing1.xml": strToU8(`<xdr:wsDr xmlns:xdr="${XDR}" xmlns:a="${A}">${twin}</xdr:wsDr>`),
      "xl/drawings/vmlDrawing1.vml": vml(vmlShape(1025, "rId1", "1, 0, 2, 0, 4, 0, 8, 0")),
      "xl/drawings/_rels/vmlDrawing1.vml.rels": rels([["rId1", `${R}/image`, "../media/image1.png"]]),
      "xl/embeddings/Microsoft_Word_Document1.docx": strToU8("not really a docx"),
      "xl/media/image1.png": PNG,
    }, [
      ["rId1", `${R}/drawing`, "../drawings/drawing1.xml"],
      ["rId2", `${R}/vmlDrawing`, "../drawings/vmlDrawing1.vml"],
      ["rId3", `${R}/package`, "../embeddings/Microsoft_Word_Document1.docx"],
      ["rId4", `${R}/image`, "../media/image1.png"],
    ]);
  }

  it("reads the object, its anchor and its preview picture", () => {
    const wb = readWorkbook(modern());
    const [o] = wb.sheets[0]!.oleObjects ?? [];
    expect(o?.progId).toBe("Word.Document.12");
    expect(o?.shapeId).toBe("1025");
    expect(o?.anchor).toMatchObject({ fromCol: 2, fromRow: 3, toCol: 5, toRow: 9 });
    expect(o?.dataUri?.startsWith("data:image/png;base64,")).toBe(true);
    expect(o?.vmlPath).toBe("xl/drawings/vmlDrawing1.vml");
    expect(o?.drawingPath).toBe("xl/drawings/drawing1.xml");
    // Not a picture and not a shape: it is not drawn twice.
    expect(wb.sheets[0]!.images ?? []).toHaveLength(0);
    expect(wb.sheets[0]!.shapes ?? []).toHaveLength(0);
  });

  it("an unmoved object leaves every part byte for byte", () => {
    const src = modern();
    const before = unzipSync(src);
    const after = unzipSync(writeWorkbook(readWorkbook(src)));
    for (const p of Object.keys(before)) expect(strFromU8(after[p]!), p).toBe(strFromU8(before[p]!));
  });

  it("a move rewrites all three anchors and nothing else", () => {
    const src = modern();
    const before = unzipSync(src);
    const wb = readWorkbook(src);
    const o = wb.sheets[0]!.oleObjects![0]!;
    o.anchor = { fromCol: 3, fromRow: 4, fromColOff: 10, fromRowOff: 5, toCol: 6, toRow: 10, toColOff: 0, toRowOff: 0 };
    o.dirty = true;
    const out = unzipSync(writeWorkbook(wb));
    const sheetXml = strFromU8(out["xl/worksheets/sheet1.xml"]!);
    expect(sheetXml).toMatch(/<objectPr[^>]*><anchor[^>]*><xdr:from><xdr:col>2<\/xdr:col><xdr:colOff>95250<\/xdr:colOff><xdr:row>3<\/xdr:row>/);
    expect(strFromU8(out["xl/drawings/vmlDrawing1.vml"]!)).toContain("<x:Anchor>2, 10, 3, 5, 5, 0, 9, 0</x:Anchor>");
    expect(strFromU8(out["xl/drawings/drawing1.xml"]!)).toMatch(/<xdr:from><xdr:col>2<\/xdr:col><xdr:colOff>95250<\/xdr:colOff>/);
    // The object itself and its preview are untouched.
    expect(out["xl/embeddings/Microsoft_Word_Document1.docx"]).toEqual(before["xl/embeddings/Microsoft_Word_Document1.docx"]);
    expect(out["xl/media/image1.png"]).toEqual(before["xl/media/image1.png"]);
    // Read back, it is where it was put.
    expect(readWorkbook(zipSync(out)).sheets[0]!.oleObjects![0]!.anchor).toMatchObject({ fromCol: 3, fromRow: 4, toCol: 6, toRow: 10 });
  });

  it("places a legacy object (no objectPr) through its VML shape", () => {
    const src = pkg(`<legacyDrawing r:id="rId2"/><oleObjects><oleObject progId="Package" shapeId="1026" r:id="rId3"/></oleObjects>`, {
      "xl/drawings/vmlDrawing1.vml": vml(vmlShape(1026, "rId7", "0, 0, 11, 0, 0, 42, 13, 3")),
      "xl/drawings/_rels/vmlDrawing1.vml.rels": rels([["rId7", `${R}/image`, "../media/image2.png"]]),
      "xl/embeddings/oleObject1.bin": strToU8("ole"),
      "xl/media/image2.png": PNG,
    }, [["rId2", `${R}/vmlDrawing`, "../drawings/vmlDrawing1.vml"], ["rId3", `${R}/oleObject`, "../embeddings/oleObject1.bin"]]);
    const [o] = readWorkbook(src).sheets[0]!.oleObjects ?? [];
    expect(o?.progId).toBe("Package");
    expect(o?.anchor).toMatchObject({ fromCol: 1, fromRow: 12, toCol: 1, toColOff: 42, toRow: 14, toRowOff: 3 });
    expect(o?.dataUri).toMatch(/^data:image\/png/);
  });
});

describe("SmartArt", () => {
  function smartArt(): Uint8Array {
    const frame = `<xdr:twoCellAnchor>${fromTo(1, 1, 8, 15)}<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Diagram 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:relIds xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:r="${R}" r:dm="rId1" r:lo="rId2" r:qs="rId3" r:cs="rId4"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`;
    const DGM = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
    const DSP = "http://schemas.microsoft.com/office/drawing/2008/diagram";
    const data = `<dgm:dataModel xmlns:dgm="${DGM}" xmlns:a="${A}"><dgm:ptLst><dgm:pt modelId="{1}" type="doc"/><dgm:pt modelId="{2}"><dgm:t><a:bodyPr/><a:p><a:r><a:t>Plan</a:t></a:r></a:p></dgm:t></dgm:pt></dgm:ptLst><dgm:extLst><a:ext uri="http://schemas.microsoft.com/office/drawing/2008/diagram"><dsp:dataModelExt xmlns:dsp="${DSP}" relId="rId6" minVer="http://schemas.openxmlformats.org/drawingml/2006/diagram"/></a:ext></dgm:extLst></dgm:dataModel>`;
    const sp = (x: number, text: string) => `<dsp:sp modelId="{${x}}"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr><a:xfrm><a:off x="${x * 952500}" y="476250"/><a:ext cx="1905000" cy="952500"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></dsp:spPr><dsp:style><a:lnRef idx="2"><a:scrgbClr r="0" g="0" b="0"/></a:lnRef><a:fillRef idx="1"><a:scrgbClr r="0" g="0" b="0"/></a:fillRef><a:effectRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:effectRef><a:fontRef idx="minor"><a:srgbClr val="FFFFFF"/></a:fontRef></dsp:style><dsp:txBody><a:bodyPr/><a:p><a:r><a:rPr lang="en-US" sz="1800"/><a:t>${text}</a:t></a:r></a:p></dsp:txBody><dsp:txXfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></dsp:txXfrm></dsp:sp>`;
    const cache = `<dsp:drawing xmlns:dsp="${DSP}" xmlns:a="${A}"><dsp:spTree><dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/>${sp(0, "Plan")}${sp(3, "Build")}</dsp:spTree></dsp:drawing>`;
    return pkg(`<drawing r:id="rId1"/>`, {
      "xl/drawings/drawing1.xml": strToU8(`<xdr:wsDr xmlns:xdr="${XDR}" xmlns:a="${A}">${frame}</xdr:wsDr>`),
      "xl/drawings/_rels/drawing1.xml.rels": rels([
        ["rId1", `${R}/diagramData`, "../diagrams/data1.xml"],
        ["rId2", `${R}/diagramLayout`, "../diagrams/layout1.xml"],
        ["rId6", "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing", "../diagrams/drawing1.xml"],
      ]),
      "xl/diagrams/data1.xml": strToU8(data),
      "xl/diagrams/layout1.xml": strToU8(`<dgm:layoutDef xmlns:dgm="${DGM}"/>`),
      "xl/diagrams/drawing1.xml": strToU8(cache),
    }, [["rId1", `${R}/drawing`, "../drawings/drawing1.xml"]]);
  }

  it("draws the diagram from its cached drawing, read-only, placed inside the frame", () => {
    const shapes = readWorkbook(smartArt()).sheets[0]!.shapes ?? [];
    expect(shapes.map((s) => s.text)).toEqual(["Plan", "Build"]);
    expect(shapes[0]).toMatchObject({ geom: "roundRect", fill: "#4472c4", readOnly: true, textColor: "#FFFFFF", textSize: 18 });
    expect(shapes[0]!.inFrame).toEqual({ x: 0, y: 50, w: 200, h: 100 });
    expect(shapes[1]!.inFrame!.x).toBe(300);
    expect(shapes[0]!.anchor).toMatchObject({ fromCol: 2, fromRow: 2 });
    expect(shapes[0]!.anchorIndex).toBeUndefined();
  });

  it("keeps every diagram part byte for byte", () => {
    const src = smartArt();
    const before = unzipSync(src);
    const after = unzipSync(writeWorkbook(readWorkbook(src)));
    for (const p of Object.keys(before)) expect(strFromU8(after[p]!), p).toBe(strFromU8(before[p]!));
  });
});

describe("WordArt", () => {
  const wordArt = (warp: string) => pkg(`<drawing r:id="rId1"/>`, {
    "xl/drawings/drawing1.xml": strToU8(`<xdr:wsDr xmlns:xdr="${XDR}" xmlns:a="${A}"><xdr:twoCellAnchor>${fromTo(1, 1, 6, 5)}<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="2" name="WordArt 1"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></xdr:spPr><xdr:txBody><a:bodyPr wrap="none"><a:prstTxWarp prst="${warp}"><a:avLst/></a:prstTxWarp><a:spAutoFit/></a:bodyPr><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="4000" b="1"><a:ln w="12700"><a:solidFill><a:srgbClr val="C00000"/></a:solidFill></a:ln><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FFC000"/></a:gs><a:gs pos="100000"><a:srgbClr val="FF0000"/></a:gs></a:gsLst><a:lin ang="5400000"/></a:gradFill><a:effectLst><a:outerShdw dist="38100"><a:prstClr val="black"><a:alpha val="40000"/></a:prstClr></a:outerShdw></a:effectLst><a:latin typeface="Impact"/></a:rPr><a:t>Sale</a:t></a:r></a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`),
  }, [["rId1", `${R}/drawing`, "../drawings/drawing1.xml"]]);

  it("reads the text effects: warp, outline, gradient, shadow, weight and face", () => {
    const sh = readWorkbook(wordArt("textArchUp")).sheets[0]!.shapes![0]!;
    expect(sh.wordArt).toMatchObject({ warp: "textArchUp", outline: "#c00000", outlineWidth: 1.3, shadow: "#000000" });
    expect(sh.wordArt?.gradient?.stops.map((s) => s.color)).toEqual(["#ffc000", "#ff0000"]);
    expect(sh).toMatchObject({ textBold: true, textFont: "Impact", textSize: 40 });
  });

  it("draws an arch along a path, and other warps as plain text with the effects", () => {
    const arched = readWorkbook(wordArt("textArchUp")).sheets[0]!.shapes![0]!;
    const svg = shapeSvg(arched, 300, 100);
    expect(svg).toContain("<textPath");
    expect(svg).toContain('stroke="#c00000"');
    expect(svg).not.toMatch(/<rect[^>]*stroke="#000000"/); // no box around WordArt
    const plain = shapeSvg(readWorkbook(wordArt("textNoShape")).sheets[0]!.shapes![0]!, 300, 100);
    expect(plain).not.toContain("<textPath");
    expect(plain).toContain("-webkit-text-stroke:1.3px #c00000");
    expect(plain).toContain("background-clip:text");
    expect(plain).toContain("Impact");
  });

  it("a text edit keeps the warp and the run's effects", () => {
    const wb = readWorkbook(wordArt("textArchUp"));
    const sh = wb.sheets[0]!.shapes![0]!;
    sh.text = "Big sale";
    sh.styleDirty = true;
    sh.dirty = true;
    const xml = strFromU8(unzipSync(writeWorkbook(wb))["xl/drawings/drawing1.xml"]!);
    expect(xml).toContain('<a:prstTxWarp prst="textArchUp">');
    expect(xml).toContain("<a:t>Big sale</a:t>");
    expect(xml).toMatch(/<a:rPr[^>]*sz="4000"[^>]*><a:ln w="12700">/);
    expect(xml).toContain('<a:latin typeface="Impact"/>');
  });
});

describe("vendor ActiveX controls", () => {
  it("are shown as a named placeholder with their stored snapshot", () => {
    const AX = "http://schemas.microsoft.com/office/2006/activeX";
    const ctrl = `<controls><mc:AlternateContent><mc:Choice Requires="x14"><control shapeId="1025" r:id="rId3" name="Calendar1"><controlPr defaultSize="0" autoPict="0" r:id="rId4"><anchor moveWithCells="1">${fromTo(1, 1, 4, 9)}</anchor></controlPr></control></mc:Choice><mc:Fallback><control shapeId="1025" r:id="rId3" name="Calendar1"/></mc:Fallback></mc:AlternateContent></controls>`;
    const src = pkg(`<legacyDrawing r:id="rId2"/>${ctrl}`, {
      "xl/drawings/vmlDrawing1.vml": vml(vmlShape(1025, "rId1", "1, 0, 1, 0, 4, 0, 9, 0")),
      "xl/drawings/_rels/vmlDrawing1.vml.rels": rels([["rId1", `${R}/image`, "../media/image1.png"]]),
      "xl/activeX/activeX1.xml": strToU8(`<ax:ocx xmlns:ax="${AX}" xmlns:r="${R}" ax:classid="{8E27C92B-1264-101C-8A2F-040224009C02}" ax:persistence="persistStorage" r:id="rId1"/>`),
      "xl/activeX/_rels/activeX1.xml.rels": rels([["rId1", "http://schemas.microsoft.com/office/2006/relationships/activeXControlBinary", "activeX1.bin"]]),
      "xl/activeX/activeX1.bin": strToU8("vendor bytes"),
      "xl/media/image1.png": PNG,
    }, [
      ["rId2", `${R}/vmlDrawing`, "../drawings/vmlDrawing1.vml"],
      ["rId3", `${R}/control`, "../activeX/activeX1.xml"],
      ["rId4", `${R}/image`, "../media/image1.png"],
    ]);
    const [ctl] = readWorkbook(src).sheets[0]!.controls ?? [];
    expect(ctl?.name).toBe("Calendar1");
    expect(ctl?.foreign?.clsid).toBe("8E27C92B-1264-101C-8A2F-040224009C02");
    expect(ctl?.foreign?.picture).toMatch(/^data:image\/png/);
    expect(ctl?.anchor).toMatchObject({ fromCol: 2, fromRow: 2 });
    const before = unzipSync(src);
    const after = unzipSync(writeWorkbook(readWorkbook(src)));
    expect(after["xl/activeX/activeX1.bin"]).toEqual(before["xl/activeX/activeX1.bin"]);
  });
});

describe("external data connections", () => {
  it("frames a query table's range with its connection's name", () => {
    const src = pkg(`<tableParts count="1"><tablePart r:id="rId5"/></tableParts>`, {
      "xl/connections.xml": strToU8(`<connections xmlns="${SS}"><connection id="1" name="Sales DB" type="1" refreshedVersion="6" saveData="1"><dbPr connection="DSN=Sales;" command="SELECT 1"/></connection><connection id="2" name="Query - Q" type="5"><dbPr connection="Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=Q" command="SELECT * FROM [Q]"/></connection></connections>`),
      "xl/tables/table1.xml": strToU8(`<table xmlns="${SS}" id="1" name="T" displayName="T" ref="B2:D9" tableType="queryTable"><tableColumns count="3"><tableColumn id="1" uniqueName="1" name="a" queryTableFieldId="1"/><tableColumn id="2" uniqueName="2" name="b" queryTableFieldId="2"/><tableColumn id="3" uniqueName="3" name="c" queryTableFieldId="3"/></tableColumns></table>`),
      "xl/tables/_rels/table1.xml.rels": rels([["rId1", `${R}/queryTable`, "../queryTables/queryTable1.xml"]]),
      "xl/queryTables/queryTable1.xml": strToU8(`<queryTable xmlns="${SS}" name="Sales" connectionId="1"/>`),
    }, [["rId5", `${R}/table`, "../tables/table1.xml"]]);
    expect(readWorkbook(src).sheets[0]!.dataConnections).toEqual([{ name: "Sales DB", kind: "ODBC", range: { r1: 2, c1: 2, r2: 9, c2: 4 } }]);
  });
});
