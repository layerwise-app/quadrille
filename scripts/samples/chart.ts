import { cellName, parseCell } from '~/xlsx/refs';
import { OfficePackage } from '~/xlsx/package';
import type { Sheet } from '~/xlsx/types';
import { encodeText, xml, XML_HEAD } from '~/xlsx/xml';
import { Zip } from '~/xlsx/zip';

type ChartSeries = { name: string; values: string; color: string };

/**
 * Adds a column chart to a finished file. The editor keeps charts and doesn't
 * make them, so this exists only for the sample.
 */
export function addChart(
  file: Uint8Array,
  sheet: Sheet,
  chart: {
    title: string;
    labels: string;
    series: ChartSeries[];
    from: [column: number, row: number];
    to: [column: number, row: number];
  }
): Uint8Array {
  const pack = new OfficePackage(Zip.open(file));
  const book = pack.doc('xl/workbook.xml').root;
  const entry = book
    .child('sheets')!
    .elements('sheet')
    .find((s) => s.get('name') === sheet.name)!;
  const part = pack.rel('xl/workbook.xml', entry.getLocal('id'))!.target;

  const cells = (range: string) => {
    const [a, b] = range.split(':').map((ref) => parseCell(ref));
    const list = [];
    for (let r = a![0]; r <= b![0]; r++) list.push(sheet.cellData[r]?.[a![1]]);
    return list;
  };
  const full = (range: string) =>
    `'${sheet.name}'!${range
      .split(':')
      .map((ref) => {
        const [row, column] = parseCell(ref);
        return cellName(row, column).replace(/([A-Z]+)(\d+)/, '$$$1$$$2');
      })
      .join(':')}`;
  const points = (range: string) => {
    const list = cells(range);
    return `<c:ptCount val="${list.length}"/>${list
      .map((cell, i) =>
        cell?.v === undefined || cell.v === null || cell.v === ''
          ? ''
          : `<c:pt idx="${i}"><c:v>${encodeText(String(cell.v))}</c:v></c:pt>`
      )
      .join('')}`;
  };
  const text = (range: string) =>
    `<c:strRef><c:f>${encodeText(full(range))}</c:f><c:strCache>${points(range)}</c:strCache></c:strRef>`;
  const font = (size: number, bold = 0) =>
    `<a:defRPr sz="${size}" b="${bold}"><a:solidFill><a:srgbClr val="1B2446"/></a:solidFill></a:defRPr>`;
  const axisText = `<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr>${font(900)}</a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>`;

  const chartPart = pack.freeName('xl/charts', 'chart', 'xml');
  pack.zip.write(
    chartPart,
    `${XML_HEAD}<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:roundedCorners val="0"/><c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr>${font(1200, 1)}</a:pPr><a:r><a:rPr lang="en-US" sz="1200" b="1"><a:solidFill><a:srgbClr val="1B2446"/></a:solidFill></a:rPr><a:t>${encodeText(chart.title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>${chart.series
      .map(
        (s, i) =>
          `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx>${text(`${s.name}:${s.name}`).replace(/:\$[A-Z]+\$\d+<\/c:f>/, '</c:f>')}</c:tx><c:spPr><a:solidFill><a:srgbClr val="${s.color}"/></a:solidFill></c:spPr><c:invertIfNegative val="0"/><c:cat><c:numRef><c:f>${encodeText(full(chart.labels))}</c:f><c:numCache><c:formatCode>mmm yyyy</c:formatCode>${points(chart.labels)}</c:numCache></c:numRef></c:cat><c:val><c:numRef><c:f>${encodeText(full(s.values))}</c:f><c:numCache><c:formatCode>#,##0</c:formatCode>${points(s.values)}</c:numCache></c:numRef></c:val></c:ser>`
      )
      .join('')}<c:gapWidth val="60"/><c:axId val="271800001"/><c:axId val="271800002"/></c:barChart><c:catAx><c:axId val="271800001"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:numFmt formatCode="mmm" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="low"/>${axisText}<c:crossAx val="271800002"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx><c:valAx><c:axId val="271800002"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines><c:spPr><a:ln w="6350"><a:solidFill><a:srgbClr val="D3D8EF"/></a:solidFill></a:ln></c:spPr></c:majorGridlines><c:numFmt formatCode="#,##0" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>${axisText}<c:crossAx val="271800001"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx></c:plotArea><c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend><c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>`
  );
  pack.setContentType(
    chartPart,
    'application/vnd.openxmlformats-officedocument.drawingml.chart+xml'
  );

  const drawing = pack.freeName('xl/drawings', 'drawing', 'xml');
  const point = (tag: string, [column, row]: [number, number]) =>
    `<xdr:${tag}><xdr:col>${column}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
  const rel = pack.addRel(drawing, 'chart', chartPart);
  pack.zip.write(
    drawing,
    `${XML_HEAD}<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:twoCellAnchor>${point('from', chart.from)}${point('to', chart.to)}<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="${encodeText(chart.title)}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="${rel}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`
  );
  pack.setContentType(
    drawing,
    'application/vnd.openxmlformats-officedocument.drawing+xml'
  );
  const id = pack.addRel(part, 'drawing', drawing);
  const root = pack.doc(part).root;
  // The schema wants the drawing before the comments and after the rest.
  const before = root
    .elements()
    .filter((e) => !/^(legacyDrawing|tableParts|extLst)$/.test(e.local))
    .at(-1);
  const node = xml(
    `<drawing xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="${id}"/>`
  );
  root.insertAfter(node, before!);
  return pack.save();
}
