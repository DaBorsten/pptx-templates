import {
  ChartBubble,
  ChartCategory,
  ChartColumn,
  ChartData,
  ChartDataMapper,
  ChartPoint,
  ChartPointValue,
  ChartSeries,
  ChartSlot,
  ChartValueStyle,
} from '../types/chart-types';
import {
  Modification,
  ModificationTags,
  ModifyCallback,
} from '../types/modify-types';
import { XmlHelper } from '../helper/xml-helper';
import CellIdHelper from '../helper/cell-id-helper';
import { Workbook } from '../types/types';
import ModifyXmlHelper from '../helper/modify-xml-helper';
import ModifyTextHelper from '../helper/modify-text-helper';
import ModifyColorHelper from '../helper/modify-color-helper';
import {
  XmlDocument,
  XmlElement,
  XmlElementCollection,
} from '../types/xml-types';
import { modify } from '../index';
import ModifyChartHelper from '../helper/modify-chart-helper';
import { C_SER_CHILD_ORDER } from '../helper/xml-elements';

/**
 * Stands in for the first category if there is none: the ranges and counts
 * are written as usual, its point is removed with the surplus ones.
 */
const NO_CATEGORY: ChartCategory = { label: '', y: null, values: [] };
const NO_POINT: ChartBubble = { x: null, y: null, size: null };

export class ModifyChart {
  data: ChartData;
  height: number;
  /** Rows a range covers: like in Excel, at least one, which may be blank. */
  rangeHeight: number;
  width: number;
  columns: ChartColumn[];

  sharedStrings: XmlDocument;
  sharedStringCache: Record<string, number> = {};
  lastSharedString: { element: XmlElement; index: number };

  workbook: ModifyXmlHelper;
  workbookTable: ModifyXmlHelper;
  chart: ModifyXmlHelper;

  constructor(
    chart: XmlDocument,
    workbook: Workbook,
    data: ChartData,
    slot: ChartSlot[],
  ) {
    this.data = data;

    // XmlHelper.dump(chart)

    this.chart = new ModifyXmlHelper(chart);
    this.workbook = new ModifyXmlHelper(workbook.sheet);
    this.workbookTable = workbook.table
      ? new ModifyXmlHelper(workbook.table)
      : null;

    this.sharedStrings = workbook.sharedStrings;

    this.columns = this.setColumns(slot);
    this.height = this.data.categories.length;
    this.rangeHeight = Math.max(this.height, 1);
    this.width = this.columns.length;
  }

  modify(): void {
    this.setValues();
    this.setSeries();
    this.setSeriesDataLabels();
    this.setPointStyles();
    this.sliceChartSpace();
    this.modifyWorkbook();

    // XmlHelper.dump(this.chart.root as XmlDocument)
  }

  modifyExtended(): void {
    this.setExtData();
    this.setExtSeries();
    this.sliceExtChartSpace();
    this.modifyWorkbook();
  }

  modifyWorkbook(): void {
    this.prepareWorkbook();
    this.setWorkbook();
    this.sliceWorkbook();

    if (this.workbookTable) {
      this.setWorkbookTable();
      this.sliceWorkbookTable();
    }
  }

  setColumns(slots: ChartSlot[]): ChartColumn[] {
    const columns = [] as ChartColumn[];

    slots.forEach((slot) => {
      const series = slot.series;
      const index = slot.index;
      const targetCol = slot.targetCol;
      const targetYCol = slot.targetYCol || 1;

      const label = slot.label ? slot.label : series.label;

      const mapData =
        slot.mapData !== undefined ? slot.mapData : (point: number) => point;

      const isStrRef = slot.isStrRef !== undefined ? slot.isStrRef : true;

      const worksheetCb = (
        point: number,
        r: number,
        category: ChartCategory,
      ): void => {
        return this.workbook.modify(
          this.rowValues(r, targetCol, mapData(point, category)),
        );
      };

      const slotHandler =
        slot.type !== undefined
          ? (this as unknown as Record<string, unknown>)[slot.type]
          : undefined;
      const chartCb =
        typeof slotHandler === 'function'
          ? (
              point: number | null | ChartPoint | ChartBubble,
              r: number,
              category: ChartCategory,
            ): ModificationTags => {
              return (
                slotHandler as (...args: unknown[]) => ModificationTags
              ).call(
                this,
                r,
                targetCol,
                point,
                category,
                slot.tag,
                mapData,
                targetYCol,
              );
            }
          : null;

      const column = <ChartColumn>{
        series: index,
        label: label,
        worksheet: worksheetCb,
        chart: chartCb,
        isStrRef: isStrRef,
      };

      columns.push(column);
    });

    return columns;
  }

  setValues(): void {
    this.setValuesByCategory((col) => {
      return this.series(col.series, col.modTags);
    });
  }

  setExtData(): void {
    this.setValuesByCategory((col) => {
      return {
        'cx:data': {
          index: col.series,
          modify: ModifyXmlHelper.attribute('id', col.series),
          children: col.modTags,
        },
      };
    });
  }

  setValuesByCategory(cb: (col: ChartColumn) => ModificationTags): void {
    const columns = this.columns.filter((col) => col.chart);
    this.chart.cached(() => {
      this.data.categories.forEach((category, c) => {
        columns.forEach((col) => {
          if (category.values[col.series] === undefined) {
            throw new Error(
              `No value for category "${category.label}" at series "${col.label}".`,
            );
          }

          col.modTags = col.chart(category.values[col.series], c, category);

          this.chart.modify(cb(col));
        });
      });

      if (!this.height) {
        columns.forEach((col) => {
          col.modTags = col.chart(NO_POINT, 0, NO_CATEGORY);
          this.chart.modify(cb(col));
        });
      }
    });
  }

  setPointStyles(): void {
    this.chart.cached(() => this.modifyPointStyles());
  }

  private modifyPointStyles(): void {
    this.data.categories.forEach((category, c) => {
      if (category.styles) {
        category.styles.forEach((style, s) => {
          if (style === null || !Object.values(style).length) return;

          const pointTags = this.chartPoint(c, style);
          if (pointTags) {
            this.chart.modify(this.series(s, pointTags));
          }
          if (style.label) {
            this.chart.modify(
              this.series(s, this.chartPointLabel(c, style.label)),
            );
          }
        });
      }
    });
  }

  setSeries(): void {
    this.columns.forEach((column, colId) => {
      if (column.isStrRef === true) {
        this.assertSeriesName(column.series);
        this.chart.modify(
          this.series(column.series, {
            ...this.seriesId(column.series),
            ...this.seriesLabel(column.label, colId),
            ...this.seriesStyle(this.data.series[column.series]),
          }),
        );
      }
    });
  }

  /** A series without a name has no <c:tx> for the label. */
  private assertSeriesName(index = 0): void {
    const series = this.chart.root.getElementsByTagName('c:ser')[index];
    if (!series || XmlHelper.getFirstDirectChild(series, ['c:tx'])) return;

    const tx = series.ownerDocument.createElement('c:tx');
    tx.appendChild(series.ownerDocument.createElement('c:v'));
    XmlHelper.insertInSchemaOrder(series, tx, C_SER_CHILD_ORDER);
  }

  setExtSeries(): void {
    this.columns.forEach((column, colId) => {
      if (column.isStrRef === true) {
        this.chart.modify(
          this.extSeries(column.series, {
            ...this.extSeriesLabel(column.label, colId),
            'cx:dataId': {
              modify: ModifyXmlHelper.attribute('val', column.series),
            },
          }),
        );
      }
    });
  }

  setSeriesDataLabels = (): void => {
    this.data.series.forEach((series, s) => {
      if (series.style?.label) {
        this.chart.modify(
          this.series(s, this.seriesDataLabel(s, series.style?.label)),
        );

        // Apply style for all label props helper if required
        modify.setDataLabelAttributes({
          applyToSeries: s,
          ...series.style?.label,
        })(null, this.chart.root as XmlDocument);
      }

      const categories = this.height ? this.data.categories : [NO_CATEGORY];
      this.chart.cached(() => {
        categories.forEach((category, c) => {
          this.chart.modify(
            this.series(s, this.seriesDataLabelsRange(c, category.label)),
          );
        });
      });
      this.chart.modify(
        this.series(s, {
          'c15:datalabelsRange': {
            isRequired: false,
            ...this.slice('c:pt', this.height),
          },
        }),
      );
    });
  };

  sliceChartSpace(): void {
    this.chart.modify({
      'c:plotArea': this.slice('c:ser', this.data.series.length),
    });

    this.columns
      .filter((column) => column.modTags)
      .forEach((column) => {
        const sliceMod: ModificationTags = {};

        Object.keys(column.modTags).forEach((tag) => {
          sliceMod[tag] = this.slice('c:pt', this.height);
        });
        this.chart.modify(this.series(column.series, sliceMod));
      });
  }

  sliceExtChartSpace(): void {
    this.chart.modify({
      'cx:plotArea': this.slice('cx:series', this.data.series.length),
    });
    this.chart.modify({
      'cx:chartData': this.slice('cx:data', this.data.series.length),
    });

    this.columns
      .filter((column) => column.modTags)
      .forEach((column) => {
        const sliceMod: ModificationTags = {};

        Object.keys(column.modTags).forEach((tag) => {
          sliceMod[tag] = this.slice('cx:pt', this.height);
        });

        this.chart.modify({
          'cx:data': { index: column.series, children: sliceMod },
        });
      });
  }

  /*
    There might be rows in an excel workbook that appear to be empty, but
    contain either no cells or none with a "v"-tag. These rows are removed
    by prepareWorkbook(). See https://github.com/singerla/pptx-automizer/issues/11
   */
  prepareWorkbook(): void {
    const rows = this.workbook.root.getElementsByTagName('row');
    for (const r in rows) {
      if (!rows[r].getElementsByTagName) continue;

      const values = rows[r].getElementsByTagName('v');
      if (values.length === 0) {
        const toRemove = rows[r];
        toRemove.parentNode.removeChild(toRemove);
      }
    }

    this.normalizeCellPositions();
  }

  /*
    Excel skips the <c>-tag of an empty cell, e.g. a chart worksheet with an
    empty top left cell has no <c r="A1"/> at all. All worksheet modifications
    address a cell by its position inside a <row>, so any gap would shift all
    following cells and finally create duplicate cell addresses.
    Inserting a blank cell for each gap restores "nth cell equals nth column".
    See https://github.com/singerla/pptx-automizer/issues/39
   */
  normalizeCellPositions(): void {
    const rows = this.workbook.root.getElementsByTagName('row');
    for (let r = 0; r < rows.length; r++) {
      this.insertMissingCells(rows[r] as XmlElement);
    }
  }

  insertMissingCells(row: XmlElement): void {
    const cells = Array.from(row.getElementsByTagName('c')) as XmlElement[];

    const rowNumber = this.getRowNumber(row, cells);
    if (rowNumber === null) {
      return;
    }

    let expectedColumn = 0;
    cells.forEach((cell) => {
      const column = CellIdHelper.getColumnIndex(cell.getAttribute('r'));

      if (column === null || column < expectedColumn) {
        // A cell without a parsable address is assumed to be in place.
        expectedColumn++;
        return;
      }

      while (expectedColumn < column) {
        row.insertBefore(this.blankCell(expectedColumn, rowNumber), cell);
        expectedColumn++;
      }

      expectedColumn = column + 1;
    });
  }

  getRowNumber(row: XmlElement, cells: XmlElement[]): number | null {
    const rowNumber = Number(row.getAttribute('r'));
    if (rowNumber) {
      return rowNumber;
    }

    // A <row> without "r"-attribute can still be identified by its cells.
    for (const cell of cells) {
      const cellRow = CellIdHelper.getRowNumber(cell.getAttribute('r'));
      if (cellRow) {
        return cellRow;
      }
    }

    return null;
  }

  blankCell(c: number, rowNumber: number): XmlElement {
    const doc =
      this.workbook.root.ownerDocument || (this.workbook.root as XmlDocument);

    const label = this.blankCellLabel(c, rowNumber);

    const value = doc.createElement('v');
    value.appendChild(doc.createTextNode(String(this.getSharedString(label))));

    const cell = doc.createElement('c');
    cell.setAttribute('r', CellIdHelper.getCellAddressString(c, rowNumber - 1));
    cell.setAttribute('t', 's');
    cell.appendChild(value);

    return cell as XmlElement;
  }

  /*
    A blank cell holds a single space, just like PowerPoint does for the empty
    top left cell of a default chart worksheet. If the worksheet contains a
    table, a header cell needs to match the name of its tableColumn, otherwise
    Excel is going to repair the workbook.
   */
  blankCellLabel(c: number, rowNumber: number): string {
    if (rowNumber !== 1 || !this.workbookTable) {
      return ' ';
    }

    const column =
      this.workbookTable.root.getElementsByTagName('tableColumn')[c];

    return column ? column.getAttribute('name') : ' ';
  }

  /*
    Re-uses an existing shared string to not grow the worksheet on each
    inserted cell.
   */
  getSharedString(label: string): number {
    if (this.sharedStringCache[label] === undefined) {
      const strings = this.sharedStrings.getElementsByTagName('si');
      for (let i = 0; i < strings.length; i++) {
        if (strings[i].textContent === label) {
          this.sharedStringCache[label] = i;
          return i;
        }
      }

      this.sharedStringCache[label] = this.appendSharedString(label);
    }

    return this.sharedStringCache[label];
  }

  setWorkbook(): void {
    const headers = this.getHeaders();
    this.workbook.modify(this.spanString());
    this.workbook.cached(() => {
      this.workbook.modify(this.rowAttributes(0, 1));

      this.data.categories.forEach((category, c) => {
        const r = c + 1;
        this.workbook.modify(this.rowLabels(r, category.label));
        this.workbook.modify(this.rowAttributes(r, r + 1));

        this.columns.forEach((addCol) =>
          addCol.worksheet(category.values[addCol.series], r, category),
        );
      });

      headers.forEach((label, s) => {
        this.workbook.modify(this.colLabel(s + 1, label));
      });
    });
  }

  /**
   * The header cells. The columns of a worksheet table need unique names
   * that are not empty (case is ignored), otherwise Excel repairs the
   * workbook: a second "Total" becomes "Total2", as in Excel.
   */
  getHeaders(): string[] {
    const labels = this.columns.map((column) => column.label);
    if (!this.workbookTable) {
      return labels;
    }

    const firstColumn = this.workbookTable.root
      .getElementsByTagName('tableColumn')
      .item(0);
    const used = new Set([
      (firstColumn?.getAttribute('name') || '').toLowerCase(),
    ]);
    return labels.map((label) => {
      const name = XmlHelper.sanitizeText(label) || ' ';
      let unique = name;
      for (let n = 2; used.has(unique.toLowerCase()); n++) {
        unique = name + n;
      }
      used.add(unique.toLowerCase());
      return unique;
    });
  }

  sliceWorkbook(): void {
    this.workbook.modify({
      sheetData: this.slice('row', this.height + 1),
    });

    XmlHelper.modifyCollection(
      this.workbook.root.getElementsByTagName('row'),
      (row) => {
        XmlHelper.sliceCollection(
          row.getElementsByTagName('c'),
          this.width + 1,
        );
      },
    );
  }

  series = (index: number, children: ModificationTags): ModificationTags => {
    return {
      'c:ser': {
        index: index,
        children: children,
      },
    };
  };

  chartPoint = (idx: number, style: ChartValueStyle): ModificationTags => {
    // Build the child tags first: only a style that yields at least one
    // applicable modification may create a c:dPt. A pseudo-style (truthy keys
    // without applicable content, e.g. a color without `type`) must not reach
    // the XML layer — a point without explicit style inherits the series
    // formatting, and fabricating one used to erase line charts.
    const children = {
      ...this.chartPointSpPr(style),
      ...this.chartPointMarker(style?.marker),
    };
    if (!Object.keys(children).length) return;
    return {
      'c:dPt': {
        // c:dPt is sparse: one element per explicitly styled point, addressed
        // by its <c:idx> payload — never by sibling position.
        matchIdx: idx,
        children,
      },
    };
  };

  /**
   * Fill and border share the point's single <c:spPr>; the border's <a:ln>
   * is nested so that its creation lands inside the spPr, not on the c:dPt.
   */
  chartPointSpPr = (style: ChartValueStyle): ModificationTags => {
    const modify = <ModifyCallback[]>[];
    if (style?.color?.type) {
      modify.push(ModifyColorHelper.solidFill(style.color));
    }
    const border = this.chartPointBorder(style?.border);
    if (!modify.length && !border) return;

    return {
      'c:spPr': {
        modify,
        children: border,
      },
    };
  };

  chartPointMarker = (
    markerStyle: ChartValueStyle['marker'],
  ): ModificationTags => {
    // solidFill is a no-op without a typed color, so a marker style carrying
    // none has nothing to modify. Per-point marker *creation* is unsupported:
    // isRequired:false styles a c:marker where the template has one.
    if (!markerStyle?.color?.type) return;

    return {
      'c:marker': {
        isRequired: false,
        children: {
          'c:spPr': {
            modify: ModifyColorHelper.solidFill(markerStyle.color),
          },
        },
      },
    };
  };

  chartPointBorder = (style: ChartValueStyle['border']): ModificationTags => {
    if (!style) return;
    const modify = <ModifyCallback[]>[];

    if (style.color?.type) {
      modify.push(ModifyColorHelper.solidFill(style.color));
      modify.push(ModifyColorHelper.removeNoFill());
    }
    if (style.weight) {
      modify.push(ModifyXmlHelper.attribute('w', style.weight));
    }
    if (!modify.length) return;

    return {
      'a:ln': {
        modify: modify,
      },
    };
  };

  chartPointLabel = (
    idx: number,
    labelStyle: ChartValueStyle['label'],
  ): ModificationTags => {
    if (!labelStyle) return;

    const suffixModify = labelStyle.suffix
      ? [
          (element: XmlElement): void => {
            ModifyChartHelper.setPointLabelSuffix(element, idx, labelStyle);
          },
        ]
      : [];

    return {
      'c:dLbls': {
        children: {
          'c:dLbl': {
            // Like c:dPt, c:dLbl is a sparse per-point override addressed by
            // its <c:idx> payload. A missing label is cloned from the clean
            // state of the first existing one.
            matchIdx: idx,
            fromIndex: 0,
            modify: suffixModify,
            children: {
              // Template content is styled where present, never fabricated.
              'a:pPr': {
                isRequired: false,
                children: {
                  'a:defRPr': {
                    isRequired: false,
                    modify: [
                      ModifyColorHelper.solidFill(labelStyle?.color),
                      ModifyTextHelper.style(labelStyle),
                    ],
                  },
                },
              },
              'a:fld': {
                isRequired: false,
                children: {
                  'a:rPr': {
                    isRequired: false,
                    modify: [
                      ModifyColorHelper.solidFill(labelStyle?.color),
                      ModifyTextHelper.style(labelStyle),
                    ],
                  },
                  'a:defRPr': {
                    isRequired: false,
                    modify: [
                      ModifyColorHelper.solidFill(labelStyle?.color),
                      ModifyTextHelper.style(labelStyle),
                    ],
                  },
                },
              },
            },
          },
        },
      },
    };
  };

  seriesId = (series: number): ModificationTags => {
    return {
      'c:idx': {
        modify: ModifyXmlHelper.attribute('val', series),
      },
      'c:order': {
        modify: ModifyXmlHelper.attribute('val', series + 1),
      },
    };
  };

  seriesLabel = (label: string, series: number): ModificationTags => {
    return {
      'c:tx': {
        children: {
          'c:f': {
            isRequired: false,
            modify: ModifyXmlHelper.range(series + 1),
          },
          'c:v': {
            modify: ModifyTextHelper.content(label),
          },
        },
      },
    };
  };

  extSeriesLabel = (label: string, series: number): ModificationTags => {
    return {
      'cx:f': {
        modify: ModifyXmlHelper.range(series + 1),
      },
      'cx:v': {
        modify: ModifyTextHelper.content(label),
      },
    };
  };

  seriesStyle = (series: ChartSeries): ModificationTags => {
    if (!series?.style) return;

    return {
      'c:spPr': {
        modify: ModifyColorHelper.solidFill(series.style.color),
      },
      'c:marker': {
        isRequired: false,
        children: {
          'c:spPr': {
            isRequired: false,
            modify: ModifyColorHelper.solidFill(series.style.marker?.color),
          },
        },
      },
    };
  };

  seriesDataLabelsRange = (
    r: number,
    value: string | number,
  ): ModificationTags => {
    return {
      'c15:datalabelsRange': {
        isRequired: false,
        children: {
          'c:pt': {
            index: r,
            modify: ModifyXmlHelper.value(value, r),
          },
          'c15:f': {
            modify: ModifyXmlHelper.range(0, this.rangeHeight),
          },
          'c:ptCount': {
            modify: ModifyXmlHelper.attribute('val', this.rangeHeight),
          },
        },
      },
    };
  };

  seriesDataLabel = (
    s: number,
    style: ChartValueStyle['label'],
  ): ModificationTags => {
    return {
      'c:dLbls': {
        isRequired: false,
        children: {
          'a:pPr': {
            children: {
              'a:defRPr': {
                modify: ModifyTextHelper.style(style),
              },
            },
          },
        },
      },
    };
  };

  defaultSeries(
    r: number,
    targetCol: number,
    point: number,
    category: ChartCategory,
  ): ModificationTags {
    return {
      'c:val': this.point(r, targetCol, point),
      'c:cat': this.point(r, 0, category.label),
    };
  }

  xySeries(
    r: number,
    targetCol: number,
    point: number,
    category: ChartCategory,
    tag: string,
    mapData: ChartDataMapper,
    targetYCol: number,
  ): ModificationTags {
    return {
      'c:xVal': this.point(r, targetCol, point),
      'c:yVal': this.point(r, targetYCol, category.y),
    };
  }

  customSeries(
    r: number,
    targetCol: number,
    point: number | ChartPoint | ChartBubble,
    category: ChartCategory,
    tag: string,
    mapData: ChartDataMapper,
  ): ModificationTags {
    return {
      [tag]: this.point(r, targetCol, mapData(point, category)),
    };
  }

  extendedSeries(
    r: number,
    targetCol: number,
    point: number,
    category: ChartCategory,
  ): ModificationTags {
    return {
      'cx:strDim': this.extPoint(r, 0, category.label),
      'cx:numDim': this.extPoint(r, targetCol, point),
    };
  }

  extPoint = (r: number, c: number, value: string | number): Modification => {
    return {
      children: {
        'cx:pt': {
          index: r,
          modify: [
            ModifyXmlHelper.attribute('idx', r),
            ModifyXmlHelper.textContent(value),
          ],
        },
        'cx:f': {
          modify: ModifyXmlHelper.range(c, this.rangeHeight),
        },
        'cx:lvl': {
          modify: ModifyXmlHelper.attribute('ptCount', this.rangeHeight),
        },
      },
    };
  };

  extSeries = (index: number, children: ModificationTags): ModificationTags => {
    return {
      'cx:series': {
        index: index,
        children: children,
      },
    };
  };

  point = (
    r: number,
    c: number,
    value: string | ChartPointValue,
  ): Modification => {
    return {
      children: {
        'c:pt': {
          index: r,
          modify: ModifyXmlHelper.value(
            ModifyChartHelper.parseCellValue(value),
            r,
          ),
        },
        'c:f': {
          modify: ModifyXmlHelper.range(c, this.rangeHeight),
        },
        'c:ptCount': {
          modify: ModifyXmlHelper.attribute('val', this.rangeHeight),
        },
      },
    };
  };

  colLabel(c: number, label: string): ModificationTags {
    return {
      row: {
        modify: ModifyXmlHelper.attribute('spans', `1:${this.width}`),
        children: {
          c: {
            index: c,
            modify: [
              ModifyXmlHelper.attribute(
                'r',
                CellIdHelper.getCellAddressString(c, 0),
              ),
              // A label always refers to a shared string.
              ModifyXmlHelper.attribute('t', 's'),
              this.sharedString(label),
            ],
          },
        },
      },
    };
  }

  rowAttributes(r: number, rowId: number): ModificationTags {
    return {
      row: {
        index: r,
        fromPrevious: true,
        modify: [
          ModifyXmlHelper.attribute('spans', `1:${this.width}`),
          ModifyXmlHelper.attribute('r', String(rowId)),
        ],
      },
    };
  }

  rowLabels(r: number, label: string): ModificationTags {
    return {
      row: {
        index: r,
        fromPrevious: true,
        children: {
          c: {
            modify: [
              ModifyXmlHelper.attribute(
                'r',
                CellIdHelper.getCellAddressString(0, r),
              ),
              // A label always refers to a shared string.
              ModifyXmlHelper.attribute('t', 's'),
              this.sharedString(label),
            ],
          },
        },
      },
    };
  }

  rowValues(r: number, c: number, value: ChartPointValue): ModificationTags {
    return {
      row: {
        index: r,
        fromPrevious: true,
        children: {
          c: {
            index: c,
            fromPrevious: true,
            modify: [
              ModifyXmlHelper.attribute(
                'r',
                CellIdHelper.getCellAddressString(c, r),
              ),
              // A chart value is numeric, it must not point to a shared string,
              // e.g. if the cell was blank in the source worksheet.
              ModifyXmlHelper.removeAttribute('t'),
              this.cellValue(ModifyChartHelper.parseCellValue(value)),
            ],
          },
        },
      },
    };
  }

  slice(tag: string, length: number): Modification {
    return {
      children: {
        [tag]: {
          collection: (collection: XmlElementCollection) => {
            XmlHelper.sliceCollection(collection, length);
          },
        },
      },
    };
  }

  spanString(): ModificationTags {
    return {
      dimension: {
        modify: ModifyXmlHelper.attribute(
          'ref',
          CellIdHelper.getSpanString(0, 1, this.width, this.rangeHeight),
        ),
      },
    };
  }

  /** Replace the cell's content: a formula would overwrite the new value. */
  cellValue =
    (value: number | string): ModifyCallback =>
    (cell) => {
      Array.from(cell.childNodes).forEach((child) => {
        if (child.nodeName === 'f' || child.nodeName === 'is') {
          cell.removeChild(child);
        }
      });
      const v =
        XmlHelper.getFirstDirectChild(cell, ['v']) ||
        (cell.insertBefore(
          cell.ownerDocument.createElement('v'),
          cell.firstChild,
        ) as XmlElement);
      ModifyTextHelper.content(value)(v);
    };

  sharedString(label: string): ModifyCallback {
    return this.cellValue(this.appendSharedString(label));
  }

  /**
   * `XmlHelper.appendSharedString` counts all strings on each call; further
   * strings are appended as copies of the first one instead.
   */
  appendSharedString(label: string): number {
    if (!this.lastSharedString) {
      const index = XmlHelper.appendSharedString(this.sharedStrings, label);
      const strings = this.sharedStrings.getElementsByTagName('si');
      this.lastSharedString = { element: strings.item(index), index };
      return index;
    }

    const { element, index } = this.lastSharedString;
    const next = element.cloneNode(true) as XmlElement;
    next.getElementsByTagName('t')[0].firstChild.textContent =
      XmlHelper.sanitizeText(label);
    element.parentNode.appendChild(next);
    this.lastSharedString = { element: next, index: index + 1 };
    return index + 1;
  }

  setWorkbookTable(): void {
    this.workbookTable.modify({
      table: {
        modify: ModifyXmlHelper.attribute(
          'ref',
          CellIdHelper.getSpanString(0, 1, this.width, this.rangeHeight),
        ),
      },
      tableColumns: {
        modify: ModifyXmlHelper.attribute('count', this.width + 1),
      },
    });

    this.setWorkbookTableFirstColumn();
    this.getHeaders().forEach((label, s) => {
      this.setWorkbookTableColumn(s + 1, label);
    });
  }

  setWorkbookTableFirstColumn(): void {
    this.workbookTable.modify({
      tableColumn: {
        index: 0,
        modify: ModifyXmlHelper.attribute('id', 1),
      },
    });
  }

  setWorkbookTableColumn(c: number, label: string): void {
    this.workbookTable.modify({
      tableColumn: {
        index: c,
        fromPrevious: true,
        modify: [
          ModifyXmlHelper.attribute('id', c + 1),
          ModifyXmlHelper.attribute('name', label),
        ],
      },
    });
  }

  sliceWorkbookTable(): void {
    this.workbookTable.modify({
      table: this.slice('tableColumn', this.width + 1),
    });
  }
}
