import { createHash } from 'crypto';
import fs from 'fs';
import path from 'path';
import JSZip from 'jszip';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import Automizer, {
  CallbackError,
  ChartData,
  ModifyCleanupHelper,
  ModifyPresentationHelper,
  XmlElement,
  XmlRelationshipHelper,
  XmlSlideHelper,
  modify,
  renderDeck,
} from '../src/index';
import PptxGenJS from '../src/vendor/pptxgenjs';
import { shapeProperties } from '../src/helper/xml-find';
import { XmlHelper } from '../src/helper/xml-helper';
import { checkPptxInvariants } from './helpers/pptx-invariants';

const templateDir = `${__dirname}/pptx-templates`;
const outputDir = `${__dirname}/pptx-output`;
const PRES = 'ppt/presentation.xml';
const REL =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

type Params = ConstructorParameters<typeof Automizer>[0];
type Slide = Parameters<Parameters<Automizer['addSlide']>[2]>[0];
type Edits = Record<string, string | Buffer | null | ((xml: string) => string)>;

const make = (params: Params = {}) =>
  new Automizer({ templateDir, outputDir, verbosity: 0, ...params });

/** A template with parts changed (a function), added or removed (null). */
const edited = async (template: string | Buffer, edits: Edits) => {
  const zip = await JSZip.loadAsync(
    typeof template === 'string'
      ? fs.readFileSync(`${templateDir}/${template}`)
      : template,
  );
  for (const [part, edit] of Object.entries(edits)) {
    if (edit === null) zip.remove(part);
    else if (typeof edit !== 'function') zip.file(part, edit);
    else {
      const before = await zip.file(part).async('string');
      const after = edit(before);
      if (after === before) throw new Error(`nothing changed in ${part}`);
      zip.file(part, after);
    }
  }
  return zip.generateAsync({ type: 'nodebuffer' });
};

/** What a user gets, with the package invariants checked. */
const open = async (pres: Automizer | Buffer): Promise<JSZip> => {
  const data = Buffer.isBuffer(pres)
    ? pres
    : await (await pres.getJSZip()).generateAsync({ type: 'nodebuffer' });
  expect((await checkPptxInvariants(data)).errors).toEqual([]);
  return JSZip.loadAsync(data);
};

const text = (zip: JSZip, part: string) => zip.file(part).async('string');
const parse = (xml: string) =>
  new DOMParser().parseFromString(xml, 'text/xml')
    .documentElement as XmlElement;
const relations = async (zip: JSZip, part: string) => {
  const { dir, base } = path.posix.parse(part);
  const file = zip.file(`${dir}/_rels/${base}.rels`);
  if (!file) return [];
  return Array.from(
    parse(await file.async('string')).getElementsByTagName('Relationship'),
  ).map((rel) => ({
    id: rel.getAttribute('Id'),
    type: rel.getAttribute('Type').split('/').pop(),
    target: rel.getAttribute('Target'),
    part: path.posix.join(dir, rel.getAttribute('Target')),
  }));
};
/** Slide parts in the order of the deck. */
const slidesOf = async (zip: JSZip) => {
  const rels = await relations(zip, PRES);
  return [
    ...(await text(zip, PRES)).matchAll(/<p:sldId\b[^>]*r:id="([^"]+)"/g),
  ].map(([, id]) => rels.find((rel) => rel.id === id).part);
};
const shapesOf = (xml: string) =>
  [...xml.matchAll(/<p:cNvPr\b[^>]*>/g)]
    .slice(1)
    .map(([tag]) => /\bid="(\d+)"/.exec(tag)[1]);
const describeAs = (value: string) => (element: XmlElement) => {
  element.getElementsByTagName('p:cNvPr')[0].setAttribute('descr', value);
};
const hash = (data: Buffer) => createHash('sha1').update(data).digest('hex');
const addRel =
  (id: string, type: string, target: string, external = false) =>
  (xml: string) =>
    xml.replace(
      '</Relationships>',
      `<Relationship Id="${id}" Type="${REL}/${type}" Target="${target}"${
        external ? ' TargetMode="External"' : ''
      }/></Relationships>`,
    );

describe('links of a template', () => {
  test('addElement() runs the callbacks of a shape with one link', async () => {
    const calls: string[] = [];
    const zip = await open(
      make()
        .loadRoot('EmptyTemplate.pptx')
        .load('SlideWithLink.pptx', 'link')
        .load('EmptySlide.pptx', 'empty')
        .addSlide('empty', 1)
        .addSlide('empty', 1, (slide) =>
          slide.addElement('link', 1, 'LinkToSlide', [
            describeAs('changed'),
            () => void calls.push('run'),
          ]),
        ),
    );
    expect(calls).toEqual(['run']);
    expect(await text(zip, 'ppt/slides/slide2.xml')).toContain(
      'descr="changed"',
    );
  });

  test('addElement() copies a link of the template unchecked', async () => {
    const template = await edited('SlideWithLink.pptx', {
      'ppt/slides/_rels/slide1.xml.rels': (xml) =>
        xml.replace(
          /(<Relationship [^>]*)Type="[^"]*\/slide" Target="slide2.xml"/,
          `$1Type="${REL}/hyperlink" Target="report.docx" TargetMode="External"`,
        ),
    });
    const zip = await open(
      make()
        .loadRoot('EmptyTemplate.pptx')
        .load(template, 'link')
        .load('EmptySlide.pptx', 'empty')
        .addSlide('empty', 1, (slide) =>
          slide.addElement('link', 1, 'LinkToSlide'),
        ),
    );
    expect(
      (await relations(zip, 'ppt/slides/slide1.xml')).map((rel) => rel.target),
    ).toContain('report.docx');
  });

  const withLink = (link: string, rels?: (xml: string) => string) =>
    edited('SlideWithShapes.pptx', {
      'ppt/slides/slide2.xml': (xml) =>
        xml.replace(/<p:cNvPr id="4" name="Cloud">/, (tag) => tag + link),
      ...(rels ? { 'ppt/slides/_rels/slide2.xml.rels': rels } : {}),
    });

  test('an action button without a target can be added, modified, removed', async () => {
    const template = await withLink(
      '<a:hlinkClick r:id="" action="ppaction://hlinkshowjump?jump=nextslide"/>',
    );
    const run = async (callback: (slide: Slide) => void, number: number) =>
      text(
        await open(
          make()
            .loadRoot('EmptyTemplate.pptx')
            .load(template, 'button')
            .load('EmptySlide.pptx', 'empty')
            .addSlide(number === 2 ? 'button' : 'empty', number, callback),
        ),
        'ppt/slides/slide1.xml',
      );
    const added = await run(
      (slide) => slide.addElement('button', 2, 'Cloud', describeAs('added')),
      1,
    );
    expect(added).toContain('descr="added"');
    expect(added).toContain('jump=nextslide');
    expect(
      await run((slide) => slide.modifyElement('Cloud', describeAs('new')), 2),
    ).toContain('descr="new"');
    expect(await run((slide) => slide.removeElement('Cloud'), 2)).not.toContain(
      'name="Cloud"',
    );
  });

  test('addElement() copies the relationship of a mouse-over link', async () => {
    const template = await withLink(
      '<a:hlinkHover r:id="rId99"/>',
      addRel('rId99', 'hyperlink', 'https://example.com/', true),
    );
    const file = 'audit-assembly-hover.test.pptx';
    const pres = make()
      .loadRoot('EmptyTemplate.pptx')
      .load(template, 'hover')
      .load('EmptySlide.pptx', 'empty')
      .addSlide('empty', 1, (slide) => slide.addElement('hover', 2, 'Cloud'));
    await pres.write(file);
    const zip = await open(fs.readFileSync(`${outputDir}/${file}`));
    const [, id] = /<a:hlinkHover r:id="([^"]+)"/.exec(
      await text(zip, 'ppt/slides/slide1.xml'),
    );
    expect(
      (await relations(zip, 'ppt/slides/slide1.xml')).find((r) => r.id === id)
        .target,
    ).toBe('https://example.com/');
  });

  const jump = async (zip: JSZip, slide: string) =>
    (await relations(zip, slide)).find((rel) => rel.type === 'slide')?.part;

  test('a slide link follows its slide to the new number', async () => {
    const add = (root: string, order: number[]) => {
      const pres = make().loadRoot(root).load('SlideWithLink.pptx', 'link');
      order.forEach((number) => pres.addSlide('link', number));
      return open(pres);
    };
    expect(
      await jump(
        await add('RootTemplate.pptx', [1, 2]),
        'ppt/slides/slide2.xml',
      ),
    ).toBe('ppt/slides/slide3.xml');
    expect(
      await jump(
        await add('EmptyTemplate.pptx', [2, 1]),
        'ppt/slides/slide2.xml',
      ),
    ).toBe('ppt/slides/slide1.xml');
  });

  test.each(['SLIDE2.XML', 'slide%32.xml', '../SLIDES/%73lide2.xml'])(
    'a link to %s follows the first copy of slide 2',
    async (target) => {
      const template = await edited('SlideWithLink.pptx', {
        'ppt/slides/_rels/slide1.xml.rels': (xml) =>
          xml.replace('slide2.xml', target),
      });
      const zip = await open(
        make()
          .loadRoot('EmptyTemplate.pptx')
          .load(template, 'link')
          .addSlide('link', 2)
          .addSlide('link', 1)
          .addSlide('link', 2),
      );
      expect(await jump(zip, 'ppt/slides/slide2.xml')).toBe(
        'ppt/slides/slide1.xml',
      );
      expect(await text(zip, 'ppt/slides/slide2.xml')).toContain('hlinksldjump');
    },
  );

  test('a link to a slide that is not in the output is removed', async () => {
    const add = (callback?: (slide: Slide) => void) =>
      open(
        make()
          .loadRoot('EmptyTemplate.pptx')
          .load('SlideWithLink.pptx', 'link')
          .load('EmptySlide.pptx', 'empty')
          .addSlide(callback ? 'empty' : 'link', 1, callback),
      );
    for (const zip of [
      await add(),
      await add((slide) => slide.addElement('link', 1, 'LinkToSlide')),
    ]) {
      const xml = await text(zip, 'ppt/slides/slide1.xml');
      expect(xml).toContain('name="LinkToSlide"');
      expect(xml).not.toContain('hlinksldjump');
      expect(await jump(zip, 'ppt/slides/slide1.xml')).toBeUndefined();
    }
  });

  test('a second run with the same link keeps the link of its template', async () => {
    const template = (from: number, name: string) =>
      edited('SlideTitles.pptx', {
        [`ppt/slides/_rels/slide${from}.xml.rels`]: addRel(
          'rId90',
          'slide',
          'slide3.xml',
        ),
        [`ppt/slides/slide${from}.xml`]: (xml) =>
          xml.replace(
            '</p:spTree>',
            `<p:sp><p:nvSpPr><p:cNvPr id="90" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p>${'<a:r><a:rPr lang="en-US"><a:hlinkClick r:id="rId90" action="ppaction://hlinksldjump"/></a:rPr><a:t>jump</a:t></a:r>'.repeat(2)}</a:p></p:txBody></p:sp></p:spTree>`,
          ),
      });
    const zip = await open(
      make()
        .loadRoot('EmptyTemplate.pptx')
        .load(await template(1, 'LinkA'), 'a')
        .load(await template(1, 'LinkB'), 'b')
        .addSlide('a', 1, (slide) => slide.addElement('b', 1, 'LinkB'))
        .addSlide('a', 3)
        .addSlide('b', 3),
    );
    const slide = 'ppt/slides/slide1.xml';
    const [, shape] = (await text(zip, slide)).split('name="LinkB"');
    const rels = await relations(zip, slide);
    expect(
      [...shape.matchAll(/hlinkClick [^>]*r:id="([^"]+)"/g)].map(
        ([, id]) => rels.find((rel) => rel.id === id).part,
      ),
    ).toEqual(['ppt/slides/slide3.xml', 'ppt/slides/slide3.xml']);
  });

  test('SmartArt with a slide link: the link follows, removing it keeps the slides', async () => {
    const rel = `<Relationship Id="rId91" Type="${REL}/slide" Target="../slides/slide1.xml"/>`;
    const link = (xml: string) =>
      xml.replace(
        /<a:rPr\b([^>]*?)\/>/,
        `<a:rPr$1><a:hlinkClick xmlns:r="${REL}" r:id="rId91" action="ppaction://hlinksldjump"/></a:rPr>`,
      );
    const template = await edited('SmartArt.pptx', {
      'ppt/diagrams/data1.xml': link,
      'ppt/diagrams/_rels/data1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel}</Relationships>`,
    });
    const [, name] =
      /<p:graphicFrame>[\s\S]*?<p:cNvPr [^>]*name="([^"]+)"/.exec(
        await text(await JSZip.loadAsync(template), 'ppt/slides/slide1.xml'),
      );
    const run = (callback?: (slide: Slide) => void) =>
      open(
        make()
          .loadRoot('RootTemplate.pptx')
          .load(template, 'smart')
          .addSlide('smart', 1, callback)
          .addSlide('smart', 1),
      );
    const all = await run();
    const data = Object.keys(all.files).filter((n) =>
      /^ppt\/diagrams\/data\d+\.xml$/.test(n),
    );
    expect(data).toHaveLength(2);
    for (const part of data) {
      const target = (await relations(all, part)).find((r) => r.id === 'rId91');
      expect(target.part).toBe('ppt/slides/slide2.xml');
    }

    const diagrams = (zip: JSZip) =>
      Object.keys(zip.files).filter((n) => /diagrams\/[^_/]+\.xml$/.test(n));
    const others = (zip: JSZip) =>
      Object.keys(zip.files).filter((n) => !n.startsWith('ppt/diagrams/'));
    const removed = await run((slide) => slide.removeElement(name));
    expect(others(removed)).toEqual(others(all));
    expect(diagrams(removed)).toHaveLength(diagrams(all).length / 2);
    const modified = await run((slide) =>
      slide.modifyElement(name, describeAs('x')),
    );
    expect(others(modified)).toEqual(others(all));
    expect(diagrams(modified)).toHaveLength(diagrams(all).length);
  });

  test('a slide link set by a callback names the output slide', async () => {
    const zip = await open(
      make()
        .loadRoot('RootTemplate.pptx')
        .load('SlideWithLink.pptx', 'link')
        .addSlide('link', 1, (slide) =>
          slide.modifyElement(
            'LinkToSlide',
            modify.setHyperlinkTarget(1, false),
          ),
        )
        .addSlide('link', 2),
    );
    const xml = await text(zip, 'ppt/slides/slide2.xml');
    const [, id] =
      /name="LinkToSlide"[\s\S]*?<a:hlinkClick [^>]*r:id="([^"]+)"/.exec(xml);
    expect(
      (await relations(zip, 'ppt/slides/slide2.xml')).find((r) => r.id === id)
        .part,
    ).toBe('ppt/slides/slide1.xml');
  });
});

describe('custom shows, sections and the outline view', () => {
  const template = async (ids = ['256', '301', '287']) =>
    edited('threeSlidePres.pptx', {
      [PRES]: (xml) => {
        let i = 0;
        const own: string[] = [];
        const renumbered = xml.replace(/<p:sldId\b[^>]*>/g, (tag) => {
          own.push(/r:id="([^"]+)"/.exec(tag)[1]);
          return tag.replace(/ id="\d+"/, ` id="${ids[i++]}"`);
        });
        const shows =
          '<p:custShowLst>' +
          [[own[0], own[2]], [own[1]]]
            .map(
              (show, n) =>
                `<p:custShow name="Show ${n}" id="${n}"><p:sldLst>` +
                show.map((id) => `<p:sld r:id="${id}"/>`).join('') +
                '</p:sldLst></p:custShow>',
            )
            .join('') +
          '</p:custShowLst>';
        const sections =
          '<p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"><p14:sectionLst xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">' +
          [[ids[0]], [ids[1], ids[2]]]
            .map(
              (section, n) =>
                `<p14:section name="S${n + 1}" id="{0000000${n}-1111-4222-8333-444444444444}"><p14:sldIdLst>` +
                section.map((id) => `<p14:sldId id="${id}"/>`).join('') +
                '</p14:sldIdLst></p14:section>',
            )
            .join('') +
          '</p14:sectionLst></p:ext>';
        return renumbered
          .replace(/<p:notesSz[^>]*\/>/, (tag) => tag + shows)
          .replace(/<p:extLst>|<\/p:presentation>/, (tag) =>
            tag === '<p:extLst>'
              ? tag + sections
              : `<p:extLst>${sections}</p:extLst>${tag}`,
          );
      },
      'ppt/viewProps.xml': (xml) =>
        xml.replace(
          '</p:viewPr>',
          '<p:outlineViewPr><p:cViewPr><p:scale><a:sx n="33" d="100"/><a:sy n="33" d="100"/></p:scale><p:origin x="0" y="0"/></p:cViewPr><p:sldLst><p:sld r:id="rId1" collapse="1"/><p:sld r:id="rId2" collapse="1"/></p:sldLst></p:outlineViewPr></p:viewPr>',
        ),
      'ppt/_rels/viewProps.xml.rels': [1, 2].reduce(
        (xml, n) => addRel(`rId${n}`, 'slide', `slides/slide${n}.xml`)(xml),
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>',
      ),
    });

  /** Positions of the slides (from 1) each show, section and view lists. */
  const listsOf = async (zip: JSZip) => {
    const xml = parse(await text(zip, PRES));
    const slides = Array.from(xml.getElementsByTagName('p:sldId'));
    const lists = (tag: string, entry: string, attribute: string) =>
      Array.from(xml.getElementsByTagName(tag)).map((list) =>
        Array.from(list.getElementsByTagName(entry)).map(
          (item) =>
            slides.findIndex(
              (slide) =>
                slide.getAttribute(attribute) === item.getAttribute(attribute),
            ) + 1,
        ),
      );
    const listed = await slidesOf(zip);
    return {
      shows: lists('p:custShow', 'p:sld', 'r:id'),
      sections: lists('p14:section', 'p14:sldId', 'id'),
      outline: (await relations(zip, 'ppt/viewProps.xml')).map(
        (rel) => listed.indexOf(rel.part) + 1,
      ),
    };
  };

  test('renderDeck hands them over to the rendered slides', async () => {
    const pptx = await template();
    expect(await listsOf(await open(await renderDeck(pptx, {})))).toEqual({
      shows: [[1, 3], [2]],
      sections: [[1], [2, 3]],
      outline: [],
    });
    expect(
      await listsOf(await open(await renderDeck(pptx, {}, { slides: [2, 1] }))),
    ).toEqual({ shows: [[2], [1]], sections: [[2], [1]], outline: [] });
  });

  test.each([false, true])(
    'removeExistingSlides drops their entries (cleanup: %s)',
    async (cleanup) => {
      const file = `audit-assembly-show-${cleanup}.test.pptx`;
      const root = await edited(await template(), {
        'ppt/presProps.xml': (xml) =>
          xml.replace(
            /<p:presentationPr\b[^>]*>/,
            (tag) =>
              tag.replace(/\/>$/, '>') +
              '<p:showPr><p:custShow id="1"/></p:showPr>' +
              (tag.endsWith('/>') ? '</p:presentationPr>' : ''),
          ),
      });
      await make({ removeExistingSlides: true, cleanup })
        .loadRoot(root)
        .load('EmptySlide.pptx', 'empty')
        .addSlide('empty', 1)
        .write(file);
      const zip = await open(fs.readFileSync(`${outputDir}/${file}`));
      expect(await listsOf(zip)).toEqual({
        shows: [],
        sections: [[], []],
        outline: [],
      });
      expect(await text(zip, PRES)).not.toContain('custShow');
      expect(await text(zip, 'ppt/viewProps.xml')).not.toContain('p:sldLst');
      expect(await text(zip, 'ppt/presProps.xml')).not.toContain('custShow');
    },
  );

  test('they follow slides that are sorted or removed', async () => {
    const run = async (callback: Parameters<Automizer['modify']>[0]) => {
      const pres = make().loadRoot(await template());
      pres.modify(callback);
      return listsOf(await open(pres));
    };
    expect(await run(() => undefined)).toEqual({
      shows: [[1, 3], [2]],
      sections: [[1], [2, 3]],
      outline: [1, 2],
    });
    expect(await run(ModifyPresentationHelper.sortSlides([3, 1, 2]))).toEqual({
      shows: [[2, 1], [3]],
      sections: [[2], [3, 1]],
      outline: [2, 3],
    });
    expect(await run(ModifyPresentationHelper.removeSlides([1]))).toEqual({
      shows: [[2], [1]],
      sections: [[], [1, 2]],
      outline: [1],
    });
  });
});

describe('shape selectors', () => {
  const sameName = (creationIds: boolean) =>
    edited('SlideWithShapes.pptx', {
      'ppt/slides/slide2.xml': (xml) =>
        (creationIds
          ? xml
          : xml.replace(/<a16:creationId\b[^>]*\/>/g, '')
        ).replace(/name="(Arrow|Star|Drum)"/g, 'name="Same"'),
    });
  const run = async (creationIds: boolean, callback: (slide: Slide) => void) =>
    text(
      await open(
        make()
          .loadRoot('EmptyTemplate.pptx')
          .load(await sameName(creationIds), 'shapes')
          .addSlide('shapes', 2, callback),
      ),
      'ppt/slides/slide1.xml',
    );

  test.each([true, false])(
    'nameIdx names the n-th shape (creationIds: %s)',
    async (creationIds) => {
      const modified = await run(creationIds, (slide) =>
        slide.modifyElement({ name: 'Same', nameIdx: 2 }, describeAs('third')),
      );
      expect(shapesOf(modified)).toEqual(['4', '5', '6', '11']);
      expect(modified).toMatch(/<p:cNvPr id="11"[^>]*descr="third"/);
      const removed = await run(creationIds, (slide) => {
        slide.removeElement({ name: 'Same', nameIdx: 0 });
        slide.removeElement({ name: 'Same', nameIdx: 1 });
      });
      expect(shapesOf(removed)).toEqual(['4', '11']);
    },
  );

  test('ids from getAllTextElementIds() select with useCreationIds', async () => {
    const pres = make({ useCreationIds: true })
      .loadRoot('EmptyTemplate.pptx')
      .load('SlideWithShapes.pptx', 'shapes');
    const info = await pres.getInfo();
    const { id } = info.slideByNumber('shapes', 2);
    const { creationId } = info.elementByName('shapes', 2, 'Star');
    let byBareId: string;
    pres.addSlide('shapes', id, (slide) => {
      slide.modifyElement(creationId, describeAs('by id'));
      slide.modify(async () => {
        byBareId = (await slide.getElement(creationId)).name;
      });
    });
    expect(await text(await open(pres), 'ppt/slides/slide1.xml')).toMatch(
      /name="Star"[^>]*descr="by id"/,
    );
    expect(byBareId).toBe('Star');
  });

  test('getElement() takes the selectors modifyElement() takes', async () => {
    const found: XmlElement[] = [];
    await run(true, (slide) =>
      slide.modify(async () => {
        for (const selector of [
          { name: 'Same', nameIdx: 1 },
          { name: 'Cloud' },
        ]) {
          found.push((await slide.getElement(selector)).getXmlElement());
        }
      }),
    );
    expect(
      found.map((el) =>
        el.getElementsByTagName('p:cNvPr')[0].getAttribute('id'),
      ),
    ).toEqual(['6', '4']);
  });

  test('getAllElements() numbers names in one walk over the slide', async () => {
    const names = ['a', 'b', 'a', 'a', ''];
    const slide = parse(
      '<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="a"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/></p:nvGrpSpPr>' +
        names
          .map(
            (name) =>
              `<p:sp><p:nvSpPr><p:cNvPr id="9" name="${name}"/></p:nvSpPr><p:spPr/></p:sp>`,
          )
          .join('') +
        '</p:spTree></p:cSld></p:sld>',
    ).ownerDocument;
    const walk = jest.spyOn(XmlSlideHelper, 'getElementNameIdx');
    const elements = new XmlSlideHelper(slide).getAllElements();
    expect(elements.map((el) => el.nameIdx)).toEqual([0, 0, 1, 2, 0]);
    expect(walk).not.toHaveBeenCalled();
    walk.mockRestore();
    expect(
      elements.map((el) =>
        XmlSlideHelper.getElementNameIdx(el.getXmlElement()),
      ),
    ).toEqual([0, 0, 1, 2, 0]);
    // the filter of docs/helpers.md
    expect(new XmlSlideHelper(slide).getNamedElements(['p:sp'])).toHaveLength(
      5,
    );
  });

  test('added shapes get free ids, and connectors follow', async () => {
    const connector =
      '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="4" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>' +
      '<p:sp><p:nvSpPr><p:cNvPr id="50" name="Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp>' +
      '<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="51" name="Line"/><p:cNvCxnSpPr><a:stCxn id="50" idx="0"/><a:endCxn id="4" idx="0"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr/></p:cxnSp></p:grpSp>';
    const template = await edited('SlideWithShapes.pptx', {
      'ppt/slides/slide2.xml': (xml) =>
        xml.replace('</p:spTree>', connector + '</p:spTree>'),
    });
    const xml = await text(
      await open(
        make()
          .loadRoot('EmptyTemplate.pptx')
          .load(template, 'shapes')
          .addSlide('shapes', 1, (slide) => {
            slide.addElement('shapes', 2, 'Group');
            slide.addElement('shapes', 2, 'Group');
          }),
      ),
      'ppt/slides/slide1.xml',
    );
    const ids = shapesOf(xml);
    expect(new Set(ids).size).toBe(ids.length);
    const id = (name: string) =>
      [
        ...xml.matchAll(new RegExp(`<p:cNvPr id="(\\d+)" name="${name}"`, 'g')),
      ].map((m) => m[1]);
    expect([...xml.matchAll(/<a:stCxn id="(\d+)"/g)].map((m) => m[1])).toEqual(
      id('Box'),
    );
    expect([...xml.matchAll(/<a:endCxn id="(\d+)"/g)].map((m) => m[1])).toEqual(
      id('Group'),
    );
  });
});

describe('parts of removed and modified elements', () => {
  const data = <ChartData>(<unknown>{
    series: [{ label: 's' }],
    categories: [
      { label: 'x', values: [1] },
      { label: 'y', values: [2] },
    ],
  });
  const workbooks = async (zip: JSZip) => {
    const files = Object.keys(zip.files).filter((n) => /embeddings\/./.test(n));
    return Promise.all(
      files.map(async (n) => hash(await zip.file(n).async('nodebuffer'))),
    );
  };
  /** Hash of the workbook of PieChart on slide 2 of SlideWithCharts. */
  const original = async () => {
    const zip = await JSZip.loadAsync(
      fs.readFileSync(`${templateDir}/SlideWithCharts.pptx`),
    );
    const slide = 'ppt/slides/slide2.xml';
    const [, id] = /name="PieChart"[\s\S]*?<c:chart [^>]*r:id="([^"]+)"/.exec(
      await text(zip, slide),
    );
    const chart = (await relations(zip, slide)).find((r) => r.id === id).part;
    const book = (await relations(zip, chart)).find(
      (r) => r.type === 'package',
    );
    return hash(await zip.file(book.part).async('nodebuffer'));
  };
  const chartParts = (zip: JSZip) =>
    Object.keys(zip.files).filter((n) => /charts\/chart\d+\.xml$/.test(n));

  test.each(['jszip', 'fs'] as const)(
    'the workbook of a chart goes with it (%s)',
    async (mode) => {
      const params: Params =
        mode === 'fs'
          ? {
              archiveType: {
                mode,
                baseDir: `${__dirname}/pptx-cache`,
                cleanupWorkDir: true,
              },
            }
          : {};
      const run = async (name: string, callback: (slide: Slide) => void) => {
        const file = `audit-assembly-${name}-${mode}.test.pptx`;
        await make({
          ...params,
          ...(mode === 'fs'
            ? { archiveType: { ...params.archiveType, workDir: name } }
            : {}),
        })
          .loadRoot('EmptyTemplate.pptx')
          .load('SlideWithCharts.pptx', 'charts')
          .addSlide('charts', 2, callback)
          .write(file);
        return open(fs.readFileSync(`${outputDir}/${file}`));
      };
      const book = await original();
      expect(await workbooks(await run('keep', () => undefined))).toContain(
        book,
      );

      const removed = await run('remove', (s) => s.removeElement('PieChart'));
      expect(await workbooks(removed)).not.toContain(book);
      expect(await workbooks(removed)).toHaveLength(1);
      expect(chartParts(removed)).toHaveLength(1);

      const filled = await run('fill', (s) =>
        s.modifyElement('PieChart', modify.setChartData(data)),
      );
      expect(await workbooks(filled)).not.toContain(book);
      expect(await workbooks(filled)).toHaveLength(2);
      expect(chartParts(filled)).toHaveLength(2);
    },
  );

  test('SmartArt and embedded objects take their data along', async () => {
    const diagrams = await JSZip.loadAsync(
      fs.readFileSync(`${templateDir}/SlideWithDiagrams.pptx`),
    );
    const [, name] =
      /<p:graphicFrame>[\s\S]*?<p:cNvPr [^>]*name="([^"]+)"/.exec(
        await text(diagrams, 'ppt/slides/slide1.xml'),
      );
    const run = (callback: (slide: Slide) => void) =>
      open(
        make()
          .loadRoot('EmptyTemplate.pptx')
          .load('SlideWithDiagrams.pptx', 'diagrams')
          .addSlide('diagrams', 1, callback),
      );
    const parts = (zip: JSZip) =>
      Object.keys(zip.files).filter((n) => /diagrams\/[^_/]+\.xml$/.test(n));
    const kept = parts(await run(() => undefined)).length;
    expect(kept).toBeGreaterThan(0);
    expect(parts(await run((s) => s.removeElement(name)))).toEqual([]);
    expect(
      parts(await run((s) => s.modifyElement(name, describeAs('x')))),
    ).toHaveLength(kept);

    // PowerPoint 2007 form: no preview picture in the element
    const ole = await edited('SlideWithShapes.pptx', {
      'ppt/embeddings/oleObject7.bin': Buffer.from('secret'),
      '[Content_Types].xml': (xml) =>
        xml.replace(
          '</Types>',
          '<Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.oleObject"/></Types>',
        ),
      'ppt/slides/_rels/slide2.xml.rels': addRel(
        'rId77',
        'oleObject',
        '../embeddings/oleObject7.bin',
      ),
      'ppt/slides/slide2.xml': (xml) =>
        xml.replace(
          '</p:spTree>',
          '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="90" name="Object"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="9" cy="9"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole"><p:oleObj r:id="rId77" progId="Excel.Sheet.8"><p:embed/></p:oleObj></a:graphicData></a:graphic></p:graphicFrame></p:spTree>',
        ),
    });
    const zip = await open(
      make()
        .loadRoot('EmptyTemplate.pptx')
        .load(ole, 'ole')
        .addSlide('ole', 2, (slide) => slide.removeElement('Object')),
    );
    expect(await text(zip, 'ppt/slides/slide1.xml')).not.toContain('oleObj');
    expect(await workbooks(zip)).toEqual([]);
  });

  test('a master changed in place keeps parts another part uses', async () => {
    const frame =
      '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="90" name="Chart"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="9999999" cy="9999999"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId90"/></a:graphicData></a:graphic></p:graphicFrame></p:spTree>';
    const source = await JSZip.loadAsync(
      fs.readFileSync(`${templateDir}/SlideWithCharts.pptx`),
    );
    const chart = (await relations(source, 'ppt/slides/slide2.xml')).find(
      (rel) => rel.type === 'chart',
    ).part;
    const [book] = (await relations(source, chart)).filter(
      (rel) => rel.type === 'package',
    );
    const count = async (
      shared: boolean,
      callback: (master: Slide) => void,
    ) => {
      const edits: Edits = {
        'ppt/slideMasters/slideMaster1.xml': (xml) =>
          xml.replace('</p:spTree>', frame),
        'ppt/slideMasters/_rels/slideMaster1.xml.rels': addRel(
          'rId90',
          'chart',
          chart.replace('ppt/', '../'),
        ),
      };
      if (shared) {
        edits['ppt/slideLayouts/slideLayout1.xml'] = (xml) =>
          xml.replace('</p:spTree>', frame);
        edits['ppt/slideLayouts/_rels/slideLayout1.xml.rels'] = addRel(
          'rId90',
          'chart',
          chart.replace('ppt/', '../'),
        );
      }
      const pres = make({ removeExistingSlides: true })
        .loadRoot(await edited('SlideWithCharts.pptx', edits))
        .load('EmptySlide.pptx', 'empty')
        .addSlide('empty', 1)
        .modifyMaster(1, callback as never);
      const zip = await open(pres);
      return [!!zip.file(chart), !!zip.file(book.part)];
    };
    const remove = (master: Slide) => void master.removeElement('Chart');
    // the slides of the template still use this chart
    expect(await count(true, remove)).toEqual([true, true]);
    expect(await count(false, remove)).toEqual([true, true]);
  });

  test('a master changed in place drops a chart only it used', async () => {
    const file = 'audit-assembly-master-chart.test.pptx';
    // a master with a chart of its own, written by the library
    await make()
      .loadRoot('EmptyTemplate.pptx')
      .load('SlideWithCharts.pptx', 'charts')
      .load('SlidesWithAdditionalMaster.pptx', 'master')
      .addMaster('master', 1, (master) =>
        master.addElement('charts', 2, 'PieChart'),
      )
      .write(file);
    const root = fs.readFileSync(`${outputDir}/${file}`);
    const [book, ...others] = await workbooks(await open(root));
    expect(book).toBeDefined();
    expect(others).toEqual([]);
    const number = Math.max(
      ...Object.keys((await JSZip.loadAsync(root)).files).map((n) =>
        Number(/slideMaster(\d+)\.xml$/.exec(n)?.[1] ?? 0),
      ),
    );
    const removed = await open(
      make()
        .loadRoot(root)
        .modifyMaster(number, (master) => master.removeElement('PieChart')),
    );
    expect(await workbooks(removed)).toEqual([]);
    expect(chartParts(removed)).toEqual([]);
    const filled = await open(
      make()
        .loadRoot(root)
        .modifyMaster(number, (master) =>
          master.modifyElement('PieChart', modify.setChartData(data)),
        ),
    );
    expect(await workbooks(filled)).toHaveLength(1);
    expect(await workbooks(filled)).not.toContain(book);
  });

  test('a chart without relationships can be copied', async () => {
    const template = await edited('SlideWithCharts.pptx', {
      'ppt/charts/_rels/chart1.xml.rels': null,
      'ppt/charts/chart1.xml': (xml) =>
        xml.replace(/<c:externalData[\s\S]*?<\/c:externalData>/, ''),
    });
    const zip = await open(
      make()
        .loadRoot('EmptyTemplate.pptx')
        .load(template, 'charts')
        .addSlide('charts', 1),
    );
    expect(chartParts(zip).length).toBeGreaterThan(0);
  });

  test.each([
    ['SlideWithCharts.pptx', 'chart'],
    ['SlideWithDiagrams.pptx', 'diagram'],
  ])('slide 2 of %s leaves no relationship behind', async (template, type) => {
    const zip = await open(
      make()
        .loadRoot('EmptyTemplate.pptx')
        .load(template, 'source')
        .addSlide('source', 2),
    );
    const xml = await text(zip, 'ppt/slides/slide1.xml');
    const rels = (await relations(zip, 'ppt/slides/slide1.xml')).filter((rel) =>
      rel.type.startsWith(type),
    );
    expect(rels.length).toBeGreaterThan(0);
    for (const rel of rels) {
      if (rel.type !== 'diagramDrawing') expect(xml).toContain(`"${rel.id}"`);
    }
  });

  test('cleanup removes the relationships of a removed picture', async () => {
    const zip = await open(
      make({ cleanup: true })
        .loadRoot('EmptyTemplate.pptx')
        .load('SlideWithImages.pptx', 'images')
        .addSlide('images', 1, (slide) => slide.removeElement('Grafik 5')),
    );
    expect(
      (await relations(zip, 'ppt/slides/slide1.xml')).map((rel) => rel.type),
    ).not.toContain('image');
  });
});

describe('notes pages', () => {
  test('bring the notes master the root lacks, once', async () => {
    const file = 'audit-assembly-notes-master.test.pptx';
    await make()
      .loadRoot('EmptyTemplate.pptx')
      .load('SlideWithNotes.pptx', 'notes')
      .addSlide('notes', 1)
      .addSlide('notes', 1)
      .write(file);
    const zip = await open(fs.readFileSync(`${outputDir}/${file}`));
    const masters = (await relations(zip, PRES)).filter(
      (rel) => rel.type === 'notesMaster',
    );
    expect(masters).toHaveLength(1);
    expect(await text(zip, PRES)).toMatch(
      new RegExp(
        `</p:sldMasterIdLst><p:notesMasterIdLst><p:notesMasterId r:id="${masters[0].id}"/></p:notesMasterIdLst>`,
      ),
    );
    for (const n of [1, 2]) {
      expect(
        (await relations(zip, `ppt/notesSlides/notesSlide${n}.xml`)).find(
          (rel) => rel.type === 'notesMaster',
        ).part,
      ).toBe(masters[0].part);
    }
  });

  test('keep their own pictures, without warnings', async () => {
    const png = (color: string) => Buffer.from(`not really a png: ${color}`);
    const deck = async (color: string) => {
      const zip = await JSZip.loadAsync(
        fs.readFileSync(`${templateDir}/SlideWithNotes.pptx`),
      );
      const [note] = Object.keys(zip.files).filter((n) =>
        /notesSlides\/notesSlide\d+\.xml$/.test(n),
      );
      return edited('SlideWithNotes.pptx', {
        'ppt/media/image1.png': png(color),
        '[Content_Types].xml': (xml) =>
          xml.includes('Extension="png"')
            ? xml.replace('<Types', '<Types ')
            : xml.replace(
                '</Types>',
                '<Default Extension="png" ContentType="image/png"/></Types>',
              ),
        [note.replace('notesSlides/', 'notesSlides/_rels/') + '.rels']: addRel(
          'rId50',
          'image',
          '../media/image1.png',
        ),
        [note]: (xml: string) =>
          xml.replace(
            '</p:spTree>',
            '<p:pic><p:nvPicPr><p:cNvPr id="50" name="Pic"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId50"/></p:blipFill><p:spPr/></p:pic></p:spTree>',
          ),
      });
    };
    const warnings: unknown[] = [];
    const zip = await open(
      make({
        logger: {
          error: () => undefined,
          warn: (...args: unknown[]) => void warnings.push(args),
          info: () => undefined,
          debug: () => undefined,
        },
      })
        .loadRoot(await deck('red'))
        .load(await deck('blue'), 'blue')
        .addSlide('blue', 1),
    );
    const slide = (await slidesOf(zip)).pop();
    const notes = (await relations(zip, slide)).find(
      (rel) => rel.type === 'notesSlide',
    ).part;
    const picture = (await relations(zip, notes)).find(
      (rel) => rel.type === 'image',
    ).part;
    expect(await text(zip, picture)).toContain('blue');
    expect(warnings).toEqual([]);
  });
});

describe('asynchronous chart callbacks', () => {
  const later = <T>(fn: () => T): Promise<T> =>
    new Promise((resolve, reject) =>
      setTimeout(() => {
        try {
          resolve(fn());
        } catch (error) {
          reject(error);
        }
      }, 5),
    );
  const run = (callback: (el: XmlElement) => Promise<void>, params?: Params) =>
    open(
      make(params)
        .loadRoot('EmptyTemplate.pptx')
        .load('SlideWithCharts.pptx', 'charts')
        .addSlide('charts', 2, (slide) =>
          slide.modifyElement('PieChart', callback),
        ),
    );

  test('are awaited', async () => {
    const zip = await run((el) => later(() => describeAs('late')(el)));
    expect(await text(zip, 'ppt/slides/slide1.xml')).toContain('descr="late"');
  });

  test('reject like others, or are skipped with continueOnError', async () => {
    const fail = () =>
      later(() => {
        throw new Error('boom');
      });
    await expect(run(fail)).rejects.toThrow(CallbackError);
    await run(fail, { continueOnError: true });
  });
});

describe('numbers and lists of the presentation', () => {
  test('a deck without slides stays empty when loaded again', async () => {
    const pres = make().loadRoot('threeSlidePres.pptx');
    pres.modify(ModifyPresentationHelper.removeSlides([1, 2, 3]));
    const data = await (
      await pres.getJSZip()
    ).generateAsync({ type: 'nodebuffer' });
    const again = make().loadRoot('EmptyTemplate.pptx').load(data, 'empty');
    expect(await again.getTemplate('empty').getAllSlideNumbers()).toEqual([]);
  });

  test('write() counts a root nothing was added to', async () => {
    const summary = await make()
      .loadRoot('threeSlidePres.pptx')
      .write('audit-assembly-root-only.test.pptx');
    expect(summary).toMatchObject({ slides: 3, masters: 1, charts: 0 });
    expect(typeof summary.images).toBe('number');
  });

  test('master and layout ids stay in the range of unsignedInt', async () => {
    // the first master and its layouts take the last ids there are
    const master = 'ppt/slideMasters/slideMaster1.xml';
    const layouts = (
      await text(
        await JSZip.loadAsync(
          fs.readFileSync(`${templateDir}/SlideMasters.pptx`),
        ),
        master,
      )
    ).match(/<p:sldLayoutId\b/g).length;
    let id = 2 ** 32 - 1 - layouts;
    const root = await edited('SlideMasters.pptx', {
      [PRES]: (xml) =>
        xml.replace(
          /(<p:sldMasterId\b[^>]*? id=")\d+/,
          (_m, tag) => tag + id++,
        ),
      [master]: (xml) =>
        xml.replace(
          /(<p:sldLayoutId\b[^>]*? id=")\d+/g,
          (_m, tag) => tag + id++,
        ),
    });
    const zip = await open(make().loadRoot(root));
    const ids: number[] = [];
    for (const part of Object.keys(zip.files)) {
      if (part !== PRES && !/slideMaster\d+\.xml$/.test(part)) continue;
      for (const [, n] of (await text(zip, part)).matchAll(
        /<p:sld(?:Master|Layout)Id\b[^>]*? id="(\d+)"/g,
      )) {
        ids.push(Number(n));
      }
    }
    expect(new Set(ids).size).toBe(ids.length);
    expect(Math.min(...ids)).toBeGreaterThanOrEqual(2147483648);
    expect(Math.max(...ids)).toBeLessThan(2 ** 32);
  });
});

describe('generate()', () => {
  test('works with a PptxGenJS instance that has slides', async () => {
    const pptxGenJs = new PptxGenJS();
    pptxGenJs.addSlide().addText('own', { x: 1, y: 1 });
    const zip = await open(
      make({ pptxGenJs })
        .loadRoot('EmptyTemplate.pptx')
        .load('EmptySlide.pptx', 'empty')
        .addSlide('empty', 1, (slide) =>
          slide.generate((gen) => gen.addText('generated', { x: 1, y: 1 })),
        ),
    );
    expect(await text(zip, 'ppt/slides/slide1.xml')).toContain('generated');
  });

  test('works on the slide after an auto-paged table', async () => {
    const rows = Array.from({ length: 80 }, (_, i) => [{ text: `row ${i}` }]);
    const zip = await open(
      make()
        .loadRoot('EmptyTemplate.pptx')
        .load('EmptySlide.pptx', 'empty')
        .addSlide('empty', 1, (slide) =>
          slide.generate((gen) => gen.addTable(rows, { autoPage: true })),
        )
        .addSlide('empty', 1, (slide) =>
          slide.generate((gen) => gen.addText('next', { x: 1, y: 1 })),
        ),
    );
    expect(await text(zip, 'ppt/slides/slide2.xml')).toContain('next');
  });
});

test('mergeIntoSlideLayout() writes the position before the outline', async () => {
  const template = await edited('SlideWithShapes.pptx', {
    'ppt/slides/slide1.xml': (xml) =>
      xml.replace(
        /(<p:ph type="subTitle" idx="1"\/><\/p:nvPr><\/p:nvSpPr>)<p:spPr\/>/,
        '$1<p:spPr><a:ln w="25400"/></p:spPr>',
      ),
  });
  const zip = await open(
    make()
      .loadRoot('RootTemplate.pptx')
      .load(template, 'shapes')
      .addSlide(
        'shapes',
        1,
        (slide) => void slide.mergeIntoSlideLayout('Nur Titel'),
      ),
  );
  expect(await text(zip, 'ppt/slides/slide2.xml')).toMatch(
    /<p:spPr><a:xfrm>.*?<\/a:xfrm><a:ln w="25400"\/><\/p:spPr>/,
  );
});

describe('cleanup helpers', () => {
  const NS = 'xmlns:p="p" xmlns:a="a"';
  const shape = (spPr: string) =>
    parse(
      `<p:sp ${NS}><p:spPr>${spPr}</p:spPr><p:style><a:lnRef idx="2"/><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef></p:style></p:sp>`,
    );
  const spPrOf = (element: XmlElement) =>
    new XMLSerializer()
      .serializeToString(element.getElementsByTagName('p:spPr')[0])
      .replace(/ xmlns:\w+="\w+"/g, '');
  const BARE = '<a:noFill/><a:ln><a:noFill/></a:ln>';

  test('write "no fill" and "no line", the style has its own', () => {
    const { removeBackground, removeBorder } = ModifyCleanupHelper;
    for (const own of ['', '<a:solidFill/><a:ln w="1"/>', '<a:blipFill/>']) {
      const element = shape(`<a:prstGeom/>${own}<a:effectLst/>`);
      removeBackground(element);
      removeBorder(element);
      expect(spPrOf(element)).toBe(
        `<p:spPr><a:prstGeom/>${BARE}<a:effectLst/></p:spPr>`,
      );
      // the order of docs/helpers.md
      ModifyCleanupHelper.removeEffects(element);
      expect(spPrOf(element)).toContain(BARE);
      expect(spPrOf(element)).not.toContain('solidFill');
    }
  });

  test('removeShapeStyle() keeps a fill of the shape itself', () => {
    const own = '<a:solidFill><a:schemeClr val="accent3"/></a:solidFill>';
    for (const [fill, expected] of [
      [own, own],
      ['<a:noFill/>', '<a:noFill/>'],
      ['', own.replace('accent3', 'accent1')],
    ]) {
      const element = shape(fill);
      ModifyCleanupHelper.removeShapeStyle(element);
      expect(spPrOf(element)).toBe(`<p:spPr>${expected}</p:spPr>`);
    }
  });

  test('text that is not underlined or italic does not become bold', () => {
    const run = (attributes: string, clear: (el: XmlElement) => void) => {
      const element = parse(`<a:r ${NS}><a:rPr ${attributes}/></a:r>`);
      clear(element);
      return element.getElementsByTagName('a:rPr')[0].getAttribute('b');
    };
    const { clearTextUnderlineToBold, clearTextItalicsToBold } =
      ModifyCleanupHelper;
    expect(run('u="none"', clearTextUnderlineToBold)).toBeFalsy();
    expect(run('u="sng"', clearTextUnderlineToBold)).toBe('1');
    expect(run('i="0"', clearTextItalicsToBold)).toBeFalsy();
    expect(run('i="true"', clearTextItalicsToBold)).toBe('1');
  });
});

describe('XML helpers', () => {
  test('shapeProperties() finds every shape of the templates', async () => {
    let shapes = 0;
    for (const template of fs.readdirSync(templateDir)) {
      const zip = await JSZip.loadAsync(
        fs.readFileSync(`${templateDir}/${template}`),
      );
      for (const part of Object.keys(zip.files)) {
        if (!/ppt\/slide\w*\/slide\w*\.xml$/.test(part)) continue;
        const root = parse(await text(zip, part));
        const all = Array.from(root.getElementsByTagName('p:cNvPr'));
        expect(shapeProperties(root)).toEqual(all);
        shapes += all.length;
      }
    }
    expect(shapes).toBeGreaterThan(500);
  });

  const paragraphs = (xml: string) =>
    XmlSlideHelper.parseTextParagraphs(
      parse(`<p:sp xmlns:p="p" xmlns:a="a"><p:txBody>${xml}</p:txBody></p:sp>`),
    );

  test('parseTextParagraphs() reads formats by value', () => {
    const [plain, set] = paragraphs(
      '<a:p><a:r><a:rPr u="none" b="0" i="false"/><a:t>x</a:t></a:r></a:p>' +
        '<a:p><a:r><a:rPr u="sng" b="true" i="true"/><a:t>x</a:t></a:r></a:p>',
    );
    expect(plain).toEqual({ texts: ['x'] });
    expect(set).toEqual({
      texts: ['x'],
      isBold: true,
      isItalic: true,
      isUnderlined: true,
    });
  });

  test('parseTextParagraphs() keeps every line break', () => {
    const [{ texts }] = paragraphs(
      '<a:p><a:br/><a:r><a:t>One</a:t></a:r>\n  <a:br/><a:br/>\n<a:r><a:t>Two</a:t></a:r></a:p>',
    );
    expect(texts.join('')).toBe('\nOne\n\nTwo');
  });

  test('XmlRelationshipHelper answers for the document it was given', () => {
    const rels = (count: number) =>
      parse(
        `<Relationships>${Array.from({ length: count }, (_, i) => `<Relationship Id="rId${i}" Type="${REL}/slide" Target="slides/slide${i}.xml"/>`).join('')}</Relationships>`,
      ).ownerDocument;
    const helper = new XmlRelationshipHelper(rels(3));
    expect(helper.getTargetsByType(`${REL}/slide`)).toHaveLength(3);
    helper.setXml(rels(1));
    expect(helper.getTargetsByType(`${REL}/slide`)).toHaveLength(1);
  });

  test('findByCreationId() ignores braces', () => {
    const doc = parse(
      '<x xmlns:p="p" xmlns:a="a" xmlns:a16="a16"><p:sp><p:nvSpPr><p:cNvPr><a:extLst><a:ext><a16:creationId id="{AB}"/></a:ext></a:extLst></p:cNvPr></p:nvSpPr></p:sp></x>',
    ).ownerDocument;
    expect(XmlHelper.findByCreationId(doc, 'AB').nodeName).toBe('p:sp');
    expect(XmlHelper.findByCreationId(doc, '{AB}').nodeName).toBe('p:sp');
  });
});
