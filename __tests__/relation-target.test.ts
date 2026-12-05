import { DOMParser } from '@xmldom/xmldom';
import { XmlRelationshipHelper } from '../src/helper/xml-relationship-helper';

const rel = (target: string) =>
  new DOMParser()
    .parseFromString(
      `<Relationship Id="rId1" Type="http://x/slide" Target="${target}"/>`,
      'text/xml',
    )
    .documentElement as unknown as Parameters<
    typeof XmlRelationshipHelper.parseRelationTarget
  >[0];

test('parseRelationTarget splits the trailing number', () => {
  const t = XmlRelationshipHelper.parseRelationTarget(rel('../slides/slide12.xml'));
  expect([t.filenameBase, t.number]).toEqual(['slide', 12]);
  const digits = XmlRelationshipHelper.parseRelationTarget(rel('123.xml'));
  expect([digits.filenameBase, digits.number]).toEqual(['1', 23]);
});

test('parseRelationTarget stays linear on a long digit run', () => {
  const start = Date.now();
  const t = XmlRelationshipHelper.parseRelationTarget(
    rel('https://x/a' + '1'.repeat(100_000) + 'x.htm'),
  );
  expect(Date.now() - start).toBeLessThan(100);
  expect(t.number).toBe(0);
});
