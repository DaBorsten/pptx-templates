import { sameData } from '../src/extensions/text-flow/flow';

// 60 references to the level below, 6 levels: 60^6 values if followed
const nested = () => {
  let list: unknown[] = [{ t: 1 }];
  for (let i = 0; i < 6; i++) list = Array(60).fill(list);
  return list;
};

test('comparing the lists of two slide copies is bounded', () => {
  const start = Date.now();
  expect(sameData(nested(), nested())).toBe(false);
  expect(Date.now() - start).toBeLessThan(5000);
});

test('equal data in new objects is the same list', () => {
  const list = () => [{ t: 'a', n: { x: NaN } }, { t: 'b', n: null }];
  expect(sameData(list(), list())).toBe(true);
  expect(sameData(list(), [...list(), { t: 'c' }])).toBe(false);
  expect(sameData([{ t: 'a' }], [{ u: 'a' }])).toBe(false);
});
