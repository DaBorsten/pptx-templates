/**
 * Entry of the browser bundle check (`bun run check:browser`): esbuild
 * bundles the built package for the browser, following the `browser` field
 * of package.json. It fails on any Node module without such a mapping.
 */
export { renderDeck, countFlowPages } from '../../dist';
