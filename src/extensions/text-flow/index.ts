/**
 * `flow(list)` in templates: entries of a list flow through several text
 * boxes, measured with the fonts' real metrics. See docs/text-flow.md.
 */
export {
  FlowCache,
  FlowShown,
  TextFlow,
  flowArguments,
  flowPlanEntries,
} from './flow';
export type { FlowCall, FlowHost, FlowOptions, FlowPlan } from './flow';
export type { FontSource } from './fonts';
export { loadSlideStyles } from './slide-styles';
export type { SlideStyles } from './styles';
