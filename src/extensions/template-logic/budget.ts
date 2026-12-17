import type IArchive from '../../interfaces/iarchive';
import type { RenderTemplateOptions } from './types';
import { ExpressionBudget, newExpressionBudget } from './expression';

/**
 * One budget per output archive: the slides of a deck share it, so a deck
 * cannot multiply the limit by its number of slides or flow() pages.
 * Keyed by the archive, nothing shared between Automizer instances.
 */
const budgets = new WeakMap<IArchive, ExpressionBudget>();
export const budgetOf = (
  archive: IArchive,
  options?: RenderTemplateOptions,
): ExpressionBudget => {
  if (!budgets.has(archive)) {
    budgets.set(archive, newExpressionBudget(options?.limits));
  }
  return budgets.get(archive);
};

/** Counting flow pages and writing the deck use separate archives. */
export const shareBudget = (
  counting: IArchive,
  output: IArchive,
  options: RenderTemplateOptions,
): void => {
  budgets.set(output, budgetOf(counting, options));
};
