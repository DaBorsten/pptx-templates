import type Automizer from '../../automizer';
import type { ISlide } from '../../interfaces/islide';
import type { IGenerator } from '../../interfaces/igenerator';

/**
 * Browser build of ./generate-pptxgenjs.ts (chosen by the `browser` field of
 * package.json). The PptxGenJS bridge (`slide.generate()`) loads Node
 * modules, so the browser bundle leaves it out; template.ts loads this
 * class only for a slide that uses it.
 */
export default class GeneratePptxGenJs implements IGenerator {
  constructor(_automizer: Automizer, _slides: ISlide[]) {
    throw new Error(
      'slide.generate() (PptxGenJS) is not supported in the browser',
    );
  }

  async generateSlides(): Promise<void> {}

  async cleanup(): Promise<void> {}
}
