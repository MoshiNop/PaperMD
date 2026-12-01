import { browserDiagramRenderer } from './diagrams-browser';
import { browserImageResolver } from './images';
import { MarkdownDocx } from './MarkdownDocx';

MarkdownDocx.defaultImageResolver = browserImageResolver;
MarkdownDocx.defaultDiagramRenderer = browserDiagramRenderer;

export {
  browserDiagramRenderer,
  getDiagramCacheKey,
  seedDiagramCache,
  svgStringToPngItem,
} from './diagrams-browser';
export * from './index';
export { default } from './index';
