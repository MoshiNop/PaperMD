import { browserImageResolver } from './images';
import { MarkdownDocx } from './MarkdownDocx';

MarkdownDocx.defaultImageResolver = browserImageResolver;

export * from './index';
export { default } from './index';
