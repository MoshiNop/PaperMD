import { nodeImageResolver } from './adapters/node-images';
import { MarkdownDocx } from './MarkdownDocx';

MarkdownDocx.defaultImageResolver = nodeImageResolver;

export * from './index';
export * from './adapters/node-images';
export * from './adapters/node-diagrams';
export { default } from './index';
