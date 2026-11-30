import { Packer } from 'docx';
import { MarkdownDocx } from './MarkdownDocx';
import type { MarkdownDocxOptions } from './types';

export * from './types';
export * from './themes';
export * from './styles';
export * from './scripts';
export * from './math';
export * from './highlight';
export * from './images';
export * from './parser';
export * from './emitter';
export * from './ooxml';

export default function markdownDocx(
  markdown: string,
  options: MarkdownDocxOptions = {},
) {
  return MarkdownDocx.convert(markdown, options);
}

export { markdownDocx, markdownDocx as markdownToDocx, MarkdownDocx, Packer };
