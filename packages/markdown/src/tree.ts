/**
 * The document a Markdown text is read into: blocks, their text as inline nodes. Every string here is the text
 * itself (references and backslash escapes read, nothing escaped): what writes HTML, or a document, from the tree
 * escapes it once, where it writes it. Addresses are as written, not yet checked: whoever follows or loads one checks
 * it first.
 */

export type Inline =
  /** `\n` in it is a soft line break */
  | { t: 'text'; text: string }
  | { t: 'br' }
  | { t: 'code'; text: string }
  | { t: 'math'; tex: string; display: boolean }
  | { t: 'em' | 'strong' | 'del'; children: Inline[] }
  | {
      t: 'link'
      href: string
      title?: string
      /** the definition it was written with: the links of one share it */
      def?: object
      children: Inline[]
      /** written `<address>`: shown with its brackets when the address is not one to follow */
      angle?: boolean
    }
  | { t: 'image'; src: string; title?: string; def?: object; children: Inline[] }

export type Align = '' | 'left' | 'center' | 'right'

export type Block =
  | { t: 'paragraph'; children: Inline[] }
  | { t: 'heading'; level: number; children: Inline[] }
  | { t: 'rule' }
  /** `lang`: the first word after the fence, lower-cased ('' for none and for indented code); each line ends in `\n` */
  | { t: 'code'; lang: string; text: string; fenced: boolean }
  | { t: 'quote'; children: Block[] }
  | { t: 'list'; ordered: boolean; start: number; tight: boolean; items: ListItem[] }
  /** every row has at most as many cells as the header */
  | { t: 'table'; align: Align[]; head: Inline[][]; rows: Inline[][][] }

export interface ListItem {
  /** a task list item: whether it is ticked */
  checked?: boolean
  children: Block[]
}
