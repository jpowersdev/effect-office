/**
 * Formatted text, shared by documents and slides.
 *
 * @stability experimental
 * @since 0.1.0
 */
import * as Arr from "effect/Array"

/**
 * Formatting of a piece of text.
 *
 * **Details**
 *
 * `font` is the name of a typeface, `color` is hex RGB, such as `"C00000"`, and
 * `size` is in points.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface TextStyle {
  readonly bold?: boolean | undefined
  readonly italic?: boolean | undefined
  readonly underline?: boolean | undefined
  readonly strike?: boolean | undefined
  readonly highlight?: string | undefined
  readonly font?: string | undefined
  readonly color?: string | undefined
  readonly size?: number | undefined
}

/**
 * Text with one formatting throughout.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Text extends TextStyle {
  readonly _tag: "Text"
  readonly text: string
}

/**
 * Content of one paragraph: plain text, formatted text, or several of them in a row.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export type Content = string | Text | ReadonlyArray<string | Text>

/**
 * Creates formatted text.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const text = (text: string, style?: TextStyle): Text => ({ _tag: "Text", text, ...style })

/**
 * Lists the pieces of a paragraph's content, with plain strings as unformatted text.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const toTexts = (content: Content): ReadonlyArray<Text> => {
  const parts: ReadonlyArray<string | Text> = typeof content === "string" || "_tag" in content ? [content] : content
  return Arr.map(parts, (part) => typeof part === "string" ? text(part) : part)
}
