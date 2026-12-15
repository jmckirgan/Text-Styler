import DOMPurify from 'dompurify';

/*
 * HTML elements permitted in Styled Text
 * Rich Text mode.
 *
 * Deliberately excludes:
 * - script
 * - iframe
 * - object
 * - embed
 * - form
 * - image
 * - video
 * - SVG
 */
const ALLOWED_TAGS: string[] = [
  'p',
  'br',
  'strong',
  'b',
  'em',
  'i',
  'u',
  's',
  'a',
  'ul',
  'ol',
  'li',
  'h1',
  'h2',
  'h3',
  'blockquote',
  'hr',
  'code',
  'pre'
];

/*
 * Only hyperlink-related attributes
 * are permitted.
 *
 * Inline styles and event handlers
 * are not allowed.
 */
const ALLOWED_ATTRIBUTES: string[] = [
  'href',
  'target',
  'rel'
];

/*
 * Only absolute HTTP, HTTPS and
 * mailto destinations are allowed.
 *
 * Blocks:
 * javascript:
 * data:
 * vbscript:
 * file:
 */
const ALLOWED_LINK_PATTERN: RegExp =
  /^(?:https?:\/\/[^\s<>"']+|mailto:[^\s@<>"]+@[^\s@<>"]+\.[^\s@<>"]+)$/i;


/*
 * Sanitise HTML before storing it
 * or passing it into the editor.
 */
export function sanitizeRichTextHtml(
  html: string | undefined
): string {

  const input: string =
    html || '<p></p>';

  const cleaned: string =
    DOMPurify.sanitize(
      input,
      {
        ALLOWED_TAGS,
        ALLOWED_ATTR: ALLOWED_ATTRIBUTES,

        ALLOWED_URI_REGEXP:
          ALLOWED_LINK_PATTERN,

        ALLOW_DATA_ATTR: false,
        ALLOW_ARIA_ATTR: false,

        USE_PROFILES: {
          html: true
        }
      }
    );

  return cleaned.trim().length > 0
    ? cleaned
    : '<p></p>';
}