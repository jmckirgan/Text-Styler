export type StyledTextAlignment =
  | 'left'
  | 'centre'
  | 'right';

export type StyledTextTransform =
  | 'none'
  | 'uppercase'
  | 'lowercase'
  | 'capitalize';

export type StyledTextBlockPosition =
  | 'left'
  | 'centre'
  | 'right';

export type StyledTextWidthMode =
  | 'percentage'
  | 'fitContent';

/*
 * Content editing modes.
 *
 * Plain mode preserves the existing
 * Styled Text functionality.
 *
 * Rich mode enables the Tiptap editor.
 */
export type StyledTextContentMode =
  | 'plain'
  | 'rich';

export interface IStyledTextProps {

  // Content
  text: string;

  contentMode: StyledTextContentMode;
  richTextHtml: string;

  /*
   * Called whenever rich-text content changes.
   * The parent web part will use this callback
   * to persist the updated HTML.
   */
  onRichTextChange: (html: string) => void;

  /*
   * Determines whether the rich-text editor
   * displays its formatting toolbar and
   * permits editing.
   */
  isEditable: boolean;

  // Automatic email and URL detection
  autoDetectLinks: boolean;

  // Font
  fontFamilyChoice: string;
  customFontFamily: string;

  fontSize: number;
  fontWeight: number;
  fontColour: string;

  letterSpacing: number;
  lineHeight: number;

  textAlignment: StyledTextAlignment;
  textTransform: StyledTextTransform;

  // Width and positioning
  widthMode: StyledTextWidthMode;
  textWidth: number;
  textBlockPosition: StyledTextBlockPosition;

  // Text gradient
  useGradient: boolean;
  gradientStartColour: string;

  useGradientMiddleColour: boolean;
  gradientMiddleColour: string;

  gradientEndColour: string;
  gradientAngle: number;

  // Background
  useBackground: boolean;
  backgroundColour: string;
  backgroundOpacity: number;
  backgroundPaddingHorizontal: number;
  backgroundPaddingVertical: number;
  backgroundBorderRadius: number;

  // Spacing
  marginTop: number;
  marginBottom: number;
}
