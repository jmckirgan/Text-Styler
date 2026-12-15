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

export type StyledTextContentMode =
  | 'plain'
  | 'rich';

/*
 * Background appearance options.
 *
 * solid:
 *   Uses the existing backgroundColour property.
 *
 * gradient2:
 *   Uses start and end gradient colours.
 *
 * gradient3:
 *   Uses start, middle and end gradient colours.
 */
export type StyledTextBackgroundType =
  | 'solid'
  | 'gradient2'
  | 'gradient3';


export interface IStyledTextProps {

  // Content
  text: string;

  contentMode: StyledTextContentMode;
  richTextHtml: string;

  onRichTextChange: (html: string) => void;
  isEditable: boolean;

  // Automatic hyperlink detection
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

  /*
   * Determines whether the background is
   * solid, two-colour gradient or
   * three-colour gradient.
   */
  backgroundType: StyledTextBackgroundType;

  /*
   * Existing solid background colour.
   * Retained for backward compatibility.
   */
  backgroundColour: string;

  /*
   * New background gradient properties.
   * These are independent of the
   * existing text gradient settings.
   */
  backgroundGradientStart: string;
  backgroundGradientMiddle: string;
  backgroundGradientEnd: string;
  backgroundGradientAngle: number;

  /*
   * Shared background appearance settings.
   * Apply to both solid and gradient modes.
   */
  backgroundOpacity: number;
  backgroundPaddingHorizontal: number;
  backgroundPaddingVertical: number;
  backgroundBorderRadius: number;

  // Spacing
  marginTop: number;
  marginBottom: number;
}