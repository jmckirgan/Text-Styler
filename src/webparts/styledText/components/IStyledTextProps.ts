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
 */
export type StyledTextBackgroundType =
  | 'solid'
  | 'gradient2'
  | 'gradient3';

/*
 * Supported border styles.
 */
export type StyledTextBorderStyle =
  | 'solid'
  | 'dashed'
  | 'dotted';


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
  backgroundType: StyledTextBackgroundType;

  backgroundColour: string;

  backgroundGradientStart: string;
  backgroundGradientMiddle: string;
  backgroundGradientEnd: string;
  backgroundGradientAngle: number;

  backgroundOpacity: number;
  backgroundPaddingHorizontal: number;
  backgroundPaddingVertical: number;

  /*
   * Shared corner radius for backgrounds
   * and borders.
   *
   * Existing property name retained
   * for backward compatibility.
   */
  backgroundBorderRadius: number;

  // Border appearance
  useBorder: boolean;
  borderWidth: number;
  borderColour: string;
  borderStyle: StyledTextBorderStyle;

  /*
   * Individual border sides.
   *
   * All four default to true in the web-part
   * configuration to preserve existing borders.
   */
  borderTop: boolean;
  borderRight: boolean;
  borderBottom: boolean;
  borderLeft: boolean;

  // Spacing
  marginTop: number;
  marginBottom: number;
}