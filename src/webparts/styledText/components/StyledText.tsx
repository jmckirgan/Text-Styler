import * as React from 'react';

import styles from './StyledText.module.scss';

import {
  IStyledTextProps
} from './IStyledTextProps';

import RichTextEditor from './RichTextEditor';


const NEUE_HAAS_FONT: string =
  '"Neue Haas Unica Pro", "Segoe UI", Arial, sans-serif';


const StyledText: React.FC<IStyledTextProps> = (
  props: IStyledTextProps
): React.ReactElement => {

  /*
   * =====================================================
   * GENERAL HELPERS
   * =====================================================
   */

  const normaliseColour = (
    value: string | undefined,
    fallback: string
  ): string => {

    const trimmedValue: string =
      (value || '').trim();

    return trimmedValue.length > 0
      ? trimmedValue
      : fallback;
  };


  const clampNumber = (
    value: number,
    minimum: number,
    maximum: number
  ): number => {

    if (!Number.isFinite(value)) {
      return minimum;
    }

    return Math.min(
      maximum,
      Math.max(minimum, value)
    );
  };


  /*
   * =====================================================
   * FONT FAMILY
   * =====================================================
   */

  const getFontFamily = (): string => {

    if (props.fontFamilyChoice === 'custom') {

      const customFont: string =
        (props.customFontFamily || '').trim();

      return customFont ||
        '"Segoe UI", Arial, sans-serif';
    }

    return props.fontFamilyChoice ||
      '"Segoe UI", Arial, sans-serif';
  };


  /*
   * =====================================================
   * TEXT BLOCK POSITION
   * =====================================================
   */

  const getBlockMargins = (): {
    marginLeft: string;
    marginRight: string;
  } => {

    switch (props.textBlockPosition) {

      case 'centre':
        return {
          marginLeft: 'auto',
          marginRight: 'auto'
        };

      case 'right':
        return {
          marginLeft: 'auto',
          marginRight: '0'
        };

      case 'left':
      default:
        return {
          marginLeft: '0',
          marginRight: 'auto'
        };
    }
  };


  /*
   * =====================================================
   * BACKGROUND COLOUR CONVERSION
   * =====================================================
   */

  const convertHexToRgba = (
    colour: string,
    alpha: number
  ): string | undefined => {

    const hexValue: string =
      colour.replace('#', '').trim();

    if (!/^[0-9a-fA-F]+$/.test(hexValue)) {
      return undefined;
    }

    let red: number;
    let green: number;
    let blue: number;

    if (hexValue.length === 3) {

      red = parseInt(
        hexValue.charAt(0) +
        hexValue.charAt(0),
        16
      );

      green = parseInt(
        hexValue.charAt(1) +
        hexValue.charAt(1),
        16
      );

      blue = parseInt(
        hexValue.charAt(2) +
        hexValue.charAt(2),
        16
      );

    } else if (
      hexValue.length === 6 ||
      hexValue.length === 8
    ) {

      red = parseInt(
        hexValue.substring(0, 2),
        16
      );

      green = parseInt(
        hexValue.substring(2, 4),
        16
      );

      blue = parseInt(
        hexValue.substring(4, 6),
        16
      );

    } else {
      return undefined;
    }

    return (
      `rgba(${red}, ${green}, ${blue}, ${alpha})`
    );
  };


  const convertRgbToRgba = (
    colour: string,
    alpha: number
  ): string | undefined => {

    const match: RegExpMatchArray | null =
      colour.match(
        /^rgba?\(\s*(\d{1,3})\s*,\s*(\d{1,3})\s*,\s*(\d{1,3})(?:\s*,\s*(?:0|1|0?\.\d+))?\s*\)$/i
      );

    if (!match) {
      return undefined;
    }

    const red: number =
      clampNumber(Number(match[1]), 0, 255);

    const green: number =
      clampNumber(Number(match[2]), 0, 255);

    const blue: number =
      clampNumber(Number(match[3]), 0, 255);

    return (
      `rgba(${red}, ${green}, ${blue}, ${alpha})`
    );
  };
/*
 * Converts a CSS colour into a value suitable
 * for a translucent background gradient.
 *
 * Hex and RGB colours use RGBA.
 * Other CSS colours use color-mix.
 */
const getGradientStopColour = (
  colourValue: string,
  fallback: string
): string => {

  const colour: string =
    normaliseColour(colourValue, fallback);

  const opacityPercentage: number =
    clampNumber(
      props.backgroundOpacity,
      0,
      100
    );

  const alpha: number =
    opacityPercentage / 100;

  if (alpha === 0) {
    return 'transparent';
  }

  if (colour.startsWith('#')) {
    return (
      convertHexToRgba(colour, alpha) ||
      'transparent'
    );
  }

  if (colour.toLowerCase().startsWith('rgb')) {
    return (
      convertRgbToRgba(colour, alpha) ||
      'transparent'
    );
  }

  return (
    `color-mix(in srgb, ` +
    `${colour} ${opacityPercentage}%, transparent)`
  );
};

  const getBackgroundColour = (): string => {

    if (!props.useBackground) {
      return 'transparent';
    }

    const colour: string =
      normaliseColour(
        props.backgroundColour,
        '#FFFFFF'
      );

    const opacityPercentage: number =
      clampNumber(
        props.backgroundOpacity,
        0,
        100
      );

    const alpha: number =
      opacityPercentage / 100;

    if (alpha === 0) {
      return 'transparent';
    }

    if (colour.startsWith('#')) {

      return (
        convertHexToRgba(colour, alpha) ||
        'transparent'
      );
    }

    if (colour.toLowerCase().startsWith('rgb')) {

      return (
        convertRgbToRgba(colour, alpha) ||
        'transparent'
      );
    }

    return (
      `color-mix(in srgb, ` +
      `${colour} ${opacityPercentage}%, transparent)`
    );
  };
/*
 * Generate a two- or three-colour
 * background gradient.
 *
 * This is independent of the text gradient.
 */
const getBackgroundGradient = (): string => {

  if (!props.useBackground) {
    return 'none';
  }

 if (
  !props.backgroundType ||
  props.backgroundType === 'solid'
) {
  return 'none';
}

  const startColour: string =
    getGradientStopColour(
      props.backgroundGradientStart,
      '#173642'
    );

  const middleColour: string =
    getGradientStopColour(
      props.backgroundGradientMiddle,
      '#0078d4'
    );

  const endColour: string =
    getGradientStopColour(
      props.backgroundGradientEnd,
      '#00a6a6'
    );

  const angle: number =
    clampNumber(
      props.backgroundGradientAngle,
      0,
      360
    );

  if (props.backgroundType === 'gradient3') {

    return (
      `linear-gradient(` +
      `${angle}deg, ` +
      `${startColour} 0%, ` +
      `${middleColour} 50%, ` +
      `${endColour} 100%)`
    );
  }

  return (
    `linear-gradient(` +
    `${angle}deg, ` +
    `${startColour} 0%, ` +
    `${endColour} 100%)`
  );
};


  /*
   * =====================================================
   * TEXT COLOURS
   * =====================================================
   */

  const fontColour: string =
    normaliseColour(
      props.fontColour,
      '#323130'
    );

  const gradientStartColour: string =
    normaliseColour(
      props.gradientStartColour,
      '#0078d4'
    );

  const gradientMiddleColour: string =
    normaliseColour(
      props.gradientMiddleColour,
      '#6b4eff'
    );

  const gradientEndColour: string =
    normaliseColour(
      props.gradientEndColour,
      '#6b2fa0'
    );


  /*
   * =====================================================
   * TWO- OR THREE-COLOUR GRADIENT
   * =====================================================
   */

  const getGradientBackground = (): string => {

    if (props.useGradientMiddleColour) {

      return (
        `linear-gradient(` +
        `${props.gradientAngle}deg, ` +
        `${gradientStartColour} 0%, ` +
        `${gradientMiddleColour} 50%, ` +
        `${gradientEndColour} 100%)`
      );
    }

    return (
      `linear-gradient(` +
      `${props.gradientAngle}deg, ` +
      `${gradientStartColour} 0%, ` +
      `${gradientEndColour} 100%)`
    );
  };


  /*
   * =====================================================
   * AUTOMATIC EMAIL AND URL DETECTION
   *
   * Used only in Plain Text mode.
   * =====================================================
   */

  const renderTextWithLinks = (
    text: string
  ): React.ReactNode => {

    if (!props.autoDetectLinks) {
      return text;
    }

    const linkPattern: RegExp =
      /(?:https?:\/\/|www\.)[^\s<>"']+|[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}/gi;

    const result: React.ReactNode[] = [];

    let lastIndex: number = 0;
    let match: RegExpExecArray | null;
    let key: number = 0;

    while (
      (match = linkPattern.exec(text)) !== null
    ) {

      const matchStart: number =
        match.index;

      const matchedText: string =
        match[0];

      if (matchStart > lastIndex) {

        result.push(
          text.substring(
            lastIndex,
            matchStart
          )
        );
      }

      let linkText: string =
        matchedText;

      let trailingText: string = '';

      /*
       * Remove trailing sentence punctuation.
       */

      while (
        linkText.length > 0 &&
        /[.,;:!?]/.test(
          linkText.charAt(linkText.length - 1)
        )
      ) {

        trailingText =
          linkText.charAt(linkText.length - 1) +
          trailingText;

        linkText =
          linkText.substring(
            0,
            linkText.length - 1
          );
      }

      /*
       * Remove unmatched closing parentheses.
       */

      const countCharacter = (
        value: string,
        character: string
      ): number => {

        return value.split(character).length - 1;
      };

      while (
        linkText.endsWith(')') &&
        countCharacter(linkText, ')') >
        countCharacter(linkText, '(')
      ) {

        trailingText = ')' + trailingText;

        linkText =
          linkText.substring(
            0,
            linkText.length - 1
          );
      }

      let href: string | undefined;

      /*
       * Email addresses.
       */

      if (
        linkText.indexOf('@') !== -1 &&
        !/^https?:\/\//i.test(linkText) &&
        !/^www\./i.test(linkText)
      ) {

        href = `mailto:${linkText}`;

      } else if (
        /^https?:\/\//i.test(linkText)
      ) {

        href = linkText;

      } else if (
        /^www\./i.test(linkText)
      ) {

        href = `https://${linkText}`;
      }

      /*
       * Validate allowed protocols.
       */

      let isSafeLink: boolean = false;

      if (href) {

        try {

          const parsedUrl: URL =
            new URL(href);

          isSafeLink =
            parsedUrl.protocol === 'https:' ||
            parsedUrl.protocol === 'http:' ||
            parsedUrl.protocol === 'mailto:';

        } catch {

          isSafeLink = false;
        }
      }

      if (isSafeLink && href) {

        const isEmailLink: boolean =
          href.toLowerCase().startsWith('mailto:');

        const linkStyle: React.CSSProperties = {
          color: 'inherit',
          textDecoration: 'underline',
          textUnderlineOffset: '0.12em',
          cursor: 'pointer',
          WebkitTextFillColor: 'inherit'
        };

        result.push(
          React.createElement(
            'a',
            {
              key: `styled-link-${key++}`,
              href,
              target: isEmailLink
                ? undefined
                : '_blank',
              rel: isEmailLink
                ? undefined
                : 'noopener noreferrer',
              style: linkStyle
            },
            linkText
          )
        );

      } else {

        result.push(linkText);
      }

      if (trailingText.length > 0) {
        result.push(trailingText);
      }

      lastIndex =
        matchStart + matchedText.length;
    }

    if (lastIndex < text.length) {

      result.push(
        text.substring(lastIndex)
      );
    }

    return result.length > 0
      ? result
      : text;
  };


  /*
   * =====================================================
   * ALIGNMENT AND DIMENSIONS
   * =====================================================
   */

  const textAlign:
    React.CSSProperties['textAlign'] =
      props.textAlignment === 'centre'
        ? 'center'
        : props.textAlignment;

  const blockMargins =
    getBlockMargins();

  const textWidth: number =
    clampNumber(
      props.textWidth,
      10,
      100
    );

  const horizontalPadding: number =
    props.useBackground
      ? clampNumber(
          props.backgroundPaddingHorizontal,
          0,
          100
        )
      : 0;

  const verticalPadding: number =
    props.useBackground
      ? clampNumber(
          props.backgroundPaddingVertical,
          0,
          100
        )
      : 0;

 const borderRadius: number =
  props.useBackground || props.useBorder
    ? clampNumber(
        props.backgroundBorderRadius,
        0,
        100
      )
    : 0;

const borderWidth: number =
  props.useBorder
    ? clampNumber(
        props.borderWidth,
        0,
        12
      )
    : 0;

const borderColour: string =
  normaliseColour(
    props.borderColour,
    '#173642'
  );


  /*
   * =====================================================
   * OUTER CONTAINER
   *
   * Shared by Plain Text and Rich Text modes.
   * =====================================================
   */

  const outerStyle: React.CSSProperties = {

    width:
      props.widthMode === 'fitContent'
        ? 'fit-content'
        : `${textWidth}%`,

    maxWidth:
      '100%',

    boxSizing:
      'border-box',

    marginTop:
      `${props.marginTop}px`,

    marginBottom:
      `${props.marginBottom}px`,

    marginLeft:
      blockMargins.marginLeft,

    marginRight:
      blockMargins.marginRight,

    paddingLeft:
      `${horizontalPadding}px`,

    paddingRight:
      `${horizontalPadding}px`,

    paddingTop:
      `${verticalPadding}px`,

    paddingBottom:
      `${verticalPadding}px`,

    borderRadius:
  `${borderRadius}px`,
/*
 * Individual border sides.
 *
 * All four sides default to enabled,
 * preserving existing full borders.
 */
borderStyle:
  props.useBorder
    ? (props.borderStyle || 'solid')
    : 'none',

borderColor:
  props.useBorder
    ? borderColour
    : 'transparent',

borderTopWidth:
  props.useBorder && props.borderTop !== false
    ? `${borderWidth}px`
    : '0px',

borderRightWidth:
  props.useBorder && props.borderRight !== false
    ? `${borderWidth}px`
    : '0px',

borderBottomWidth:
  props.useBorder && props.borderBottom !== false
    ? `${borderWidth}px`
    : '0px',

borderLeftWidth:
  props.useBorder && props.borderLeft !== false
    ? `${borderWidth}px`
    : '0px',
backgroundColor:
  props.useBackground &&
  props.backgroundType !== 'gradient2' &&
  props.backgroundType !== 'gradient3'
    ? getBackgroundColour()
    : 'transparent',

backgroundImage:
  getBackgroundGradient(),

backgroundRepeat:
  'no-repeat'
  };


  /*
   * =====================================================
   * INNER TEXT STYLING
   *
   * Plain Text supports gradients.
   * Rich Text uses solid text colour.
   * =====================================================
   */

  const innerTextStyle: React.CSSProperties = {

    display:
      'block',

    fontFamily:
      getFontFamily(),

    fontSize:
      `${props.fontSize}px`,

    fontWeight:
      props.fontWeight,

    letterSpacing:
      `${props.letterSpacing}px`,

    lineHeight:
      props.lineHeight,

    textAlign,

    textTransform:
      props.textTransform,

    whiteSpace:
      'pre-wrap',

    overflowWrap:
      'break-word',

    wordBreak:
      'normal'
  };


  if (
    props.contentMode !== 'rich' &&
    props.useGradient
  ) {

    innerTextStyle.backgroundImage =
      getGradientBackground();

    innerTextStyle.backgroundClip =
      'text';

    innerTextStyle.WebkitBackgroundClip =
      'text';

    innerTextStyle.color =
      'transparent';

    innerTextStyle.WebkitTextFillColor =
      'transparent';

  } else {

    innerTextStyle.backgroundImage =
      'none';

    innerTextStyle.backgroundClip =
      'border-box';

    innerTextStyle.WebkitBackgroundClip =
      'border-box';

    innerTextStyle.color =
      fontColour;

    innerTextStyle.WebkitTextFillColor =
      fontColour;
  }


  /*
   * =====================================================
   * CONTENT RENDERING
   * =====================================================
   */

  const displayText: string =
    props.text ||
    'Enter your text in the web part properties.';


  const renderContent = (): React.ReactNode => {

    /*
     * RICH TEXT MODE
     */

    if (props.contentMode === 'rich') {

      return (
        <RichTextEditor
          html={props.richTextHtml || '<p></p>'}
          onChange={props.onRichTextChange}
          isEditable={props.isEditable}
          isNeueHaas={
            props.fontFamilyChoice === NEUE_HAAS_FONT
          }
        />
      );
    }

    /*
     * PLAIN TEXT MODE
     */

    return renderTextWithLinks(displayText);
  };


  /*
   * =====================================================
   * FINAL RENDER
   * =====================================================
   */

  return (
    <div className={styles.styledTextWebPart}>
      <div className={styles.textContainer}>
        <div
          className={styles.styledText}
          style={outerStyle}
        >
          <div style={innerTextStyle}>
            {renderContent()}
          </div>
        </div>
      </div>
    </div>
  );
};


export default StyledText;