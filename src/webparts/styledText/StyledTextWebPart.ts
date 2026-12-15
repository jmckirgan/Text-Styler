import * as React from 'react';
import * as ReactDom from 'react-dom';

import {
  DisplayMode,
  Version
} from '@microsoft/sp-core-library';

import {
  type IPropertyPaneConfiguration,
  IPropertyPaneField,
  PropertyPaneChoiceGroup,
  PropertyPaneDropdown,
  PropertyPaneSlider,
  PropertyPaneTextField,
  PropertyPaneToggle
} from '@microsoft/sp-property-pane';

import {
  BaseClientSideWebPart
} from '@microsoft/sp-webpart-base';

import StyledText from './components/StyledText';

import {
  IStyledTextProps,
  StyledTextAlignment,
  StyledTextBackgroundType,
  StyledTextBlockPosition,
  StyledTextContentMode,
  StyledTextTransform,
  StyledTextWidthMode
} from './components/IStyledTextProps';

import {
  sanitizeRichTextHtml
} from './components/RichTextSanitizer';


const NEUE_HAAS_FONT: string =
  '"Neue Haas Unica Pro", "Segoe UI", Arial, sans-serif';

const DEFAULT_RICH_HTML: string = '<p></p>';


export interface IStyledTextWebPartProps {

  // Content
  text: string;
  contentMode: StyledTextContentMode;
  richTextHtml: string;
  autoDetectLinks: boolean;

  // Legacy font property
  fontFamily?: string;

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

  // Layout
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
  backgroundBorderRadius: number;

  // Spacing
  marginTop: number;
  marginBottom: number;
}


export default class StyledTextWebPart extends
  BaseClientSideWebPart<IStyledTextWebPartProps> {

  /*
   * =====================================================
   * RENDER
   * =====================================================
   */

  public render(): void {

    const element: React.ReactElement<IStyledTextProps> =
      React.createElement(
        StyledText,
        {
          text:
            this.properties.text,

          contentMode:
            this.properties.contentMode,

          richTextHtml:
            this.properties.richTextHtml,

          onRichTextChange:
            this._onRichTextChange,

          isEditable:
            this.displayMode === DisplayMode.Edit,

          autoDetectLinks:
            this.properties.autoDetectLinks,

          fontFamilyChoice:
            this.properties.fontFamilyChoice,

          customFontFamily:
            this.properties.customFontFamily,

          fontSize:
            this.properties.fontSize,

          fontWeight:
            this.properties.fontWeight,

          fontColour:
            this.properties.fontColour,

          letterSpacing:
            this.properties.letterSpacing,

          lineHeight:
            this.properties.lineHeight,

          textAlignment:
            this.properties.textAlignment,

          textTransform:
            this.properties.textTransform,

          widthMode:
            this.properties.widthMode,

          textWidth:
            this.properties.textWidth,

          textBlockPosition:
            this.properties.textBlockPosition,

          // Text gradient
          useGradient:
            this.properties.useGradient,

          gradientStartColour:
            this.properties.gradientStartColour,

          useGradientMiddleColour:
            this.properties.useGradientMiddleColour,

          gradientMiddleColour:
            this.properties.gradientMiddleColour,

          gradientEndColour:
            this.properties.gradientEndColour,

          gradientAngle:
            this.properties.gradientAngle,

          // Background
          useBackground:
            this.properties.useBackground,

          backgroundType:
            this.properties.backgroundType,

          backgroundColour:
            this.properties.backgroundColour,

          backgroundGradientStart:
            this.properties.backgroundGradientStart,

          backgroundGradientMiddle:
            this.properties.backgroundGradientMiddle,

          backgroundGradientEnd:
            this.properties.backgroundGradientEnd,

          backgroundGradientAngle:
            this.properties.backgroundGradientAngle,

          backgroundOpacity:
            this.properties.backgroundOpacity,

          backgroundPaddingHorizontal:
            this.properties.backgroundPaddingHorizontal,

          backgroundPaddingVertical:
            this.properties.backgroundPaddingVertical,

          backgroundBorderRadius:
            this.properties.backgroundBorderRadius,

          // Spacing
          marginTop:
            this.properties.marginTop,

          marginBottom:
            this.properties.marginBottom
        }
      );

    ReactDom.render(
      element,
      this.domElement
    );
  }


  /*
   * =====================================================
   * INITIALISATION
   * =====================================================
   */

  protected async onInit(): Promise<void> {

    await super.onInit();

    this._setDefaultProperties();
  }


  protected onDispose(): void {

    ReactDom.unmountComponentAtNode(
      this.domElement
    );
  }


  protected get dataVersion(): Version {

    return Version.parse('1.0');
  }


  /*
   * =====================================================
   * RICH TEXT CHANGE HANDLER
   * =====================================================
   */

  private _onRichTextChange = (
    html: string
  ): void => {

    if (
      this.displayMode !== DisplayMode.Edit ||
      this.properties.contentMode !== 'rich'
    ) {
      return;
    }

    const safeHtml: string =
      sanitizeRichTextHtml(html);

    const previousHtml: string =
      this.properties.richTextHtml || '';

    if (previousHtml === safeHtml) {
      return;
    }

    this.properties.richTextHtml =
      safeHtml;

    this.onPropertyPaneFieldChanged(
      'richTextHtml',
      previousHtml,
      safeHtml
    );
  };


  /*
   * =====================================================
   * DISPLAY MODE CHANGES
   * =====================================================
   */

  protected onDisplayModeChanged(
    oldDisplayMode: DisplayMode
  ): void {

    super.onDisplayModeChanged(oldDisplayMode);

    this.render();
  }


  /*
   * =====================================================
   * PROPERTY PANE CHANGES
   * =====================================================
   */

  protected onPropertyPaneFieldChanged(
    propertyPath: string,
    oldValue: unknown,
    newValue: unknown
  ): void {

    super.onPropertyPaneFieldChanged(
      propertyPath,
      oldValue,
      newValue
    );

    /*
     * Safely copy content into an empty destination
     * when switching between Plain and Rich Text.
     *
     * Never overwrite existing destination content.
     */

    if (
      propertyPath === 'contentMode' &&
      oldValue !== newValue
    ) {

      if (newValue === 'rich') {

        const richHtml: string =
          (this.properties.richTextHtml || '').trim();

        const richIsEmpty: boolean =
          richHtml.length === 0 ||
          richHtml === '<p></p>';

        const plainText: string =
          (this.properties.text || '').trim();

        if (
          richIsEmpty &&
          plainText.length > 0 &&
          plainText !== 'Styled text'
        ) {

          this.properties.richTextHtml =
            sanitizeRichTextHtml(
              this._plainTextToHtml(
                this.properties.text
              )
            );
        }

      } else if (newValue === 'plain') {

        const plainText: string =
          (this.properties.text || '').trim();

        const plainIsEmpty: boolean =
          plainText.length === 0 ||
          plainText === 'Styled text';

        const richHtml: string =
          (this.properties.richTextHtml || '').trim();

        if (
          plainIsEmpty &&
          richHtml.length > 0 &&
          richHtml !== '<p></p>'
        ) {

          this.properties.text =
            this._richHtmlToPlainText(richHtml);
        }
      }
    }

    /*
     * Ensure Neue Haas uses one of the
     * four genuine bundled font weights.
     */

    if (propertyPath === 'fontFamilyChoice') {

      const isNeueHaas: boolean =
        newValue === NEUE_HAAS_FONT;

      if (
        isNeueHaas &&
        [300, 400, 500, 900].indexOf(
          this.properties.fontWeight
        ) === -1
      ) {
        this.properties.fontWeight = 400;
      }
    }

    /*
     * Refresh conditional property-pane controls.
     */

    const refreshPropertyPane: boolean =
      (
        propertyPath === 'contentMode' ||
        propertyPath === 'useGradient' ||
        propertyPath === 'useGradientMiddleColour' ||
        propertyPath === 'fontFamilyChoice' ||
        propertyPath === 'widthMode' ||
        propertyPath === 'useBackground' ||
        propertyPath === 'backgroundType'
      ) &&
      oldValue !== newValue;

    if (refreshPropertyPane) {
      this.context.propertyPane.refresh();
    }

    /*
     * Avoid unnecessary re-rendering while
     * Tiptap is editing its own HTML.
     */

    if (propertyPath !== 'richTextHtml') {
      this.render();
    }
  }


  /*
   * =====================================================
   * DEFAULT PROPERTIES
   * =====================================================
   */

  private _setDefaultProperties(): void {

    // Content
    this.properties.text ??=
      'Styled text';

    this.properties.contentMode ??=
      'plain';

    this.properties.richTextHtml ??=
      DEFAULT_RICH_HTML;

    this.properties.richTextHtml =
      sanitizeRichTextHtml(
        this.properties.richTextHtml
      );

    this.properties.autoDetectLinks ??=
      true;

    // Font
    this._migrateLegacyFontFamily();

    this.properties.fontSize ??=
      24;

    this.properties.fontWeight ??=
      400;

    this.properties.fontColour ??=
      '#323130';

    this.properties.letterSpacing ??=
      0;

    this.properties.lineHeight ??=
      1.2;

    this.properties.textAlignment ??=
      'left';

    this.properties.textTransform ??=
      'none';

    // Layout
    this.properties.widthMode ??=
      'percentage';

    this.properties.textWidth ??=
      100;

    this.properties.textBlockPosition ??=
      'left';

    // Text gradient
    this.properties.useGradient ??=
      false;

    this.properties.gradientStartColour ??=
      '#0078d4';

    this.properties.useGradientMiddleColour ??=
      false;

    this.properties.gradientMiddleColour ??=
      '#6b4eff';

    this.properties.gradientEndColour ??=
      '#6b2fa0';

    this.properties.gradientAngle ??=
      90;

    // Background
    this.properties.useBackground ??=
      false;

    /*
     * Solid is the default for backward
     * compatibility with existing instances.
     */
    this.properties.backgroundType ??=
      'solid';

    this.properties.backgroundColour ??=
      '#FFFFFF';

    // Background gradient defaults
    this.properties.backgroundGradientStart ??=
      '#173642';

    this.properties.backgroundGradientMiddle ??=
      '#0078d4';

    this.properties.backgroundGradientEnd ??=
      '#00a6a6';

    this.properties.backgroundGradientAngle ??=
      90;

    // Shared background appearance
    this.properties.backgroundOpacity ??=
      100;

    this.properties.backgroundPaddingHorizontal ??=
      8;

    this.properties.backgroundPaddingVertical ??=
      4;

    this.properties.backgroundBorderRadius ??=
      8;

    // Spacing
    this.properties.marginTop ??=
      0;

    this.properties.marginBottom ??=
      16;

    /*
     * Ensure the corporate font uses an
     * available genuine weight.
     */

    if (
      this.properties.fontFamilyChoice === NEUE_HAAS_FONT &&
      [300, 400, 500, 900].indexOf(
        this.properties.fontWeight
      ) === -1
    ) {
      this.properties.fontWeight = 400;
    }
  }


  /*
   * =====================================================
   * FONT MIGRATION
   * =====================================================
   */

  private _migrateLegacyFontFamily(): void {

    if (this.properties.fontFamilyChoice) {

      this.properties.customFontFamily ??=
        NEUE_HAAS_FONT;

      return;
    }

    const legacyFontFamily: string =
      (this.properties.fontFamily || '').trim();

    if (legacyFontFamily.length === 0) {

      this.properties.fontFamilyChoice =
        NEUE_HAAS_FONT;

      this.properties.customFontFamily =
        NEUE_HAAS_FONT;

      return;
    }

    const matchingStandardFont:
      string | undefined =
        this._getStandardFontValues().find(
          (fontValue: string) =>
            fontValue.toLowerCase() ===
            legacyFontFamily.toLowerCase()
        );

    if (matchingStandardFont) {

      this.properties.fontFamilyChoice =
        matchingStandardFont;

      this.properties.customFontFamily =
        legacyFontFamily;

      return;
    }

    this.properties.fontFamilyChoice =
      'custom';

    this.properties.customFontFamily =
      legacyFontFamily;
  }


  private _getStandardFontValues(): string[] {

    return [
      NEUE_HAAS_FONT,
      '"Aptos", "Segoe UI", Arial, sans-serif',
      '"Aptos Display", "Segoe UI", Arial, sans-serif',
      '"Arial", sans-serif',
      '"Arial Black", Arial, sans-serif',
      '"Courier New", Courier, monospace',
      '"Georgia", serif',
      '"Segoe UI", Arial, sans-serif',
      '"Tahoma", Arial, sans-serif',
      '"Times New Roman", Times, serif',
      '"Trebuchet MS", Arial, sans-serif',
      '"Verdana", Arial, sans-serif'
    ];
  }


  /*
   * =====================================================
   * HTML CONVERSION HELPERS
   * =====================================================
   */

  private _plainTextToHtml(
    text: string
  ): string {

    const escapedText: string = text
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');

    const paragraphs: string[] =
      escapedText.split(/\r?\n/);

    return paragraphs
      .map(
        (paragraph: string) =>
          paragraph.trim().length > 0
            ? `<p>${paragraph}</p>`
            : '<p></p>'
      )
      .join('');
  }


  private _richHtmlToPlainText(
    html: string
  ): string {

    const container: HTMLDivElement =
      document.createElement('div');

    container.innerHTML =
      sanitizeRichTextHtml(html);

    const lines: string[] = [];

    const walk = (node: Node): void => {

      if (node.nodeType === Node.TEXT_NODE) {
        lines.push(node.textContent || '');
        return;
      }

      if (node.nodeType !== Node.ELEMENT_NODE) {
        return;
      }

      const element: Element =
        node as Element;

      const tagName: string =
        element.tagName.toLowerCase();

      if (tagName === 'br') {
        lines.push('\n');
        return;
      }

      if (tagName === 'li') {
        lines.push('\n• ');
      }

      Array.prototype.forEach.call(
        node.childNodes,
        (child: Node) => walk(child)
      );

      if (
        tagName === 'p' ||
        tagName === 'div' ||
        tagName === 'li' ||
        tagName === 'h1' ||
        tagName === 'h2' ||
        tagName === 'h3'
      ) {
        lines.push('\n');
      }
    };

    walk(container);

    return lines
      .join('')
      .replace(/\n{3,}/g, '\n\n')
      .trim();
  }


  /*
   * =====================================================
   * COLOUR VALIDATION
   * =====================================================
   */

  private _getColourErrorMessage(
    value: string
  ): string {

    const trimmedValue: string =
      (value || '').trim();

    if (trimmedValue.length === 0) {
      return 'Enter a CSS colour such as #323130.';
    }

    const hexPattern: RegExp =
      /^#([0-9a-fA-F]{3}|[0-9a-fA-F]{6}|[0-9a-fA-F]{8})$/;

    const rgbPattern: RegExp =
      /^rgba?\(\s*\d{1,3}\s*,\s*\d{1,3}\s*,\s*\d{1,3}(?:\s*,\s*(?:0|1|0?\.\d+))?\s*\)$/i;

    const hslPattern: RegExp =
      /^hsla?\(.+\)$/i;

    const namedColourPattern: RegExp =
      /^[a-zA-Z]+$/;

    if (
      hexPattern.test(trimmedValue) ||
      rgbPattern.test(trimmedValue) ||
      hslPattern.test(trimmedValue) ||
      namedColourPattern.test(trimmedValue)
    ) {
      return '';
    }

    return (
      'Use a valid CSS colour, for example ' +
      '#0078d4, rgb(0, 120, 212), or navy.'
    );
  }


  private _getCustomFontErrorMessage(
    value: string
  ): string {

    const trimmedValue: string =
      (value || '').trim();

    if (
      this.properties.fontFamilyChoice === 'custom' &&
      trimmedValue.length === 0
    ) {
      return 'Enter at least one CSS font family.';
    }

    return '';
  }


  /*
   * =====================================================
   * CONTENT FIELDS
   * =====================================================
   */

  private _getContentFields():
    IPropertyPaneField<unknown>[] {

    const fields:
      IPropertyPaneField<unknown>[] = [

        PropertyPaneChoiceGroup(
          'contentMode',
          {
            label: 'Content mode',

            options: [
              {
                key: 'plain',
                text: 'Plain Text'
              },
              {
                key: 'rich',
                text: 'Rich Text'
              }
            ]
          }
        )
      ];

    if (this.properties.contentMode === 'rich') {
      return fields;
    }

    fields.push(
      PropertyPaneTextField(
        'text',
        {
          label: 'Text',

          description:
            'Enter the text to display.',

          multiline: true,
          rows: 6,
          resizable: true
        }
      ),

      PropertyPaneToggle(
        'autoDetectLinks',
        {
          label: 'Automatically detect links',

          onText: 'Enabled',
          offText: 'Disabled'
        }
      )
    );

    return fields;
  }


  /*
   * =====================================================
   * FONT FIELDS
   * =====================================================
   */

  private _getFontFields():
    IPropertyPaneField<unknown>[] {

    const fontFields:
      IPropertyPaneField<unknown>[] = [

        PropertyPaneDropdown(
          'fontFamilyChoice',
          {
            label: 'Font family',

            options: [
              {
                key: NEUE_HAAS_FONT,
                text: 'Neue Haas Unica Pro'
              },
              {
                key:
                  '"Aptos", "Segoe UI", Arial, sans-serif',
                text: 'Aptos'
              },
              {
                key:
                  '"Aptos Display", "Segoe UI", Arial, sans-serif',
                text: 'Aptos Display'
              },
              {
                key: '"Arial", sans-serif',
                text: 'Arial'
              },
              {
                key: '"Arial Black", Arial, sans-serif',
                text: 'Arial Black'
              },
              {
                key: '"Courier New", Courier, monospace',
                text: 'Courier New'
              },
              {
                key: '"Georgia", serif',
                text: 'Georgia'
              },
              {
                key: '"Segoe UI", Arial, sans-serif',
                text: 'Segoe UI'
              },
              {
                key: '"Tahoma", Arial, sans-serif',
                text: 'Tahoma'
              },
              {
                key: '"Times New Roman", Times, serif',
                text: 'Times New Roman'
              },
              {
                key: '"Trebuchet MS", Arial, sans-serif',
                text: 'Trebuchet MS'
              },
              {
                key: '"Verdana", Arial, sans-serif',
                text: 'Verdana'
              },
              {
                key: 'custom',
                text: 'Custom...'
              }
            ]
          }
        )
      ];

    if (this.properties.fontFamilyChoice === 'custom') {

      fontFields.push(
        PropertyPaneTextField(
          'customFontFamily',
          {
            label: 'Custom font family',

            description:
              'Enter a CSS font stack.',

            deferredValidationTime: 300,

            onGetErrorMessage:
              this._getCustomFontErrorMessage.bind(this)
          }
        )
      );
    }

    return fontFields;
  }


  private _getFontWeightOptions(): {
    key: number;
    text: string;
  }[] {

    if (
      this.properties.fontFamilyChoice === NEUE_HAAS_FONT
    ) {

      return [
        { key: 300, text: '300 - Light' },
        { key: 400, text: '400 - Regular' },
        { key: 500, text: '500 - Medium' },
        { key: 900, text: '900 - Black' }
      ];
    }

    return [
      { key: 100, text: '100 - Thin' },
      { key: 200, text: '200 - Extra light' },
      { key: 300, text: '300 - Light' },
      { key: 400, text: '400 - Regular' },
      { key: 500, text: '500 - Medium' },
      { key: 600, text: '600 - Semi bold' },
      { key: 700, text: '700 - Bold' },
      { key: 800, text: '800 - Extra bold' },
      { key: 900, text: '900 - Black' }
    ];
  }


  /*
   * =====================================================
   * TEXT GRADIENT FIELDS
   * =====================================================
   */

  private _getColourFields():
    IPropertyPaneField<unknown>[] {

    if (!this.properties.useGradient) {

      return [
        PropertyPaneTextField(
          'fontColour',
          {
            label: 'Text colour',

            description:
              'Enter a CSS colour such as #323130.',

            deferredValidationTime: 300,

            onGetErrorMessage:
              this._getColourErrorMessage.bind(this)
          }
        )
      ];
    }

    const gradientFields:
      IPropertyPaneField<unknown>[] = [

        PropertyPaneTextField(
          'gradientStartColour',
          {
            label: 'Gradient start colour',

            deferredValidationTime: 300,

            onGetErrorMessage:
              this._getColourErrorMessage.bind(this)
          }
        ),

        PropertyPaneToggle(
          'useGradientMiddleColour',
          {
            label: 'Use middle colour',

            onText: 'Three-colour gradient',
            offText: 'Two-colour gradient',

            checked:
              this.properties.useGradientMiddleColour
          }
        )
      ];

    if (this.properties.useGradientMiddleColour) {

      gradientFields.push(
        PropertyPaneTextField(
          'gradientMiddleColour',
          {
            label: 'Gradient middle colour',

            description:
              'Positioned at the 50% midpoint.',

            deferredValidationTime: 300,

            onGetErrorMessage:
              this._getColourErrorMessage.bind(this)
          }
        )
      );
    }

    gradientFields.push(
      PropertyPaneTextField(
        'gradientEndColour',
        {
          label: 'Gradient end colour',

          deferredValidationTime: 300,

          onGetErrorMessage:
            this._getColourErrorMessage.bind(this)
        }
      ),

      PropertyPaneSlider(
        'gradientAngle',
        {
          label: 'Gradient angle',

          min: 0,
          max: 360,
          step: 1,
          showValue: true
        }
      )
    );

    return gradientFields;
  }


  /*
   * =====================================================
   * WIDTH FIELDS
   * =====================================================
   */

  private _getWidthFields():
    IPropertyPaneField<unknown>[] {

    const widthFields:
      IPropertyPaneField<unknown>[] = [

        PropertyPaneChoiceGroup(
          'widthMode',
          {
            label: 'Width mode',

            options: [
              {
                key: 'percentage',
                text: 'Percentage'
              },
              {
                key: 'fitContent',
                text: 'Fit to text'
              }
            ]
          }
        )
      ];

    if (this.properties.widthMode === 'percentage') {

      widthFields.push(
        PropertyPaneSlider(
          'textWidth',
          {
            label: 'Text width as a percentage',

            min: 10,
            max: 100,
            step: 1,
            showValue: true
          }
        )
      );
    }

    return widthFields;
  }


  /*
   * =====================================================
   * BACKGROUND FIELDS
   * =====================================================
   */

  private _getBackgroundFields():
    IPropertyPaneField<unknown>[] {

    const backgroundFields:
      IPropertyPaneField<unknown>[] = [

        PropertyPaneToggle(
          'useBackground',
          {
            label: 'Use background',

            onText: 'Background enabled',
            offText: 'Transparent',

            checked:
              this.properties.useBackground
          }
        )
      ];

    /*
     * Hide additional controls when disabled.
     */

    if (!this.properties.useBackground) {
      return backgroundFields;
    }

    /*
     * Background type selector.
     */

    backgroundFields.push(
      PropertyPaneDropdown(
        'backgroundType',
        {
          label: 'Background type',

          options: [
            {
              key: 'solid',
              text: 'Solid colour'
            },
            {
              key: 'gradient2',
              text: 'Two-colour gradient'
            },
            {
              key: 'gradient3',
              text: 'Three-colour gradient'
            }
          ]
        }
      )
    );

    /*
     * Solid background colour.
     */

    if (
      !this.properties.backgroundType ||
      this.properties.backgroundType === 'solid'
    ) {

      backgroundFields.push(
        PropertyPaneTextField(
          'backgroundColour',
          {
            label: 'Background colour',

            description:
              'Enter a CSS colour such as #173642.',

            deferredValidationTime: 300,

            onGetErrorMessage:
              this._getColourErrorMessage.bind(this)
          }
        )
      );

    } else {

      /*
       * Two- or three-colour background gradient.
       */

      backgroundFields.push(
        PropertyPaneTextField(
          'backgroundGradientStart',
          {
            label: 'Gradient start colour',

            deferredValidationTime: 300,

            onGetErrorMessage:
              this._getColourErrorMessage.bind(this)
          }
        )
      );

      /*
       * Middle colour is only shown for
       * three-colour gradients.
       */

      if (
        this.properties.backgroundType === 'gradient3'
      ) {

        backgroundFields.push(
          PropertyPaneTextField(
            'backgroundGradientMiddle',
            {
              label: 'Gradient middle colour',

              description:
                'Positioned at the 50% midpoint.',

              deferredValidationTime: 300,

              onGetErrorMessage:
                this._getColourErrorMessage.bind(this)
            }
          )
        );
      }

      backgroundFields.push(
        PropertyPaneTextField(
          'backgroundGradientEnd',
          {
            label: 'Gradient end colour',

            deferredValidationTime: 300,

            onGetErrorMessage:
              this._getColourErrorMessage.bind(this)
          }
        ),

        PropertyPaneSlider(
          'backgroundGradientAngle',
          {
            label: 'Gradient angle',

            min: 0,
            max: 360,
            step: 1,
            showValue: true
          }
        )
      );
    }

    /*
     * Shared background controls.
     *
     * Available for solid and gradient modes.
     */

    backgroundFields.push(
      PropertyPaneSlider(
        'backgroundOpacity',
        {
          label: 'Background opacity',

          min: 0,
          max: 100,
          step: 1,
          showValue: true
        }
      ),

      PropertyPaneSlider(
        'backgroundPaddingHorizontal',
        {
          label: 'Horizontal padding in pixels',

          min: 0,
          max: 100,
          step: 1,
          showValue: true
        }
      ),

      PropertyPaneSlider(
        'backgroundPaddingVertical',
        {
          label: 'Vertical padding in pixels',

          min: 0,
          max: 100,
          step: 1,
          showValue: true
        }
      ),

      PropertyPaneSlider(
        'backgroundBorderRadius',
        {
          label: 'Corner radius in pixels',

          min: 0,
          max: 100,
          step: 1,
          showValue: true
        }
      )
    );

    return backgroundFields;
  }


  /*
   * =====================================================
   * PROPERTY PANE CONFIGURATION
   * =====================================================
   */

  protected getPropertyPaneConfiguration():
    IPropertyPaneConfiguration {

    return {
      pages: [
        {
          header: {
            description:
              'Configure the text content and appearance.'
          },

          displayGroupsAsAccordion: true,

          groups: [

            /*
             * CONTENT
             */

            {
              groupName: 'Content',
              isCollapsed: false,

              groupFields:
                this._getContentFields()
            },

            /*
             * FONT
             */

            {
              groupName: 'Font',
              isCollapsed: false,

              groupFields: [
                ...this._getFontFields(),

                PropertyPaneSlider(
                  'fontSize',
                  {
                    label: 'Font size in pixels',

                    min: 8,
                    max: 160,
                    step: 1,
                    showValue: true
                  }
                ),

                PropertyPaneDropdown(
                  'fontWeight',
                  {
                    label: 'Font weight',

                    options:
                      this._getFontWeightOptions()
                  }
                ),

                PropertyPaneSlider(
                  'letterSpacing',
                  {
                    label: 'Letter spacing in pixels',

                    min: -5,
                    max: 20,
                    step: 0.5,
                    showValue: true
                  }
                ),

                PropertyPaneSlider(
                  'lineHeight',
                  {
                    label: 'Line height',

                    min: 0.8,
                    max: 3,
                    step: 0.1,
                    showValue: true
                  }
                ),

                PropertyPaneDropdown(
                  'textTransform',
                  {
                    label: 'Text transformation',

                    options: [
                      {
                        key: 'none',
                        text: 'None'
                      },
                      {
                        key: 'uppercase',
                        text: 'Uppercase'
                      },
                      {
                        key: 'lowercase',
                        text: 'Lowercase'
                      },
                      {
                        key: 'capitalize',
                        text: 'Capitalise each word'
                      }
                    ]
                  }
                )
              ]
            },

            /*
             * COLOUR
             */

            {
              groupName: 'Colour',
              isCollapsed: false,

              groupFields: [
                PropertyPaneToggle(
                  'useGradient',
                  {
                    label: 'Use gradient',

                    onText: 'Gradient enabled',
                    offText: 'Plain colour',

                    checked:
                      this.properties.useGradient
                  }
                ),

                ...this._getColourFields()
              ]
            },

            /*
             * BACKGROUND
             */

            {
              groupName: 'Background',
              isCollapsed: false,

              groupFields:
                this._getBackgroundFields()
            },

            /*
             * LAYOUT
             */

            {
              groupName: 'Layout',
              isCollapsed: false,

              groupFields: [
                ...this._getWidthFields(),

                PropertyPaneChoiceGroup(
                  'textBlockPosition',
                  {
                    label: 'Text block position',

                    options: [
                      {
                        key: 'left',
                        text: 'Left',

                        iconProps: {
                          officeFabricIconFontName:
                            'AlignLeft'
                        }
                      },
                      {
                        key: 'centre',
                        text: 'Centre',

                        iconProps: {
                          officeFabricIconFontName:
                            'AlignCenter'
                        }
                      },
                      {
                        key: 'right',
                        text: 'Right',

                        iconProps: {
                          officeFabricIconFontName:
                            'AlignRight'
                        }
                      }
                    ]
                  }
                ),

                PropertyPaneChoiceGroup(
                  'textAlignment',
                  {
                    label:
                      'Text alignment within the block',

                    options: [
                      {
                        key: 'left',
                        text: 'Left',

                        iconProps: {
                          officeFabricIconFontName:
                            'AlignLeft'
                        }
                      },
                      {
                        key: 'centre',
                        text: 'Centre',

                        iconProps: {
                          officeFabricIconFontName:
                            'AlignCenter'
                        }
                      },
                      {
                        key: 'right',
                        text: 'Right',

                        iconProps: {
                          officeFabricIconFontName:
                            'AlignRight'
                        }
                      }
                    ]
                  }
                ),

                PropertyPaneSlider(
                  'marginTop',
                  {
                    label: 'Top margin in pixels',

                    min: 0,
                    max: 100,
                    step: 1,
                    showValue: true
                  }
                ),

                PropertyPaneSlider(
                  'marginBottom',
                  {
                    label: 'Bottom margin in pixels',

                    min: 0,
                    max: 100,
                    step: 1,
                    showValue: true
                  }
                )
              ]
            }
          ]
        }
      ]
    };
  }
}