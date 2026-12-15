import * as React from 'react';

import {
  EditorContent,
  useEditor
} from '@tiptap/react';

import StarterKit from '@tiptap/starter-kit';
import Link from '@tiptap/extension-link';
import Underline from '@tiptap/extension-underline';

import styles from './RichTextEditor.module.scss';

import {
  sanitizeRichTextHtml
} from './RichTextSanitizer';

export interface IRichTextEditorProps {
  html: string;
  onChange: (html: string) => void;
  isEditable: boolean;
  isNeueHaas: boolean;
  placeholder?: string;
}

const RichTextEditor: React.FC<IRichTextEditorProps> = (
  props: IRichTextEditorProps
): React.ReactElement => {

  const [editorVersion, setEditorVersion] =
    React.useState<number>(0);

  const editor = useEditor({
    extensions: [
      StarterKit.configure({
        heading: {
          levels: [1, 2, 3]
        }
      }),

      Underline,

      Link.configure({
        openOnClick: false,
        autolink: true,
        linkOnPaste: true,
        HTMLAttributes: {
          target: '_blank',
          rel: 'noopener noreferrer'
        }
      })
    ],

    content: sanitizeRichTextHtml(props.html),

    editable: props.isEditable,

    onUpdate: ({ editor: updatedEditor }) => {
      const safeHtml: string =
        sanitizeRichTextHtml(updatedEditor.getHTML());

      props.onChange(safeHtml);
    },

    onSelectionUpdate: () => {
      setEditorVersion((previous) => previous + 1);
    },

    onTransaction: () => {
      setEditorVersion((previous) => previous + 1);
    }
  });

  React.useEffect(() => {
    if (!editor) {
      return;
    }

    editor.setEditable(props.isEditable);
  }, [editor, props.isEditable]);

  React.useEffect(() => {
    if (!editor) {
      return;
    }

    const incomingHtml: string =
      sanitizeRichTextHtml(props.html);

    if (editor.getHTML() !== incomingHtml) {
      editor.commands.setContent(incomingHtml, false);
    }
  }, [editor, props.html]);

  const executeCommand = (
    command: () => void
  ): void => {
    if (!editor || !props.isEditable) {
      return;
    }

    command();
  };

  const setLink = (): void => {
    if (!editor || !props.isEditable) {
      return;
    }

    const previousUrl: string =
      editor.getAttributes('link').href || '';

    const enteredUrl: string | null =
      window.prompt(
        'Enter a website URL or email address:',
        previousUrl
      );

    if (enteredUrl === null) {
      return;
    }

    const trimmedUrl: string = enteredUrl.trim();

    if (trimmedUrl.length === 0) {
      editor.chain().focus().unsetLink().run();
      return;
    }

    let href: string = trimmedUrl;

    if (/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(href)) {
      href = `mailto:${href}`;
    }

    if (/^www\./i.test(href)) {
      href = `https://${href}`;
    }

    try {
      const parsedUrl: URL = new URL(href);

      const isAllowed: boolean =
        parsedUrl.protocol === 'https:' ||
        parsedUrl.protocol === 'http:' ||
        parsedUrl.protocol === 'mailto:';

      if (!isAllowed) {
        window.alert(
          'Only HTTP, HTTPS and email links are supported.'
        );
        return;
      }
    } catch {
      window.alert(
        'Please enter a valid website URL or email address.'
      );
      return;
    }

    editor
      .chain()
      .focus()
      .extendMarkRange('link')
      .setLink({ href })
      .run();
  };

  const toolbarButton = (
    label: string,
    title: string,
    onClick: () => void,
    isActive: boolean = false,
    disabled: boolean = false
  ): React.ReactElement => {
    return (
      <button
        type="button"
        className={
          isActive
            ? `${styles.toolbarButton} ${styles.active}`
            : styles.toolbarButton
        }
        title={title}
        aria-label={title}
        aria-pressed={isActive}
        disabled={disabled || !props.isEditable}
        onMouseDown={(event) => {
          event.preventDefault();
        }}
        onClick={onClick}
      >
        {label}
      </button>
    );
  };

  if (!editor) {
    return (
      <div className={styles.editorLoading}>
        Loading editor...
      </div>
    );
  }

  void editorVersion;

  return (
    <div
      className={
        props.isNeueHaas
          ? `${styles.richTextEditor} ${styles.neueHaas}`
          : styles.richTextEditor
      }
    >

      {props.isEditable && (
        <div
          className={styles.toolbar}
          role="toolbar"
          aria-label="Rich text formatting"
        >

          {toolbarButton(
            'B',
            'Bold',
            () => executeCommand(() => {
              editor.chain().focus().toggleBold().run();
            }),
            editor.isActive('bold')
          )}

          {toolbarButton(
            'I',
            'Italic',
            () => executeCommand(() => {
              editor.chain().focus().toggleItalic().run();
            }),
            editor.isActive('italic')
          )}

          {toolbarButton(
            'U',
            'Underline',
            () => executeCommand(() => {
              editor.chain().focus().toggleUnderline().run();
            }),
            editor.isActive('underline')
          )}

          <span className={styles.toolbarSeparator} />

          {toolbarButton(
            '• List',
            'Bulleted list',
            () => executeCommand(() => {
              editor.chain().focus().toggleBulletList().run();
            }),
            editor.isActive('bulletList')
          )}

          {toolbarButton(
            '1. List',
            'Numbered list',
            () => executeCommand(() => {
              editor.chain().focus().toggleOrderedList().run();
            }),
            editor.isActive('orderedList')
          )}

          {toolbarButton(
            '←',
            'Decrease list indentation',
            () => executeCommand(() => {
              if (
                editor.isActive('bulletList') ||
                editor.isActive('orderedList')
              ) {
                editor.chain()
                  .focus()
                  .liftListItem('listItem')
                  .run();
              }
            })
          )}

          {toolbarButton(
            '→',
            'Increase list indentation',
            () => executeCommand(() => {
              if (
                editor.isActive('bulletList') ||
                editor.isActive('orderedList')
              ) {
                editor.chain()
                  .focus()
                  .sinkListItem('listItem')
                  .run();
              }
            })
          )}

          <span className={styles.toolbarSeparator} />

          {toolbarButton(
            'Link',
            'Insert or edit hyperlink',
            setLink,
            editor.isActive('link')
          )}

          {toolbarButton(
            'Unlink',
            'Remove hyperlink',
            () => executeCommand(() => {
              editor.chain().focus().unsetLink().run();
            }),
            false,
            !editor.isActive('link')
          )}

          <span className={styles.toolbarSeparator} />

          {toolbarButton(
            '↶',
            'Undo',
            () => executeCommand(() => {
              editor.chain().focus().undo().run();
            }),
            false,
            !editor.can().undo()
          )}

          {toolbarButton(
            '↷',
            'Redo',
            () => executeCommand(() => {
              editor.chain().focus().redo().run();
            }),
            false,
            !editor.can().redo()
          )}

          {toolbarButton(
            'Clear',
            'Remove formatting',
            () => executeCommand(() => {
              editor.chain()
                .focus()
                .unsetAllMarks()
                .clearNodes()
                .run();
            })
          )}

        </div>
      )}

      <div
        className={styles.editorContent}
        data-editable={props.isEditable}
      >
        <EditorContent editor={editor} />
      </div>

    </div>
  );
};

export default RichTextEditor;