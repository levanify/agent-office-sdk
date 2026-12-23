# Writing on a canvas

One way to type for every file type. It gives the hidden field, keys of Mac and Windows, dead keys, Chinese and Japanese, the mouse, copy and paste, the caret and the choice. Your file type gives places, and writes.

1. `WrittenText` says where text is: `caretOf`, `spotAt`, `framesOf`, `lineOf`, `upright` (up and down), `beside`, `order`, `ends`. For one text box, `writtenIn({ page, layout, paragraphs })` makes it from a `TextLayout`. A `Spot` is `{ block, at }`, where `block` is any key of a paragraph that you choose and `at` counts UTF-16 letters.
2. `WritingHost` is what you do: `write(over, text)` (new lines in `text` begin paragraphs, `\v` a line; `text` may be only the letters that differ, so hold a `LastDraft`: give it `writer.draft` in `begins` and in `changed`, and in `write` take from `last.written(savedText, over, text)` what to write, cut only between whole letters, and `typed`, everything the person typed and what it stood over, for when the change is refused), `enter`, `tab`, `erase` (return true if you did it yourself, such as taking away a bullet), `copied`, `paste`, `undo`, `redo`, `pointOf`, `onScreen`, `scroller`, `reveal`, `begins` (hold the paragraph here), `lost`, `changed` (draw again). `write` and `enter` give back where the caret goes, or undefined when refused.
3. `new Writer(host, spot)`, `new WritingPointer(writer)`. In your ref function: `writer.begin(lifetime)`. On the canvas: `onMouseDown={pointer.down}`. Over it, in the same box that scrolls: `<WritingField writer={writer} says="Text of the slide" mayWrite={canEdit} />`, and `<OtherCarets carets={...} />`.

What you must do:

- **The draft.** Typed letters wait in `writer.draft` for a short pause, then come as one `write`. So one word is one step to undo and one message. Until then lay out and draw `withDraft(saved, draft)` for `draft.block`. `WrittenText.textOf` gives the saved text, and all places and frames count in the text as drawn. Draw a line under `draft.composing`.
- **Draw** in your own frame: `writer.over` with `framesOf`, then call `writer.drawn()` last. It moves the caret and the field.
- **Before any other change** of yours, and before you close the box, call `writer.settle()`.
- **After any change of the file**, call `writer.fileChanged()`. The choice then moves with the text, and letters that are being typed stay.
- From components read with `usePart(writer.followers, 'state', () => ...)`.

Own keys come first through `onKeys` of `WritingField` (return true when you took it). `writer.choose(anchor, head)` chooses, `writer.write(text)` replaces what is chosen.
