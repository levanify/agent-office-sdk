import { formField } from '../edits/forms/form-field.ts'
import { fill } from '../edits/forms/fill.ts'
import { bates } from '../edits/pages/bates.ts'
import { watermark } from '../edits/pages/watermark.ts'
import { pageFurniture } from '../edits/pages/page-furniture.ts'
import { pageBoxes } from '../edits/pages/page-boxes.ts'
import { editText } from '../edits/text/edit-text.ts'
import { replaceText } from '../edits/text/replace-text.ts'
import { defineType } from '@office/core'
import { SetBookmarks } from '../model/outline.ts'
import { SetLinkTarget } from '../model/links.ts'
import { replyAnnotation } from '../edits/markup/reply-annotation.ts'
import { reviewAnnotation } from '../edits/markup/review-annotation.ts'
import { ink } from '../edits/markup/ink.ts'
import { stamp } from '../edits/markup/stamp.ts'
import { highlight } from '../edits/markup/highlight.ts'
import { underline } from '../edits/markup/underline.ts'
import { strike } from '../edits/markup/strike.ts'
import { removeAnnotation } from '../edits/markup/remove-annotation.ts'
import { imageCrop } from '../edits/images/image-crop.ts'
import { imageOrder } from '../edits/images/image-order.ts'
import { insertImage } from '../edits/images/insert-image.ts'
import { setImageBounds } from '../edits/images/set-image-bounds.ts'
import { setTextBox } from '../edits/text/set-text-box.ts'
import { setTextStyle } from '../edits/text/set-text-style.ts'
import { setTextBounds } from '../edits/text/set-text-bounds.ts'
import { rotatePages } from '../edits/pages/rotate-pages.ts'
import { deletePages } from '../edits/pages/delete-pages.ts'
import { movePages } from '../edits/pages/move-pages.ts'
import { restorePages } from '../edits/undo/restore-pages.ts'
import { setPdfLink } from '../edits/links/set-pdf-link.ts'
import { insertPage } from '../edits/pages/insert-page.ts'
import { setBookmarks, firstOutline } from '../edits/collaboration/set-bookmarks.ts'
import { linkExample, setLinkTarget } from '../edits/collaboration/set-link-target.ts'
import { setLayer } from '../edits/layers/set-layer.ts'
import { imageRotation } from '../edits/images/image-rotation.ts'
export {
  editPageText,
  addPageText,
  replacePageText,
  addPagePicture,
  editPagePictures,
  replyAnnotation,
  reviewAnnotation,
  ink,
  stamp,
  highlight,
  underline,
  strike,
  removeAnnotation,
  imageCrop,
  imageOrder,
  insertImage,
  setImageBounds,
  setTextBox,
  setTextStyle,
  setTextBounds,
  editText,
  replaceText,
  pageBoxes,
  pageFurniture,
  watermark,
  formField,
  fill,
  bates,
  rotatePages,
  deletePages,
  movePages,
  restorePages,
  setPdfLink,
  insertPage,
  setBookmarks,
  setLinkTarget,
  setLayer,
  imageRotation,
}
import { editPageText } from '../edits/content/edit-page-text.ts'
import { addPageText } from '../edits/content/add-page-text.ts'
import { replacePageText } from '../edits/content/replace-page-text.ts'
import { addPagePicture } from '../edits/content/add-page-picture.ts'
import { editPagePictures } from '../edits/content/edit-page-pictures.ts'
import { openManifest, pageManifest, type PdfDocument } from '../model/pdf-document.ts'
export const pdfCommands = Object.freeze([
  replyAnnotation,
  reviewAnnotation,
  ink,
  stamp,
  highlight,
  underline,
  strike,
  removeAnnotation,
  imageCrop,
  imageOrder,
  imageRotation,
  insertImage,
  setImageBounds,
  insertPage,
  setBookmarks,
  setLinkTarget,
  setPdfLink,
  setLayer,
  setTextBox,
  setTextStyle,
  setTextBounds,
  editText,
  replaceText,
  pageBoxes,
  pageFurniture,
  watermark,
  formField,
  fill,
  bates,
  rotatePages,
  movePages,
  deletePages,
  editPageText,
  addPageText,
  replacePageText,
  addPagePicture,
  editPagePictures,
])
export const pdfEngine = defineType<PdfDocument, PdfDocument>()({
  name: 'pdf',
  edits: pdfCommands,
  inverses: [restorePages],
  empty: () => {
    throw Error('Open an uploaded PDF')
  },
  open: openManifest,
  save: (reader) => pageManifest(reader.count, reader.hasFields),
  overlaps: (_, a, b) => a === b,
  settle: () => undefined,
  putResults: () => undefined,
})
export const pdfOperations = Object.freeze({
  name: 'pdf',
  edits: Object.freeze([
    replyAnnotation,
    reviewAnnotation,
    ink,
    stamp,
    highlight,
    underline,
    strike,
    removeAnnotation,
    imageCrop,
    imageOrder,
    imageRotation,
    insertImage,
    setImageBounds,
    insertPage,
    setPdfLink,
    setLayer,
    setTextBox,
    setTextStyle,
    setTextBounds,
    editText,
    replaceText,
    pageBoxes,
    pageFurniture,
    watermark,
    formField,
    fill,
    bates,
    rotatePages,
    movePages,
    deletePages,
    editPageText,
    addPageText,
    replacePageText,
    addPagePicture,
    editPagePictures,
    Object.freeze({
      name: setBookmarks.name,
      role: setBookmarks.role,
      version: setBookmarks.version,
      says: setBookmarks.says,
      refuses: setBookmarks.refuses,
      input: SetBookmarks,
      example: firstOutline,
    }),
    Object.freeze({
      name: setLinkTarget.name,
      role: setLinkTarget.role,
      version: setLinkTarget.version,
      says: setLinkTarget.says,
      refuses: setLinkTarget.refuses,
      input: SetLinkTarget,
      example: linkExample,
    }),
  ]),
})
