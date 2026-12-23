# SL-35 Embedded objects

An imported object already survives an edit and shows the picture that Office saved with it. This unit lets a person or an agent put a Word, Excel or PowerPoint file on a slide, see what an object holds, replace it, and get its file back. Nothing on this path opens, runs or interprets the content of the file.

## Insert and replace

setObject at a slide takes an uploaded file and puts it on the slide as a native embedded object. Accept XLSX, DOCX and PPTX packages. Refuse macro-enabled files, templates, encrypted files, older binary files, other archives and damaged files, and change nothing. Keep the bytes exactly as they were uploaded.

An object needs a picture, because a computer without the application shows only that. Take an uploaded PNG, JPEG, GIF or BMP as the preview. Without one, show a plain document icon and mark the object as shown by its icon. Never draw a preview from guessed content.

setObject at an existing object replaces its file, its preview or both. The object keeps its ID, name, description, frame, group, order, animations, links and comments. The old preview does not describe a new file, so a new file without a new preview takes the icon. An older binary object can be replaced by a modern file. Refuse a shape that is not an object, and refuse an object that is a link to an outside file. Undo and redo restore the exact file and preview.

## Read and take out

Embedded file of Slide 1/Object 1 on an object read gives its kind, size, preview and whether it is embedded or linked. Give no outside path. The bytes are in the editable Office download. In the editor a person can save a copy of the embedded file, change it in an application that they chose and put it back. The SDK starts no application.

A viewer, and a clean copy, get the picture without the embedded file, its size or its kind. This is the rule that imported objects already follow. A download at a selected role must never leak the package.

## Verification

Embed one file of each kind through the engine, save, reopen and compare the bytes, content type, relationship, program name, preview and frame. Replace each kind by another, also inside a group. Undo and redo. Check refusals with unchanged bytes. Compare the installed SDK, HTTP and MCP for an editor, a viewer and another organisation, with a retry of the same change. In a browser, embed a file, save it, compare the bytes, put a changed file back and check that a viewer sees only the picture.

Opening the saved deck in PowerPoint, activating the object there and taking back its changed content are native checks and remain open.
