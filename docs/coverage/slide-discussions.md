# SL-52 Slide discussions

A commenter can already start a thread on a slide, a shape or a table cell, reply, resolve and reopen it, and the comment panel lists threads in the order of the slides. A thread is bound to permanent IDs. This unit proves that it stays with its object, and adds two things that were missing: a thread on part of a text, and threads that follow merged table cells.

## Movement

A thread on a shape keeps its ID, replies, authors and state when the shape is moved, renamed, reordered, grouped, regrouped or ungrouped, and when its slide moves. Its place always uses the current address. A thread on a deleted shape or slide stays in the list as a place that was deleted, accepts replies, and is never attached to another object of the same name. Undo of the deletion returns it to the shape.

When cells are merged, a thread on a covered cell moves to the cell that stays, as links and sources do. Splitting them later leaves the thread on the first cell. Deleting the row or column of a thread's cell leaves it as a deleted place. Undo restores both.

## Text

Address words of a shape or cell in quotes after its address, such as Slide 1/Title 1 "Revenue". The same words later in the text take a number, such as "Revenue" 2. Refuse words that are not there. The thread keeps the words with its shape. While they are in the text the place shows them, also after the shape or the paragraph moves. When the words are changed or deleted, the thread remains on the shape, and undo returns it to the words. The request for the threads of a shape includes the threads on its words and cells.

In the editor, a comment that is written while words are selected belongs to those words. The panel shows the words and leads to the shape.

Only comments take quoted words. Other commands keep refusing such an address. Threads live in our own part of the file. Native PowerPoint comments are kept in the file and are not converted here.
