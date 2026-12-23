# SL-65 Movies of a deck

A person can present a deck and rehearse its times, but cannot hand the show to somebody as a movie. This unit writes the timed show as an MP4 file in the browser. Nothing leaves the computer and no new package is used. The browser's own encoders write H.264 video and AAC sound.

## What the movie shows

The movie has the slides of the saved show in order, once. Skipped slides are left out. A saved range applies and a saved repeat does not. A slide lasts for its saved time. Without one it lasts for the chosen number of seconds, and longer when its transition, builds or automatic media need more. Transitions, builds, morphs and the background are painted by the code that presents the slide, so the movie looks like the show.

Frames are computed, not recorded from the screen. Frame n shows the show at exactly n divided by the frame rate, however long the computer needs for it. The same deck and settings always give the same number of frames.

Automatic audio and video clips start with their slide, with their saved trim and fades, and stop with their slide. A sound encoder writes a short silence first, and its length differs between browsers. Measure it with one click before each movie and mark it in the file, so that the sound is within 15 milliseconds of the picture. A clip or motion path that waits for a click stays still, because nobody clicks in a movie. The panel says so before the movie is made. A deck without automatic sound gets a movie without a sound track. When the browser cannot read a sound, the movie is not made and the panel says why.

## Settings and limits

Choose 720 or 1080 lines, 24, 30 or 60 frames a second and 1 to 60 seconds for slides without a time. A movie can last 30 minutes. Refuse a longer one before any work. Stop with a plain message when the file would be larger than 1 GB. Painting uses one copy of the deck from the moment the movie was asked for, so an edit by a coauthor during the work cannot appear in the middle. Show progress, and stop at once when the person cancels, closes the panel or leaves the file. A browser without these encoders gets a plain message and no file. Only editors can make a movie, because other roles do not receive the clips.

Making a movie changes nothing in the deck, its history or its saved position.

## Verification

Check the plan of slides, times and sounds without a browser. Check the file with our own reader of imported movies, which was written before this unit and refuses broken movies. In Chrome make a short timed show with two different slides, a build, a transition and an audio clip in the middle, and compare the length, the number of frames, the moment where the sound starts, the picture before and after the change of slide, and the final frame with the final state of the deck. Cancel once. Make one without sound. Compare the deck revision before and after.

An agent cannot ask for a movie over HTTP, MCP or the installed SDK, because the server has no encoder and will not get one in this version. The panel says that a movie is made in the browser and that an agent cannot make one. Playback in QuickTime and PowerPoint and a comparison with a movie from PowerPoint are native checks and remain open.
