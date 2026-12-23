# SL-50 Timed playback

SL-38 covers the saved time and transition of each slide. This unit adds the settings of the whole show and keeps playback in step with timing edits.

## Saved show settings

Save whether the show repeats, and which slides it has, with one deck command, setShow. Use the native show properties of the presentation, so that PowerPoint reads the same loop and range. A range names the first and last slide number, counted with hidden slides, as PowerPoint does. Adding, deleting or moving slides keeps these numbers. A range that runs past the last slide ends there. If no slide in the range is visible, show every visible slide. Refuse a range that is reversed, runs past the deck or has no visible slide when it is set, and change nothing. null returns to every slide. A change of one setting keeps the other and every imported show property that this command does not own, such as kiosk mode and the pen colour. Undo restores the file as it was, also when the deck had no show properties before.

The deck outline says when a show repeats or has a range. The Format panel has both settings for editors.

## Playback

Ordinary full-screen playback and the presenter use only the slides of the range. The presenter starts at the selected slide if it is in the range, otherwise at the first slide of it. When the show repeats, going on from the last slide in full screen leads to the first one, on time or by hand. Without it the show ends as before. The presenter keeps choosing between Play timings and Loop visible slides in the private console.

The presenter reads slide times from the current deck. A time that is set or removed during a show counts from the next time its slide starts to play. A slide that is already counting down keeps the time it started with. Pause keeps the remaining time, resume uses it once, and manual navigation cancels it. No playback writes to the file.

A viewer receives the deck without show properties, so the saved loop and range apply to people who can edit. The custom shows, kiosk mode and the "use timings" switch of PowerPoint are kept in the file but do not change playback here.
