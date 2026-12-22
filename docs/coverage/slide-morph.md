# SL-40 Object morph

Set the transition of the arriving slide with deck.setSlide and transition morph. Match visible objects on the preceding slide and arriving slide, using persistent identity or a nonempty unique name on both sides. Include explicit names prefixed with !!. Keep matches one to one. Never use list position or assume coincident drawing numbers identify the same object. Duplicate names, incompatible geometry, missing origins and objects without a match must fade. A hidden object must not become a visible match. On targeted reads, identify the previous shape and the basis for the match, or expose a fade with a null source. Do not reveal hidden names through matches.

During a full-screen transition interpolate compatible placement, size and orientation using the slide's speed. Crossfade unmatched objects. The starting and ending frames must agree with the ordinary slide drawings. Do not animate under reduced motion. Moving to another slide must cancel all outstanding frames. Playback must not edit either slide.

Follow Microsoft's [slide transition extensions](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/22ebe6b5-2ade-43d9-977a-98fa194725c2) and [Morph element](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/68d26d78-f7f5-47ab-835d-4e6c82ff39f0). Store the [byObject option](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/22e711ee-35a7-42cb-b87c-1c277ec11070), with a standard fallback for readers that do not support it. Keep a previously selected fallback or use fade when none is available. Preserve fallback choice when changing timing. Use [PowerPoint object naming](https://support.microsoft.com/en-gb/powerpoint/morph-transition-tips-and-tricks) to guide deliberate pairs. Other native Morph options and independent Office validation remain separate.

## Engine and client checks

Both cases failed at ba811ae8. The command refused the new transition before 4ade3666. After the change the exported slide retained its wipe fallback through timing edits. Its absent fallback became fade. The deck reopened with an explicit match or a fade for ambiguous names, incompatible shapes and hidden or missing sources. A viewer copy rebuilds the static object choice from the permitted fallback after filtering. Nine suites passed with 217 cases and 1,266 assertions.

The public typed client inspects the same pair after undo, redo, export and reopening. Installed client, HTTP and MCP trials inspect the same origin, deny viewer writes, refuse outsiders and stale revisions, and retry without creating a second change. Engine and client checks leave independent PowerPoint playback and file return open.

## Slide show checks

At 8466dfbf the slide panel had no Morph objects choice. The red rectangle and its link never reached the middle. At f88c0253 the two browser trials passed. The saved control reopened with the selected transition. Both rendered pixels and the interactive link traversed the center. Reduced motion went directly to the destination. The stored revision did not change during playback. The focused runs passed 11 cases with 87 assertions and 10 cases with 78 assertions, with overlap between the runs. Both disposable hosts were cleaned up.

## Directed matches

A caller may supply matches to deck.setSlide with transition morph. Each entry selects one whole visible object on the previous slide and one compatible object on the arriving slide. Both addresses include their slide or use stable object IDs. The field renameBoth is an explicit request to change both native object names to the supplied !! name. This deliberate pair takes priority over automatic identity matches. Setting Morph without matches keeps all names untouched.

The slide panel offers origin and destination choices and shows that both objects will be renamed. Do not accept a blank label, repeated target, duplicate name, collision, invisible source, wrong slide, incompatible geometry or simultaneous layout change. Reject the entire edit if any pair fails. Keep drawing numbers, IDs, links and descriptions. Undo and redo both names and the transition together. Keep named matches on export and reopening.

## Directed match checks

Two cases failed at e9d63d65. Existing invalid list refusals continued to work. At 308abef9 the two pairs reopened with stable drawing targets and navigation. Undo restored names and redo restored the matches. Hidden and incompatible objects, overlapping targets, duplicate names and invalid combinations stayed unchanged. The ten focused suites passed with 220 cases and 1,303 assertions.

The browser had no Match objects controls at 03f8c2f9. At 0bde51c65 the panel selected two existing objects and assigned a single shared name. Its saved result reopened without affecting another match. Ten tests passed with 83 assertions. Three additional client cases passed with 73 assertions, covering typed explicit pairs, discovery, invalid lists, retry, inspection and undo. Disposable hosts cleaned up. Direct PowerPoint validation, the combined development checks and release gates remain open.
