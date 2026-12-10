# Observed output from the fictional example

The original file has two slides at 10 × 7.5 inches. The adapted file has two slides at 13.3333 × 7.5 inches. It uses two distinct layouts from the imported target master. The stored chart values are 2 mm and 4 mm. Both speaker notes and all original visible slide text remain. The source illustration preserves its 600:260 aspect ratio in its new box.

In PowerPoint 16.0, both exported pages showed the actual target footer and its logo. The 16:9 PDF pages measured 960 × 540 pt. Each 108 DPI preview measured 1440 × 810 pixels. The report verified 14 imported template bodies, 44 unchanged starting package members, and the actual reopened object placements. Template relationships and layout identifiers were remapped to avoid conflicts.

Passing the current output through `examples/review.json` and its matching layout report found both slide titles in their intended text rectangles at about 44 pt, both footers at about 11 pt, and the second category label at 18 pt. The export review also reopened both native speaker notes and confirmed the retained chart and source picture on their intended pages. These are checks of the fictional inputs. The review flags unmeasurable PDF text for visual inspection when the renderer emits outlines.

The fixture's starting content placeholder uses index 1. The supplied target layout uses index 7 for the sole available placeholder of the same type. The adapter reports a unique-type match, and the basic export command carries both source locators from the adaptation report into the corresponding rendered pages. An explicit field in the plan resolves layouts with multiple eligible placeholders.
