[Wiki Home](Home)

Drive a connected scope from the keyboard in the virtual oscilloscope, while you capture.

---

CRT controls a network connected oscilloscope from the keyboard in **the virtual oscilloscope** - the
window every capture is taken in. It shows your scope's screen live, and what you captured once you
have. It opens from three places:

* **Capture into collection**, in the component information window (the popup that opens when you
  click a component), beside **Manage collection**: captures of the image shown, each added to the
  collection picked under **Collect captures into** - see
  [Capturing into a collection](#capturing-into-a-collection).
* **Capture new baseline**, in the component information window, beside **Edit component**: a new
  baseline for the board's data - see
  [Capturing a whole baseline pin by pin](#capturing-a-whole-baseline-pin-by-pin).
* **Capture from oscilloscope pin-by-pin**, on a component's "Oscilloscope baseline" page on the
  "Contribute" tab - the same.

The keys work only there: not on the "Oscilloscope" tab, and - since CRT 4.1 - not in the component
information window itself. Its **Synchronize oscilloscope** still sets your scope up as the baseline
shown was measured (see [Synchronize oscilloscope](Synchronize-oscilloscope)), so you can start from
there and fine-tune in the virtual oscilloscope.

To use it:

* Check `Enable network connected oscilloscope tab` on the "Configuration" tab (it is on by default).
* Go to the "Oscilloscope" tab, pick your scope's vendor and series or model, type its address, and
  press **Connect to oscilloscope**. The capture buttons are greyed out until CRT is connected.
* Make sure `NumLock` is on.

## The keys

* `Enter` captures.
* `Up` and `Down` adjust the trigger level, in steps of 0.25 V.
* Numpad `+` and `-` step the time per division (T/DIV) to the next of your scope model's steps.
* Numpad `1` and `2` set 1V or 2V per division (V/DIV) - only when those are among its volts per
  division steps.
* `Left` and `Right` go to the previous or next pin you checked - or any pin, with none checked - when
  you capture a baseline.
* With **Image capture**, numpad `.` clears the scope's statistics, `*` takes a single shot and `/` sets
  it running again.
* `Escape` closes the window.

The keys are listed along the foot of the window, with **Learn more** beside them, which opens this
page. In a text box only `Enter` and `Escape` are the window's.

## Image or deep capture

**Capture as**, at the top beside **Capture**, chooses what a capture is: an **Image capture**, a picture of the
scope's screen, or a **Deep capture** - the scope's whole memory, which can be replayed and zoomed in on
afterwards, also on a collection's shared page. A deep capture is offered once CRT knows the
[values it needs](Synchronize-oscilloscope#deep-capture) of your scope and **Test deep capture** has
passed on it. The choice stays as you left it.

Before you capture, the screen shows your scope live - on a scope with no deep capture values, the
picture an image capture takes. After a capture it shows what was captured: an image as the picture
it is, a deep capture replayed, so you can zoom and move it. Where the screen can be shown live, **Show
live** goes back to it.

In a replay the mouse wheel zooms in where the pointer is, a drag moves the trace with its trigger and its
times, as on a stopped scope, and a double-click puts the trigger back in the middle. On the live screen
the mouse wheel turns your scope's time per division, **Trigger type** at the top of the screen sets what
your scope triggers on - a rising edge, a falling edge or a pulse - and pointing at the screen shows what it
reads there. Hold `Shift` and drag across the screen, live or replayed, to select a part of its time: its
length is shown, and the readings under the screen are of that part alone. `Shift` and a click let go of
it.

## Capturing into a collection

Pick a collection under **Collect captures into** in the component information window - or
**New collection** - select the image of the pin you probe, and press **Capture into collection**. The
virtual oscilloscope opens on that pin. Every `Enter` adds a capture to the collection - capture as often
as you like; the very same screen twice is added once. A capture is kept with the pin, its settings as
read back from your scope, the component as the window shows it and your scope's name. With a deep
capture replayed, **Set view as thumbnail** makes the collection's picture of it show the view on the
screen.

The window shows no baseline beside the screen here - a capture for a collection is not the board's
data - and it closes when you show another component, or close the component information window.
**Manage collection** opens the collection, to name it, share it or delete it.

## Capturing a whole baseline pin by pin

**Capture from oscilloscope pin-by-pin** - the button on a component's "Oscilloscope baseline" page
on the "Contribute" tab, shown while the oscilloscope is connected - takes a new baseline of one pin or
of all of them. It works in two windows, which each remember their size and position:

* **Capture from oscilloscope pin-by-pin** is where you choose. It shows the component's case and every
  pin listed with its thumbnail. No pin is checked or selected when it opens: check the pins you want to
  measure with their checkboxes, on the case, or with the buttons over the list - **Pins with a
  baseline**, **Pins without a baseline**, **No pins** and **All pins** - which go to the first pin they
  check. Clicking a line or a thumbnail selects that pin without checking it. The window's title says
  whether the scope is connected.
* The selected pin's picture says whether it is a **Baseline image** or a **Baseline capture** (a deep
  capture). Point at a deep capture to replay it there, as its settings show it; click it to replay it in
  the virtual oscilloscope - any other picture opens larger. Under it you can change the baseline's
  **Signal name**, **Expected reading**, **Machine state**, **Note** and **Region** (on a board with
  regions), and for an image its **T/DIV**, **V/DIV** and **Trigger level** - a deep capture's are those of
  the view it is shown in. A change goes into your draft as you leave the box or press `Enter`.
* **Capture baseline for pin 4** - or **Capture baseline for 12 pins** - captures the pins you checked,
  or, with none checked, the pin selected. It opens the virtual oscilloscope, headed **Live view from
  oscilloscope**, or **Captured baseline** once the pin is captured, and beside it the pin's current and
  active baseline. `Enter` on the first window does what that button does.

Probe the pin shown and press `Enter` (or **Capture**): the scope's memory or screen, and how it is set,
are captured, and the capture is the pin's baseline in your draft at once - one step, which **Undo**
takes back. It stays on the screen so you can check it; any setting that changed says what it was.
Press `Enter` again to capture the pin once more. **Close capturing** or `Escape` closes the window.

**Capture again** on one baseline opens the windows on that pin and captures it there, and so does
**Capture new baseline** in the component information window for the baseline it shows.

Point at the baseline beside the screen to replay it there, or click it to replay it on the screen, where
you can zoom and move it like a capture and press **Set view as baseline** to have its picture show that
view; **Show live** goes back to your scope.

When you capture more than one pin, the probe alone is enough where the live screen is shown (a scope
with deep capture values): hold it on a pin until you hear two beeps, lift it, and the long beep says the
next pin is ready (the beeps are on Windows only - the window says the same in words). Each pin goes into
your draft as it is captured. It starts with the scope's **0V position** where the pin's previous baseline
had it, or at -3V. With **ENTER to start each capture** checked it waits for `Enter` on every pin, and
beeps only once the scope triggers. Without a live screen every pin waits for `Enter`. **Stop capturing**
stops it. However it ends, your scope's memory depth and the other settings a deep capture changes are put
back as they were found - also when the window or CRT is closed.

If your scope is not in the list, or does not work properly, make a model of your own: **My scope
is not listed** on the "Oscilloscope" tab - see
[Synchronize oscilloscope](Synchronize-oscilloscope#my-scope-is-not-listed). Fill in both lists of
steps as well as the commands: the stepping keys find the next value in those lists, and do nothing
when the scope's current value is not in them.
