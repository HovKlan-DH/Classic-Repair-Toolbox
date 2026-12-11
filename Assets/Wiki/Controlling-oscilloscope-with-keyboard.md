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
* **Capture new baseline for pin [15]**, in the component information window, beside **Edit component**:
  a new baseline of the pin shown for the board's data - see
  [Capturing a whole baseline pin by pin](#capturing-a-whole-baseline-pin-by-pin). Greyed out while the
  image shown is of no pin.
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
* `Up` and `Down` adjust the trigger level, in steps of 0.1 V.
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
* **Capture baseline for pin [4]** - or **Capture baseline for [12] pins** - captures the pins you checked,
  or, with none checked, the pin selected. It opens the virtual oscilloscope, headed **Live view from
  oscilloscope**, or **Captured - not set as baseline yet** once the pin is captured, and beside it the
  pin's current and active baseline. `Enter` on the first window does what that button does.

Probe the pin shown and press `Enter` (or **Capture**): the scope's memory or screen, and how it is set,
are captured. The capture stays on the screen so you can check it - zoom and move a deep capture to the
view you want - while your draft keeps the pin's baseline as it was, shown beside the screen. Press **Set
view as baseline** (**Set as baseline** for an image) to make it the pin's baseline in your draft - one
step, which **Undo** takes back. Press `Enter` again to capture the pin once more; the new capture takes
the place of the one waiting. **Close capturing** or `Escape` closes the window.

While a capture waits to be set, CRT stays on its component: picking another component, part, region or
"Table", closing the window, installing an update or quitting CRT asks first whether to set the captures
waiting as baselines, throw them away, or keep capturing. Showing another board, or discarding the draft,
throws them away. A **T/DIV**, **V/DIV** or **Trigger level** you change while a capture waits is the
capture's: an image capture takes it when you set it, and if you throw the capture away the baseline gets
its own settings back.

**Capture again** on one baseline opens the windows on that pin and captures it there.

**Capture new baseline for pin [15]** in the component information window opens the virtual oscilloscope
by itself, over the component information window, on the baseline it shows - beside the screen the
pin's current and active baseline, each capture waiting to be set as above. Close it and you are back in
the component information window, which then shows the pin's new baseline.

Point at the baseline beside the screen to replay it there, or click it to replay it on the screen, where
you can zoom and move it like a capture and press **Set view as baseline** to have its picture show that
view; **Show live** goes back to your scope.

**With no scope connected** - switched off, say - a deep capture can still be worked on: **Open in
virtual oscilloscope** on its baseline on the "Contribute" tab replays it in the virtual oscilloscope by
itself. Zoom and move it there and press **Set view as baseline**; only a new capture needs the scope.

In the component information window, the badge in the top right corner of a pin's picture says whether
it is a **Deep capture** or an **Image**. A deep capture whose recording is on your computer is replayed
where its picture stands. It starts paused, on the trace its picture shows: press **Play**, or click its
screen, to play it. Zoom and move it there; `Up` and `Down` set its trigger level, numpad `+` and `-`
its time per division. The mouse wheel zooms only on its screen - anywhere else on the left side of the
window it goes to the image before or after. Nothing there changes the board.

Every deep capture also comes with a small picture of its screen, which is always downloaded with the
board. So a deep capture whose recording is not on your computer - **Download oscilloscope recordings**
unchecked on the "Configuration" tab, or not downloaded yet - is still shown as it looks: its badge reads
**Deep capture - not downloaded**, and its screen stands where its picture is, with its settings and
readings, but nothing on it can be turned or replayed, as there is no more of it to show. Download its
recording to replay it.

With `Synchronize oscilloscope` checked, your scope follows the replay as you turn it: the time per
division, the volts per division and the trigger level always. What it triggers on and the **0V
position** follow only once **Test deep capture** has passed on your scope's model, as those are
commands of a deep capture. Moving the replay in time sets nothing - a scope has no such setting to
send.

When you capture more than one pin, the probe alone is enough where the live screen is shown (a scope
with deep capture values): hold it on a pin until you hear two beeps, lift it, and the long beep says the
next pin is ready (the beeps are on Windows only - the window says the same in words). Each capture waits
on its pin's line to be set as its baseline, as above. It starts with the scope's **0V position** where the
pin's previous baseline had it, or at -3V.

Going by the probe alone, CRT first sets the scope to the longest time per division at which it still
samples as fast as it can - 50us per division on a Rigol DS2202A - so a capture holds every detail when
you zoom in.

When you touch a pin, CRT reads the scope's live screen and decides from it how to capture the pin, on
the same touch:

* A clock or a busy line - an address or data line, say - is captured straight away at 50us per division,
  and that capture is kept: it shows the pin pulsing, and you can zoom in to all its detail.
* Any other pin gets a quick look first: CRT sets the scope to 20ms per division for about a second and
  reads its screen ("a quick look at 20ms a division first"). Hold the probe a second longer on such a
  pin. It is then captured once:
  * A steady pin (high or low) at 50us per division, for its detail.
  * A pin that does something now and then at the time per division that shows four or five repeats of
    it across the screen, with the trigger level halfway to where the signal goes ("captured at 5ms a
    division, as its live screen asks"). On a C64 a chip select's spikes or a control line pulled low at
    every keyboard scan are captured at 5ms per division, and a paddle line's ramp at 200us.

So nearly every pin is captured once. You hear three falling beeps and touch the same pin again only
when the quick look saw a single dip or spike on one of its screens and not on the next: CRT captures the
pin at 20ms to be on the safe side, and if that capture turns out steady, captures it again at 50us for
its detail.

A pin that reads past the top or the bottom of the scope's screen - a 12V supply pin at 1V per division -
would be captured as a flat line, as a scope cannot measure much past the edge of its screen. CRT sees
that on the live screen and raises the scope's volts per division first, on the same touch ("the pin
reads past the screen, so 2V a division first"), with 0V in the middle for a signal that goes below the
screen. The volts per division and the 0V position you had are put back once the pin is captured.

You do not set the scope for each pin: CRT picks how each capture is shown -
one repeat of the slowest pattern on the pin per division (a clock's period, a raster line, a bad line)
or, where the capture holds only a few repeats, all of it,
1V per division with 0V three divisions below the middle (-3V), and the trigger level in the middle of
the signal. Only a signal that does not fit gets more volts per division - 12V is shown at 2V per division
with 0V still three divisions down (-6V) - and only a signal swinging well below 0V, such as a 9V AC line,
gets 0V in the middle. You can change the view afterwards and press **Set view as baseline**.

Where CRT cannot take the quick look - your scope's model has no longer time per division than the one it
captures at - each pin is captured at once and CRT judges the capture instead. When that capture shows a
pattern longer than it holds, nothing of it goes into your draft: you hear three falling beeps, the window
asks you to touch the **same pin again**, and the scope is set for that one capture - at most twice a pin:

* With too few edges to tell the pattern by, to the longest time per division, at most 20ms, that still
  shows the shortest pulse the capture had. A C64's paddle line, emptied every half millisecond, and a
  control line pulled low for 39us sixty times a second are captured again at 20ms - the overall trend -
  and shown zoomed in to one repeat a division. Zoomed in further, such a capture shows less detail than
  one taken at that time per division.
* With a few more edges, to the time per division that shows one repeat of the pattern a division.
* Otherwise to ten times the time per division, at most 20ms.

A pin that sits at one level and now and then moves 0.5V or more away from it - pulled low, or a small
hump - counts as a pattern like this, not as a steady pin. A C64's keyboard lines, humping or dipping
sixty times a second, are captured again at 20ms and shown one keyboard scan a division. The trigger
level goes to the middle of the signal - for such a pin halfway between its noise and where it goes - so
it triggers even when your own trigger level was above or below all of it. Your own time per division
and trigger level are put back once the pin is captured.

With **Say the pins out loud** checked (it is, until you uncheck it), CRT says the next pin to probe -
"Pin 14" - in place of the long beep, also for the first pin. It says "Redo" and the pin when you must
touch the same pin again (the probe slipped, or the pattern was longer than the capture), and "Done" at
the end. The short beep and the two beeps stay, so your eyes can stay on the probe. Unchecked, you hear
the beeps alone. Like the beeps, the voice is on Windows only.

With **ENTER to start each capture** checked it waits for `Enter` on every pin, keeps the scope and the
view as you set them, and beeps only once the scope triggers. Without a live screen every pin waits for
`Enter`. **Stop capturing** stops it. However it ends, your scope's memory depth and the other settings a deep capture changes are put
back as they were found - also when the window or CRT is closed.

If your scope is not in the list, or does not work properly, make a model of your own: **My scope
is not listed** on the "Oscilloscope" tab - see
[Synchronize oscilloscope](Synchronize-oscilloscope#my-scope-is-not-listed). Fill in both lists of
steps as well as the commands: the stepping keys find the next value in those lists, and do nothing
when the scope's current value is not in them.
