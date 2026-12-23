[Wiki Home](Home)

Set your scope up the same way the baseline was taken.

---

When you select a baseline image in the component information window, CRT can push the
oscilloscope settings stored with that image to your connected oscilloscope - the time base, the
volts per division and the trigger level. The idea is that your own oscilloscope is then set up
exactly like the one that captured the baseline, so what you see on your screen can be compared
directly with the image on screen.

The setup of your oscilloscope is done automatically as you click through the images, so you do not need to dial in the
settings by hand for every pin you probe.

## Enabling it

* Check `Enable network connected oscilloscope tab` on the "Configuration" tab (it is on by default).
* Go to the "Oscilloscope" tab, pick your scope's vendor and series or model, type its address, and
  press **Connect to oscilloscope**. Your scope is not in the list? See "My scope is not listed" at
  the end of this page.
* Click a component that has an oscilloscope baseline, and select one of its images.
* In the component information window, make sure `Synchronize oscilloscope` is checked. It is on by
  default, but it is only available while CRT is actually connected to the oscilloscope.

Each time you select an image, the settings for that image are sent to the oscilloscope. The values
being sent are also shown on the image itself, as the `T/DIV`, `V/DIV` and `T:` labels.

## What is synchronized

The values are the baseline's own, as the board's data holds them - the fields of an oscilloscope
baseline in the component's pane on the "Contribute" tab. A field left empty is left as the
oscilloscope has it:

| Field           | Meaning       |
| --------------- | ------------- |
| `T/DIV`         | Time base     |
| `V/DIV`         | Volts/div     |
| `Trigger level` | Trigger level |

Only the values that are actually filled in are sent - an image with just a `T/DIV` value will only
have its time base synchronized, and the rest of your oscilloscope settings are left alone. An image
with none of the three, or with no pin number, is ignored entirely.

Nothing else is touched. CRT does not change your channel, probe attenuation, trigger source or
trigger slope - you have to set those up yourself.

## How the values are matched

Values are written as a number followed by a unit, using a period as the decimal separator. The
unit is required, and its capitals do not matter:

* Time: `ns`, `us` (or `µs`), `ms`, `s` - for example `500ns`, `20us`, `1ms`
* Voltage: `uV` (or `µV`), `mV`, `V` - for example `500mV`, `2V`, `1.5V`

Your scope is only set to a step it has - the time and volts per division steps of your scope's model
(for a model of your own, under **Edit my model** on the "Oscilloscope" tab):

* A `T/DIV` value your scope does not have is set to the nearest one it has: a baseline measured at
  `20us` sets a scope that goes from `10us` to `25us` to `25us`. **Communication log** on the
  "Oscilloscope" tab says so.
* A `V/DIV` value your scope does not have is skipped, and **Communication log** says
  `Could not map image VOLTS/DIV value [...] to a supported oscilloscope value`.
* The trigger level is sent as written.

## Good to know

* Selecting the same image again does not resend anything. The commands are only sent when the
  values, the image or the oscilloscope actually change.
* Everything that is sent - and everything that could not be mapped - is written to **Communication
  log** on the "Oscilloscope" tab, so that is the place to look when a baseline does not seem to
  synchronize. **Clear log** empties it, so that only what comes next is there.
* Synchronizing works well together with the virtual oscilloscope: let the image set the starting
  point, then press **Capture into collection** in the component information window and fine-tune the
  time base or trigger level from the keyboard there - see
  [Controlling oscilloscope with keyboard](Controlling-oscilloscope-with-keyboard). The component
  information window itself takes no keys for your scope.
* A pin's deep capture, replayed in the component information window in place of its picture, sets your
  scope as you turn it while `Synchronize oscilloscope` is checked: the time base, the volts per
  division and the trigger level - and what it triggers on and where 0V stands only once **Test deep
  capture** has passed on your scope's model (see [Deep capture](#deep-capture) below).

## My scope is not listed

The **SCPI commands** a scope takes vary a lot - even between models of one vendor - so CRT knows only
the models people have added. To add yours:

1. On the "Oscilloscope" tab, choose the model most like yours (often one of the same vendor) and
   press **My scope is not listed**. It opens as a tab of its own on the right, beside **Test
   results**, **Communication log** and **Collections**.
2. Give your model its vendor and name, and press **Create model**. It is a copy of the one you
   started from, kept in a file of your own that the data check never puts back. **Edit my model**
   opens it again later, in the same place.
3. **Let an AI assistant help**, the panel over the editor: press **Copy a request for my AI** and paste
   it into ChatGPT, Claude, Gemini or another - it points the AI at
   [Oscilloscope model](Oscilloscope-model), whose last section tells it how to find your scope's
   commands, and lists every value your model has now. See
   [Let an AI assistant help](Oscilloscope-model#let-an-ai-assistant-help).
4. Connect to your scope, then go through the commands with your scope's programming manual open.
   **Learn more** beside each value opens its part of [Oscilloscope model](Oscilloscope-model), which
   says what it is, what CRT uses it for and Rigol's command as an example.
   **Try it** beside each command sends it and shows the scope's answer under it; a box is saved as
   you leave it. While CRT waits for the answer the line under the box counts down the seconds left.
   The command's box is framed green when the scope took it and red when it did not. A scope that
   does not answer at all loses its connection - and if that was the **Identify** command, which
   connecting sends, automatic connecting pauses until you correct it and press
   **Connect to oscilloscope**, so the scope is not sent it again every few seconds.
5. **Run full test suite** tries every command in turn. **Test results** shows each step as it ends -
   what was sent, what the scope answered, passed or failed - and frames the box of every command
   that failed red in **Edit my model**. **Copy results** copies the steps, to paste into your AI
   assistant or the "Feedback" tab.
6. **Submit this model for everybody**, the panel at the bottom, sends it to the administrator with
   its **Submit** button, who publishes it for everybody. You are mailed either way.

Your scope needs a network (LAN) port that takes SCPI commands - not every scope has one. A port
that only works with the scope maker's own PC software, or a scope with only USB, cannot be used.

## Deep capture

A **deep capture** reads the scope's whole memory - a million points or more - instead of its screen. It
can be replayed, zoomed in on and triggered differently afterwards, with no scope connected - in the
component information window, where a pin's deep capture is replayed in place of its picture, and with
**Open in virtual oscilloscope** on its baseline on the "Contribute" tab. It is offered in the virtual
oscilloscope, under **Capture as** - for a new baseline, from **Capture from oscilloscope pin-by-pin** on
the "Contribute" tab, and for a collection of captures, from **Capture into collection** in the component
information window.

CRT has to know a few things of your scope for it - its memory depths, how many points it sends at a
time, how fast it samples - and every command a deep capture sends, from reading the memory to setting
each setting back as it found it. They are the **Deep capture** part of your model, the second, under
the commands most scopes need; [Oscilloscope model](Oscilloscope-model) explains each.

Choosing your scope's maker under **How CRT reads its points** - Rigol, Keysight, Rohde & Schwarz or
Siglent, in seven ways between them - writes that maker's commands into every empty box, so such a
scope needs only its values. When everything is filled in, put the probe on a pin that changes and
press **Test deep capture** on the "Oscilloscope" tab. It tries it all, and measures how many
divisions your screen spans and how fast your scope sends its points - nothing you have to type. A
deep capture is offered only once it has passed on the model as it is; change a value, and it asks to
be tested again.

**Every model CRT lists comes with all of it filled in**, taken from the makers' programming manuals:
Rigol's DS1000Z, MSO1000Z, DS2000A, MSO2000A, DHO800, DHO900, DHO1000, DHO4000 and MHO900, Keysight's
InfiniiVision 2000 X, 6000 X and 6000L, Rohde & Schwarz's RTA4000 and MXO 4, and Siglent's twenty
series. **Only Rigol's DS2000A has been tried on a real scope.** All the others have run only against
a scope simulated in software, so **Test deep capture** is where to start on any of them: it says
which step, if any, your scope does differently, and **Copy results** copies its steps - paste them
into the "Feedback" tab with your scope's name, whether it passed or failed, and everybody with that
scope is helped.

What is good to know before you try one of them:

* **Rigol's DHO and MHO series**: CRT can set the scope to trigger on an edge only, not on a pulse yet
  - a replay can still be triggered on a pulse afterwards.
* **Keysight**: the scope picks its memory depth by itself, and sends its memory only with its time
  mode and its acquire mode on "Normal". The 6000L has no command to force a trigger, so a pin that
  never crosses the trigger level is captured only with the trigger on "Auto".
* **Rohde & Schwarz**: set the scope to one acquisition a single ("Nx Single" 1) and its time
  reference to the middle of the screen. While CRT's live screen of an MXO 4 is open, the scope's own
  screen shows a short record - CRT sets it back afterwards.
* **Siglent**: CRT's live screen reads every n-th point, so a very narrow spike may not show on it - a
  deep capture has every point. **CRT cannot connect to an SDS1000CML+, SDS1000DL+, SDS1000X or
  SDS2000X**, by Siglent's own list of what each series' network port takes: they speak only VXI-11,
  which CRT does not. The SDS1000X+ and SDS1000CNL+ are not on that list, so trying is the only way to
  know. The SDS1000X-E series, the SDS1202X-E included, takes commands there, and so do the newer
  series, by their programming manual.

[Oscilloscope model](Oscilloscope-model#how-crt-reads-its-points) says more of each.
