[Wiki Home](Home)

Every value of an oscilloscope model, what CRT uses it for and how to find it for your scope.

---

CRT talks to an oscilloscope over the network with **SCPI commands** - short lines of text such as
`:TIMebase:SCALe?`. The commands differ from maker to maker, and often from one series to the next, so
CRT knows none of them by itself: every command it sends is a value of the model you picked on the
"Oscilloscope" tab. A model of your own is made and changed under **My scope is not listed** and
**Edit my model** - each opens a tab of its own on the right, beside **Test results**, **Communication
log** and **Collections** (see [Synchronize oscilloscope](Synchronize-oscilloscope)) - and each value
there has a **Learn more** that opens its section of this page.

**Are you an AI assistant helping somebody with this page?** Read
[Instructions for AI assistants](#instructions-for-ai-assistants) at the end of it first.

The examples on this page are the commands of Rigol's DS2000A series (the DS2202A, DS2072A and their
siblings), from Rigol's "DS2000A Programming Guide". Rigol's DS1000Z and MSO series take nearly all of
the same ones. Another maker's scope takes other commands, but the same things are asked - look the
example up in your scope's programming manual, and you will usually find its own way of saying it
under a heading of the same name (acquire, trigger, timebase, channel, waveform, measure, system).
For a Keysight, Rohde & Schwarz or Siglent scope you need not start from nothing: choosing its maker
under [How CRT reads its points](#how-crt-reads-its-points) writes that maker's commands into every
empty box, and over the commands of any other maker.

## Let an AI assistant help

Finding forty commands in a programming manual of several hundred pages is slow work - and exactly
what an AI assistant such as ChatGPT, Claude or Gemini is good at. Over **Edit my model** stands a
panel saying so:

1. Press **Copy a request for my AI** and paste it into your AI assistant. The request names your
   scope, lists every value your model has now - an empty one said so - and asks the AI to read this
   page first. You can also just give the AI this page's address and the name of your scope.
2. If the AI cannot open web pages, give it the page as plain text instead:
   `https://raw.githubusercontent.com/wiki/HovKlan-DH/Classic-Repair-Toolbox/Oscilloscope-model.md` -
   or download your scope's programming manual (a PDF from the maker's website) and give it that too.
   With the manual in hand an AI is far more often right.
3. Type what the AI answers into the boxes, one at a time, and press **Try it** beside each. An AI can
   be wrong, or know another model of your scope's series - the scope's answer is what counts. A box
   framed green was taken, one framed red was not: tell the AI what the scope answered, and it can
   suggest another way to write it.
4. Run **Run full test suite**, and - for a deep capture - **Test deep capture** with the probe on a
   pin that changes. **Test results** shows each step, and a box whose command failed is framed red in
   **Edit my model**. Copy the results with **Copy results** and paste them into the AI if something
   failed.

When everything passes, press **Submit** under **Edit my model**, so everybody with your scope gets it.

## How to fill in a model

* **One command, one box.** Type it as the manual writes it. Capitals do not matter to most scopes:
  `:TIMebase:SCALe?` and `:TIM:SCAL?` are the same command - the capitals in the manual are the
  shortest form it takes.
* **A command that ends in `?` asks**, and the scope answers. Any other command tells the scope to
  do something, and the scope answers nothing.
* **`{0}` is where CRT puts a value**, such as the volts of a trigger level. Without `{0}` CRT puts
  the value at the end, after a space.
* **Several commands in one box are separated by `;`**, each starting with `:` or `*`. CRT sends them
  one at a time, so a scope that takes only one command a line takes them too. A box that asks may
  hold several questions the same way, where a scope says one thing in more than one answer - such as
  Keysight's **Trigger state**, `:OPERegister:CONDition?;:TER?;:TRIGger:SWEep?`. CRT asks each on its
  own and reads the answers together.
* **An empty box is a command your scope does not have.** CRT then does without what needs it, and
  says so where it matters - a deep capture is offered only once every command it cannot do without
  is filled in, and **Test deep capture** has passed.
* **Try it** beside a command sends it and shows the scope's answer under it - and every command
  sent in **Communication log**, whose **Clear log** empties it before a test you want to follow.
  The box is framed green when the scope took it and red when it did not. Trying a command never
  leaves your scope changed: a command that sets something sets the value the scope already has, or
  is set back as CRT found it afterwards.
* **Run full test suite** and **Test deep capture** show each step in **Test results** - what was
  sent, what the scope answered, passed or failed - and frame the box of every command that failed red
  in **Edit my model**.
* **Choosing your scope's maker** under **How CRT reads its points** writes that maker's commands into
  every empty box - and into every box that holds another maker's command, such as those a similar model
  came with. A command you typed is kept. A model of your own that was already read as Rigol DS before
  CRT 4.1 got Rigol's written in once, as CRT started.

## Oscilloscope

The values most scopes need, and the first part of **Edit my model**: what the numpad keys,
synchronizing a baseline and a screen capture send, with **Run full test suite** at its foot. A scope
these work on is a scope CRT can use - the second part, **Deep capture**, is only for reading its whole
memory.

### Settings

#### Network port

The network (LAN) port your scope takes SCPI commands on - a number from 1 to 65535. Rigol's scopes
use **5555**; many others use 5025 (Siglent, Keysight, Rohde & Schwarz) or 4000 (Tektronix). It is
usually shown in the scope's own utility or I/O menu next to its IP address, and named in the
programming manual's chapter on remote control ("socket" or "raw TCP").

A port that only works with the maker's own PC software is no SCPI port. A scope with only USB
cannot be used.

#### Wait between commands

How long CRT waits between two commands it sends, such as `100ms`. Empty is `250ms`, which suits most
scopes. A scope that misses commands sent quickly after each other - its screen does not follow the
numpad, or **Try it** often says the scope did not answer - needs a longer wait.

### Commands

#### Identify

Asks the scope who it is. CRT sends it as it connects, and a scope that answers is connected. It is
the same on every SCPI scope: `*IDN?`. The answer names the maker, the model, the serial number and
the firmware, such as `RIGOL TECHNOLOGIES,DS2202A,DS2D1234567890,00.03.06` - CRT shows it with the
serial number hidden, here and in its log.

If this command gets no answer, automatic connecting pauses until you correct it and press
**Connect to oscilloscope**, so the scope is not sent it again and again.

#### Last error

Asks for the oldest error the scope has kept. Rigol: `:SYSTem:ERRor?` - on most scopes
`:SYSTem:ERRor?` or `:SYST:ERR?`. The answer is a number, a comma and words: `0,"No error"`, or such
as `-113,"Undefined header"` for a command the scope does not know.

CRT asks it after every command that changes something - after **Finished** - to know whether the
scope took the command. A number other than 0 means it did not.

#### Finished

Asks whether the scope has finished the commands sent before - `*OPC?` on every SCPI scope. It answers
`1` once it has. CRT asks it after every command that changes something, so that the next command is
not sent to a scope still busy with the last.

#### Clear statistics

Clears the scope's measurement statistics. Rigol: `:MEASure:STATistic:RESet`. CRT sends it for the
numpad's `.` key (see [Controlling oscilloscope with keyboard](Controlling-oscilloscope-with-keyboard)).

#### Trigger state

Asks whether the scope runs, waits for a trigger, has triggered or has stopped. Rigol:
`:TRIGger:STATus?`, which answers `TD` (triggered), `WAIT`, `RUN`, `AUTO` or `STOP` - CRT reads these
words.

Another maker says it another way, which CRT reads by the way chosen under **How CRT reads its
points**: Siglent answers the word its screen shows (`Trig'd`, `Ready`, `Auto`, `Stop` - to
`:TRIGger:STATus?`, or `SAMPLE_STATUS?` on the older series), and Keysight and Rohde & Schwarz have no
such word, so their box holds several questions, such as Keysight's
`:OPERegister:CONDition?;:TER?;:TRIGger:SWEep?` - whether it runs, whether a trigger came, and
whether it triggers by itself.

A deep capture asks it to know when the memory has been filled and the scope has stopped, and CRT
asks it to know whether your scope was running, so that it is left running - or stopped - as it was
found.

#### Stop

Stops the scope - the screen stays as it is. Rigol: `:STOP`. A deep capture stops the scope before it
reads the memory.

#### Single

Captures once, at the next trigger, then stops. Rigol: `:SINGle`. CRT sends it for the numpad's `*`
key, and a deep capture sends it to capture the pin.

#### Run

Starts the scope capturing again. Rigol: `:RUN`. CRT sends it for the numpad's `/` key, and to leave a
scope running after a deep capture when it was running before. It must also end a single capture: on
Siglent's newer series, where that is a trigger mode, it is `:TRIGger:MODE AUTO`.

#### Trigger mode

Asks what kind of trigger the scope uses. Rigol: `:TRIGger:MODE?`, which answers `EDGE`, `PULS`
(pulse width), `RUNT` and so on. CRT reads `EDGE` and `PULS` - the two kinds it can set - and the live
oscilloscope screen of a deep capture shows the kind your scope has.

#### Read trigger level

Asks the edge trigger's level, in volts. Rigol: `:TRIGger:EDGe:LEVel?`, answering such as
`1.500000e+00`. CRT reads it for the numpad's Up and Down keys, to step from where the level is.

#### Set trigger level

Sets the edge trigger's level - `{0}` where the volts go. Rigol: `:TRIGger:EDGe:LEVel {0}`. Sent for
the numpad's Up and Down keys, when an oscilloscope baseline is synchronized to your scope, and when
the trigger marker is dragged on the live screen. **Try it** sets the level your scope already has.

#### Read time per division

Asks the time per division, in seconds. Rigol: `:TIMebase:SCALe?`, answering such as `1.000000e-03`
(1ms). CRT reads it for the numpad's `+` and `-` keys, and a deep capture reads it to know what the
screen showed.

#### Set time per division

Sets the time per division - `{0}` where the seconds go. Rigol: `:TIMebase:SCALe {0}`. Sent for the
numpad's `+` and `-` keys, when a baseline is synchronized to your scope, and when the live screen is
zoomed with the mouse wheel. **Try it** sets the time your scope already has.

#### Read volts per division

Asks channel 1's volts per division. Rigol: `:CHANnel1:SCALe?`, answering such as `2.000000e+00`. CRT
reads it for the numpad's `1` and `2` keys, and the live screen and a deep capture read it to draw their
grid as your scope's.

#### Set volts per division

Sets channel 1's volts per division - `{0}` where the volts go. Rigol: `:CHANnel1:SCALe {0}`. As **Set
time per division**, for the volts.

#### Screen picture

Fetches what the screen shows, as a picture. Rigol: `:DISPLAY:DATA?`, which answers a block of bytes
starting with `#` - a BMP picture on the DS2000A. Siglent's scopes answer the picture itself, with
nothing before it, which CRT takes too. CRT asks it to capture a screen into an oscilloscope baseline or
a collection, and **Try it** says what kind of picture came back.

Never add a format after it on a Rigol DS2000A (such as `:DISPLAY:DATA? PNG`): its network port then
stops answering until the scope is switched off and on again.

### Steps

#### Time per division steps

Every time per division your scope offers, separated by commas, each with its unit: `ns`, `us`, `ms` or
`s` - such as `5ns,10ns,20ns,50ns,100ns,200ns,500ns,1us,2us,5us,...,50s`. Most scopes go in 1-2-5 steps;
the first and last are in the scope's data sheet.

The numpad's `+` and `-` keys step through them, and synchronizing a baseline sets your scope only to a
time on this list - the nearest when the baseline was taken with another scope.

#### Volts per division steps

Every volts per division your scope offers, separated by commas, each with its unit: `uV`, `mV` or `V` -
such as `1mV,2mV,5mV,10mV,...,10V`. A step without its unit is passed over. With a 10x probe the scope
shows ten times as much; write what the scope offers with the probe you use. The numpad's `1` and `2`
keys step through them.

## Deep capture

A **deep capture** reads the scope's whole memory - a million points or more - instead of its screen. It
can be replayed, zoomed in on and triggered differently afterwards, with no scope connected. It is
offered in the virtual oscilloscope - opened by **Capture from oscilloscope pin-by-pin** on the
"Contribute" tab, and by **Capture into collection** in the component information window for a
collection of captures - once every value below and every command it cannot do without
are filled in - and **Test deep capture** on the "Oscilloscope" tab has passed on the model as it is.

**Test deep capture** needs the probe on a pin that changes. It tries every command, reads a part of
the memory, and MEASURES two things no value has to say: how many divisions the screen spans from left
to right, and how fast your scope sends its points. What it measured is kept for the model on this
computer, and a deep capture uses it - to know the time the screen's points span, and to pick a smaller
memory depth where reading 1.4M points would take too long. Change a value of the model, and it asks to
be tested again before a deep capture is offered.

### Values

What CRT needs to know of your scope's memory and screen.

#### How CRT reads its points

Whose way of answering CRT reads your scope by. Every command CRT SENDS is a value of the model, but
how a scope ANSWERS - its trigger's state, its points' scale, the points themselves - differs from
maker to maker, and CRT reads it one maker's way at a time. It knows seven:

| Choose | For |
|---|---|
| **Rigol DS** | Rigol's DS and MSO series |
| **Rigol DHO** | Rigol's DHO and MHO series - DHO800, DHO900, DHO1000, DHO4000 and MHO900 |
| **Keysight InfiniiVision** | Keysight's (Agilent's) InfiniiVision 2000 X and 6000 X series, and the older 6000 series |
| **Rohde & Schwarz RTA** | Rohde & Schwarz's RTA4000, and the RTM3000 and RTB2000 with the same commands |
| **Rohde & Schwarz MXO** | Rohde & Schwarz's MXO 4 |
| **Siglent** | Siglent's series whose commands start with `:` - SDS800X HD, SDS1000X HD, SDS2000X HD, SDS2000X Plus, SDS3000X HD, SDS5000X, SDS6000 Pro, SDS6000A, SDS6000L, SDS7000A, SHS800X and SHS1000X |
| **Siglent older series** | Siglent's SDS1000X, SDS1000X+, SDS1000X-E, SDS2000X, SDS1000CML+, SDS1000CNL+ and SDS1000DL+ - commands such as `TRIG_MODE?` and `C1:VOLT_DIV?` |

Choosing one writes that maker's commands into every empty command box, and over those of another maker
- a command you typed is kept. **Try it** asks the scope its points' scale (**Read waveform scale**) and
says whether CRT can read it.

**Only "Rigol DS" has been tried on a real scope** (a DS2202A). The other six are written from the
makers' programming manuals and have only run against a scope simulated in software. So **Test deep
capture** on your own scope is what proves them - and whether it passes or fails, what **Copy results**
copies, pasted into the "Feedback" tab with your scope's name, helps everybody who has that scope.

What is different on each, and good to know before you try it:

* **Rigol DHO**: the scope says its memory depth in a way it does not take back (`1.0000E+05`), so CRT
  writes it as plain digits. On "Auto" it says the depth it picked, never "Auto": CRT puts "Auto" back
  when the depth it found is neither on Rigol's lists nor under **Memory depths** - when it is, the
  scope is left on that depth, and CRT says so: set it to "Auto" again if it was. CRT can set it to
  trigger on an edge only, not on a pulse yet.
* **Keysight InfiniiVision**: the scope picks its memory depth by itself, so CRT sets none - it asks
  the scope to send a number of points, and **Memory depths** are the numbers it may ask for. The whole
  memory comes in one answer, and only with the scope's time mode on "Normal" (the main time base) and
  its acquire mode on "Normal". The older 6000 series has no command to force a trigger.
* **Rohde & Schwarz RTA**: the whole memory comes in one answer. A capture sets the record length and
  puts back what it found, "Automatic" too. Set "Nx Single" to 1 on the scope, and its time reference
  to the middle of the screen.
* **Rohde & Schwarz MXO**: the scope has no "screen's points" to ask for, so CRT keeps its record short
  while its live screen is open - your scope's own screen then shows that short record - and puts the
  record length back afterwards. Set the acquisition to "Sample", one acquisition a single, and the
  time reference to the middle.
* **Siglent** and **Siglent older series**: the live screen reads every n-th point of the record, so a
  spike narrower than that is not seen on CRT's live screen - a deep capture has every point. The
  series of more than 8 bits (the HD series, SDS6000 Pro, SDS6000A and SDS7000A) must send two bytes a
  point, as their manual says, and the SDS2000X Plus when it is set to 10 bits: CRT asks these and the
  SDS6000L for two, and reads them as one. The older series send their whole memory in one answer. The
  SDS1000CML+, CNL+ and DL+ have no command for the memory depth: leave **Read memory depth** and **Set
  memory depth** empty, and CRT takes what the scope holds.

A scope of another maker, or one of these makers' scopes that answers in none of these ways, needs a
change in CRT itself - write which scope you have in the "Feedback" tab.

#### Memory depths

Every memory depth your scope offers with one channel on, separated by commas - such as
`14k,140k,1.4M,14M` on the DS2000A (`56M` too with its memory option). They are the choices of the
scope's acquire menu, all but "Auto". A deep capture uses 1.4M points on a pin where your scope has
them - fewer where reading them would take too long.

**Try it** sets each depth in turn, reads it back, then puts back the one your scope had - and says
which it did not take. On a Rigol the depth can be changed only while the scope runs, so CRT starts it
and stops it again when it was stopped.

On a scope that picks its depth by itself (Keysight's, and Siglent's SDS1000CML+, CNL+ and DL+) no
depth is set: list how many points CRT may ask for, or what the scope holds - such as `100k,1M` on a
Keysight 2000 X, `20k,40k` on an SDS1000CML+ - and **Try it** only says so.

#### Y-axis divisions

How many divisions the screen has from top to bottom. Empty is `8`, as most scopes have; some have
`10`. Count them on its screen. CRT draws its own screen with as many, so a replay looks like your
scope's.

#### Fastest sample rate

How many points a second the scope takes at its fastest, with one channel on - `2GSa/s` on the
DS2000A. It is usually printed on the scope's front, and in its data sheet. CRT works out from it how
long a capture's memory takes to fill.

**Try it** reads the sample rate the scope has now (**Read sample rate**). That is the fastest only
at the shortest time per division, with only channel 1 on.

#### Points a read

The most points the scope sends in one answer - `250k` on Rigol's DS and MSO series, in the byte
format. It is in the programming manual, at the waveform reader's start and stop or its data command.
CRT reads a deep capture's memory in parts this large. A smaller number works too, only slower.

### Trigger commands

Forcing a trigger, what a deep capture triggers on, and on which channel. **Run full test suite** tries
**Force trigger** and the trigger types too, and puts the trigger back as it found it.

#### Force trigger

Triggers at once, whatever the pin does. Rigol: `:TFORce`. A deep capture sends it for a pin whose
level never crosses the trigger level - a supply pin, or one that is stuck - so the capture does not
wait for ever. Empty: CRT does without it.

#### Read trigger edge

Asks which edge the edge trigger is on. Rigol: `:TRIGger:EDGe:SLOPe?`, answering `POS` (rising), `NEG`
(falling) or `RFAL` (either). CRT reads it so the trigger can be put back as it was found.

#### Trigger on a rising edge

Sets the trigger to a rising edge. Rigol, two commands: `:TRIGger:MODE EDGE;:TRIGger:EDGe:SLOPe
POSitive` - first the kind of trigger, then the edge. CRT sends it when "Rising" is picked as the
**Trigger type** on the live oscilloscope screen.

**Try it**, and **Run full test suite**, read what your scope triggers on first, send this, then put
the trigger back as it was. If CRT cannot read the trigger in a way it can set again - another kind of
trigger, or either edge - it sends nothing and says so.

On Siglent's older series this command names the channel as well (`SR,C1`). There CRT sends it only when
the trigger looks at channel 1 already, as it could not set it back to another.

#### Trigger on a falling edge

Sets the trigger to a falling edge. Rigol: `:TRIGger:MODE EDGE;:TRIGger:EDGe:SLOPe NEGative`. As
**Trigger on a rising edge**, for "Falling".

#### Read pulse trigger

Asks which pulse the pulse trigger looks for. Rigol: `:TRIGger:PULSe:WHEN?`, answering `PGR` (a high
pulse longer than a width), `PLES` (a high pulse shorter than a width), `NGR` (a low pulse longer than
a width) or `NLES` (a low pulse shorter than a width) - CRT reads these four.

#### Read pulse width (longer than)

Asks the width a pulse must be longer than, in seconds. Rigol: `:TRIGger:PULSe:LWIDth?`, answering
such as `1.000000e-06`. CRT reads it to put the trigger back as found, and **Try it** of a pulse trigger
uses the width your scope has.

Siglent's older series say a width only while they trigger on a pulse. Set the scope to trigger on one
before you try the pulse triggers there - **Run full test suite** passes them over otherwise.

#### Read pulse width (shorter than)

Asks the width a pulse must be shorter than, in seconds. Rigol: `:TRIGger:PULSe:UWIDth?`. As **Read
pulse width (longer than)**.

#### Trigger on a high pulse longer than

Sets the trigger to a high pulse longer than a width - `{0}` where the seconds go. Rigol, three
commands: `:TRIGger:MODE PULSe;:TRIGger:PULSe:WHEN PGReater;:TRIGger:PULSe:LWIDth {0}`. CRT sends it
when "Pulse" is picked as the **Trigger type** on the live oscilloscope screen, with a high pulse and
"longer than". A pulse trigger triggers at the pulse's END - a high pulse's falling edge.

The pulse commands are Rigol's programming guide's; they have not yet been tried on a DS2202A.

#### Trigger on a high pulse shorter than

Sets the trigger to a high pulse shorter than a width. Rigol: `:TRIGger:MODE PULSe;:TRIGger:PULSe:WHEN
PLESs;:TRIGger:PULSe:UWIDth {0}`. As **Trigger on a high pulse longer than**.

#### Trigger on a low pulse longer than

Sets the trigger to a low pulse longer than a width. Rigol: `:TRIGger:MODE PULSe;:TRIGger:PULSe:WHEN
NGReater;:TRIGger:PULSe:LWIDth {0}`. As **Trigger on a high pulse longer than**.

#### Trigger on a low pulse shorter than

Sets the trigger to a low pulse shorter than a width. Rigol: `:TRIGger:MODE PULSe;:TRIGger:PULSe:WHEN
NLESs;:TRIGger:PULSe:UWIDth {0}`. As **Trigger on a high pulse longer than**.

#### Read pulse trigger level

Asks the pulse trigger's level, in volts. Rigol: `:TRIGger:PULSe:LEVel?`. Many scopes keep one level
for each kind of trigger; while a pulse trigger is set, the live screen's trigger level is this one.
Empty: the live screen shows no trigger level while a pulse trigger is set.

#### Set pulse trigger level

Sets the pulse trigger's level - `{0}` where the volts go. Rigol: `:TRIGger:PULSe:LEVel {0}`. As **Set
trigger level**, while a pulse trigger is set.

#### Read edge trigger channel

Asks which channel the edge trigger looks at. Rigol: `:TRIGger:EDGe:SOURce?`, answering such as
`CHAN1`. A deep capture measures on channel 1, so it reads this to know whether the trigger has to be
moved there.

#### Edge trigger on channel 1

Sets the edge trigger to look at channel 1. Rigol: `:TRIGger:EDGe:SOURce CHANnel1`. The live
oscilloscope screen sends it after setting an edge trigger. **Try it** sends it only when the trigger
looks at channel 1 already - there is no command to set it back to another channel, so trying it
elsewhere would change your scope.

#### Read pulse trigger channel

Asks which channel the pulse trigger looks at. Rigol: `:TRIGger:PULSe:SOURce?`. As **Read edge trigger
channel**, for a pulse trigger.

#### Pulse trigger on channel 1

Sets the pulse trigger to look at channel 1. Rigol: `:TRIGger:PULSe:SOURce CHANnel1`. As **Edge
trigger on channel 1**, for a pulse trigger.

### Capture commands

The commands that read the scope's memory. A deep capture changes several of the scope's settings to read
its memory - the waveform reader's channel, mode, format and range, the memory depth, the trigger's
sweep - and sets each back as it found it when it is done, so every one of those has a command that
reads it and one that sets it back. A **set back** command has `{0}` where the scope's own answer goes:
CRT reads the setting, and later sends exactly what the scope answered.

**Try it** of a set back command reads the setting and sets what the scope answered, so nothing
changes. **Try it** of a command setting the waveform reader to what a capture reads (such as
**Waveform from the memory**) reads the setting, sends the command, reads it again to show what it
became, and sets it back as found. Where the scope cannot be asked which points it sends (Rohde &
Schwarz RTA), CRT sets it to the screen's points afterwards, and says so.

The examples below are of Rigol's DS and MSO series. With another way chosen under **How CRT reads its
points** the boxes are filled with that maker's commands, and a few of them then hold something else -
which is as it should be:

| Value | What the box holds on another scope |
|---|---|
| **Set memory depth** | Rohde & Schwarz: `ACQuire:POINts{0}`, with no space before `{0}` - CRT writes a number of points there, or what sets the automatic record length back. Siglent: the depth as the word of its menu (`100k`, `1.4M`), which CRT writes. Keysight: empty - the scope picks its depth by itself. |
| **Read memory depth** | Rohde & Schwarz: two questions - whether the record length is automatic, and its points. |
| **Read channel 1 offset**, **Set channel 1 offset** | Rohde & Schwarz: the offset, the position and the volts per division are asked, and the position is set to 0 with the offset. Keysight and Rohde & Schwarz count the offset the other way round from Rigol, which CRT turns. |
| **Read waveform mode**, **Set waveform mode** | Siglent: how far the record is thinned (`:WAVeform:INTerval`), on the older series the waveform reader's whole setup (`WAVEFORM_SETUP`). |
| **Waveform from the screen** | Siglent: `:WAVeform:STARt 0;:WAVeform:POINt 0` - from the first point, and 0 points, which is all of them. |
| **Waveform from the memory** | Keysight: `:WAVeform:POINts:MODE RAW;:WAVeform:POINts {0}` - `{0}` is how many points CRT asks the scope to send. Rigol DHO: `:WAVeform:MODE RAW;:WAVeform:STARt 1;:WAVeform:STOP {0}` - all of the memory, as many points as its depth. Siglent: `:WAVeform:STARt 0;:WAVeform:POINt 0;:WAVeform:INTerval 1` - all of the points, none left out. |
| **Waveform as bytes** | Siglent: `:WAVeform:WIDTh WORD`, two bytes a point - which its series of more than 8 bits must be asked for, and one of 8 bits takes too. Rohde & Schwarz MXO: `FORMat:DATA REAL,32;:FORMat:BORDer LSBFirst` - that scope sends each point as its volts. CRT turns both into a byte a point. |
| **Read waveform start**, **Set waveform start**, **Read waveform stop**, **Set waveform stop** | Siglent: the first point, counted from 0, and HOW MANY points. Keysight: only the "stop", which is how many points are sent. Empty on a scope that sends its memory whole, or takes the part with the question. |
| **Read waveform scale** | Rohde & Schwarz RTA: five questions. Siglent older series: six ordinary questions, which CRT works the scale out from. Siglent: one question, answered by a block of bytes. |
| **Read waveform points** | Siglent older series: `C1:WAVEFORM? DAT2` - what is asked for stands after the `?`. |
| **Read counter channel**, **Read counter frequency** | Empty: only Rigol's counter is read. |

#### Read memory depth

Asks how many points the memory holds now. Rigol: `:ACQuire:MDEPth?`, answering a number of points,
or `AUTO` when the scope picks the depth by itself.

#### Set memory depth

Sets how many points the memory holds - `{0}` where the points go. Rigol: `:ACQuire:MDEPth {0}`. A deep
capture sets the depth it captures with, then sets back what the scope had.

#### Read sample rate

Asks how many points a second the scope takes now. Rigol: `:ACQuire:SRATe?`, answering such as
`2.000000e+09`. A deep capture reads it to know the time between two of its points.

#### Read trigger sweep

Asks the trigger's sweep - automatic, normal or single. Rigol: `:TRIGger:SWEep?`, answering `AUTO`,
`NORM` or `SING`. **Single** switches many scopes' sweep to single, so CRT reads it first.

#### Set trigger sweep

Sets the trigger's sweep back as it was found - `{0}` where the scope's own answer goes. Rigol:
`:TRIGger:SWEep {0}`.

#### Read time offset

Asks how far the screen's middle is from the trigger, in seconds. Rigol: `:TIMebase:OFFSet?`. CRT reads
it to place the trigger on its own screen.

#### Read whether channel 1 is on

Asks whether channel 1 is switched on. Rigol: `:CHANnel1:DISPlay?`, answering `1` or `0` (some scopes
`ON` or `OFF` - CRT reads both). A deep capture measures on channel 1, and says so when it is off.

#### Read channel 1 offset

Asks how far channel 1's 0 V is moved up or down the screen, in volts. Rigol: `:CHANnel1:OFFSet?`. CRT
reads it to draw the 0 V marker where your scope has it.

#### Set channel 1 offset

Moves channel 1's 0 V - `{0}` where the volts go. Rigol: `:CHANnel1:OFFSet {0}`. Sent when the 0 V
marker is moved on the live screen, and as an automatic run starts. Empty: the 0 V position is not
moved on your scope.

#### Read channel 1 coupling

Asks channel 1's coupling. Rigol: `:CHANnel1:COUPling?`, answering `DC`, `AC` or `GND`. A deep capture
keeps it with its recording. Empty: CRT does without.

#### Read waveform channel

Asks which channel the waveform reader sends. Rigol: `:WAVeform:SOURce?`, answering such as `CHAN1`.

#### Set waveform channel

Sets the waveform reader's channel back as it was found - `{0}` where the scope's own answer goes.
Rigol: `:WAVeform:SOURce {0}`.

#### Waveform from channel 1

Sets the waveform reader to channel 1. Rigol: `:WAVeform:SOURce CHANnel1`.

#### Read waveform mode

Asks whether the waveform reader sends the screen's points or the memory's. Rigol: `:WAVeform:MODE?`,
answering `NORM` (the screen's), `MAX` or `RAW` (the memory's).

#### Set waveform mode

Sets the waveform reader's mode back as it was found. Rigol: `:WAVeform:MODE {0}`.

#### Waveform from the screen

Sets the waveform reader to the screen's points. Rigol: `:WAVeform:MODE NORMal`. The live screen reads
your scope's screen this way, many times a second.

#### Waveform from the memory

Sets the waveform reader to the memory's points. Rigol: `:WAVeform:MODE RAW`. A deep capture reads the
memory this way, once the scope has stopped.

#### Read waveform format

Asks how the waveform reader sends each point. Rigol: `:WAVeform:FORMat?`, answering `WORD`, `BYTE` or
`ASC`.

#### Set waveform format

Sets the waveform reader's format back as it was found. Rigol: `:WAVeform:FORMat {0}`.

#### Waveform as bytes

Sets the waveform reader to send a byte a point. Rigol: `:WAVeform:FORMat BYTE`. A byte a point is the
fastest to send, and on a scope of 8 bits it holds all the scope measured.

A scope of more than 8 bits may have to send two bytes a point: Siglent's manual says so, and theirs is
`:WAVeform:WIDTh WORD`. Do not change that one back to bytes. CRT asks the scope which of the two it
sends, and keeps one byte of each point.

#### Read waveform start

Asks the first point the waveform reader sends. Rigol: `:WAVeform:STARt?`, answering such as `1`.

#### Set waveform start

Sets the first point the waveform reader sends - `{0}` where the point goes. Rigol: `:WAVeform:STARt
{0}`. A deep capture reads the memory in parts of **Points a read**: points 1 to 250000, then 250001 to
500000, and so on - and sets back the range it found.

#### Read waveform stop

Asks the last point the waveform reader sends. Rigol: `:WAVeform:STOP?`.

#### Set waveform stop

Sets the last point the waveform reader sends - `{0}` where the point goes. Rigol: `:WAVeform:STOP {0}`.
As **Set waveform start**.

#### Read waveform scale

Asks the time and volts of the waveform reader's points. Rigol: `:WAVeform:PREamble?`, answering ten
numbers separated by commas - the format, the mode, how many points, a count, the time between two
points, the time of the first, a reference, and the volts of one step, the middle and a reference -
such as `0,2,1400000,1,5.000000e-10,-3.500000e-04,0,4.000000e-02,-76,127`. **Try it** says how many
points it reads.

#### Read waveform points

Asks for the waveform reader's points. Rigol: `:WAVeform:DATA?`, which answers a block of bytes
starting with `#`, a byte a point. **Try it** says how many points came back.

#### Read counter channel

Asks which channel the scope's frequency counter counts. Rigol: `:MEASure:COUNter:SOURce?`, answering
such as `CHAN1`, or `OFF`. Empty: CRT does without.

#### Read counter frequency

Asks the frequency the counter counts. Rigol: `:MEASure:COUNter:VALue?`, answering such as
`9.852580e+05` (985.258 kHz). When the counter counts channel 1 and its frequency agrees with what CRT
worked out of a capture, CRT says the counter's - a scope's counter is more exact than anything worked
out of its points. Empty: CRT does without.

## Instructions for AI assistants

This section is written for you, an AI assistant asked to help somebody fill in their oscilloscope's
model in Classic Repair Toolbox (CRT). The person is most likely a hobbyist repairing an old home
computer, not an engineer who knows SCPI. Do the hard part - finding the commands - and explain in
plain words.

### Your task

The person gives you their scope's name, and usually a request CRT made: every value of the model as
it is now, under CRT's names, in two parts, "Oscilloscope:" and "Deep capture:". Every value has a
section of its own on this page, under the same name, saying what CRT does with it and how Rigol's
DS2000A writes it.

For every value, find what THIS person's oscilloscope takes, and answer with a list in the same order,
under the same names. For each value give:

* **the value to type**, exactly in the format its section describes - nothing around it, no quotes;
* **where it comes from** - the manual and its chapter or page, or "taken from the <series> manual";
* **how sure you are**: *certain* (read in this scope's own programming manual), *likely* (the same
  command in a sibling series' manual, or the maker's usual pattern) or *guess*.

Keep a value already filled in when it is right for this scope, and say so. End with the values the
person should try first with **Try it** - your guesses - and the ones you left empty and why.

### Find the right manual first

* Ask for the exact model, as on the front panel or in the answer to `*IDN?`, and whether it has a
  network (LAN) port. A scope with only USB cannot be used by CRT - say so at once.
* The commands are in the maker's **programming manual** or **programming guide** ("Programmer's
  Manual", "SCPI Command Reference", "Remote Control Manual") - not in the user's guide. Commands differ
  between one series and the next of the same maker, so use the guide of THIS series. If you cannot
  read it, ask the person to download it from the maker's website and give it to you.
* When you only find a sibling series' guide, say so for every value you take from it.

### How each value is written

* **A command box holds one command as the manual writes it**, short or long form - capitals do not
  matter to most scopes. A command that asks ends in `?`.
* **Several commands in one box are separated by `;`**, each starting with `:` or `*` - such as a
  trigger type, which first sets the kind of trigger, then its edge or pulse. CRT sends each on its
  own. Siglent's older series are the exception: their commands start with neither (`TRIG_MODE AUTO`),
  so two that set something are written `TRIG_SELECT EDGE,SR,C1;C1:TRIG_SLOPE POS` and sent as that
  one line, as their manual writes them, while several QUESTIONS in a box are asked one at a time.
* **`{0}` is where CRT puts a value**: volts, seconds or points for a command that sets one.
* **A "Set ..." command paired with a "Read ..." command sets back what the read answered**, word for
  word - so it must take that answer as its argument. Check that the manual's set command accepts the
  very words the read returns (`AUTO`, `NORM`, `CHAN1`, `BYTE` ...). The exceptions are the values CRT
  writes the scope's own way: the memory depth of a Rigol DHO (which says `1.0000E+05` and is set by
  `100000`), of Siglent and of Rohde & Schwarz, and channel 1's offset on Keysight and Rohde & Schwarz.
  A filled-in command for one of those is right though it does not take the answer as it was said.
* **Everything is on channel 1.** CRT measures on channel 1 only; never another channel.
* **An empty box is a command the scope does not have.** It is much better than a wrong one: CRT does
  without it, or says what it needs. Never invent a command the manual does not have.
* **Lists** (time per division steps, volts per division steps, memory depths) are separated by commas,
  smallest first, each with its unit: `ns`, `us`, `ms`, `s`; `mV`, `V`; points as `14k`, `1.4M`.
* **Network port** is a number; **Wait between commands** a time such as `250ms`.

### Where each value is in a programming manual

The manuals group their commands by subsystem; the names below are Rigol's, and most makers use the
same or similar ones.

| CRT's values | Where to look |
|---|---|
| Identify, Finished | IEEE 488.2 common commands - `*IDN?`, `*OPC?` on every SCPI scope |
| Last error | the SYSTem subsystem - `:SYSTem:ERRor?` or `:SYSTem:ERRor:NEXT?` |
| Stop, Single, Run, Force trigger | the root or "basic" commands - `:STOP`, `:SINGle`, `:RUN`, `:TFORce` |
| Trigger state, Trigger mode, trigger level, edge, pulse, trigger sweep, trigger channel | the TRIGger subsystem |
| Read and set time per division, time offset | TIMebase |
| Read and set volts per division, channel 1 on, offset, coupling | CHANnel1 |
| Screen picture | DISPlay (its data or screen dump command), or HARDcopy |
| Clear statistics, counter | MEASure (statistics, counter) - some scopes have a COUNter subsystem |
| Memory depth, sample rate | ACQuire |
| Waveform channel, mode, format, start, stop, scale, points | WAVeform |
| Time and volts per division steps, fastest sample rate, memory depths | the data sheet, or the front panel's choices |

### The deep capture values

A deep capture is for those who want it - the "Oscilloscope" part alone is a scope CRT can use.

* **How CRT reads its points**: CRT sends only the model's commands, but it READS a scope's answers
  one maker's way at a time, and knows seven - the table under
  [How CRT reads its points](#how-crt-reads-its-points) says which series each is for. Pick the one
  whose series the scope belongs to. Choosing it in CRT writes that maker's commands into every empty
  box, so tell the person to choose it FIRST, and then check each filled-in command against this
  scope's own manual - a series can differ from the one the commands were taken from. Keep the SHAPE
  of what was filled in: where a box holds several questions (a trigger state asked in three
  registers, a scale asked in five or six questions) CRT reads their answers in that order, and where
  a set command has `{0}` right after its name with no space (`ACQuire:POINts{0}`), CRT writes the
  space itself. Only "Rigol DS" has been tried on a real scope; say so for the others, and that
  **Test deep capture** is their proof.
* **A scope of none of those series**: compare its manual with Rigol's way - the waveform scale as ten
  numbers (**Read waveform scale**), the trigger state as `TD`, `WAIT`, `RUN`, `AUTO` or `STOP`, a
  channel as `CHAN1`, a pulse trigger as `PGR`, `PLES`, `NGR` or `NLES`, and the points as a block
  starting with `#`, a byte a point - and with the manuals of the other series in that table, as scopes
  often share their commands across series. If its answers are one of those ways, that way can be chosen. If
  not, say clearly that a deep capture is not possible for this scope yet, fill in only the
  "Oscilloscope" part, and suggest writing the scope's name in CRT's "Feedback" tab.
* **Memory depths**: the acquire menu's depths with one channel on, all but "Auto".
* **Points a read**: the most points one waveform data answer holds in the byte format - in the
  waveform chapter, at its start and stop or data command.
* **Y-axis divisions**: count them on the scope's screen - 8 on most.
* **Do not look for the read speed or the divisions across the screen**: **Test deep capture** measures
  both on the scope itself.

### Checking it with the person

Nothing is right until the scope has said so.

1. Ask the person to connect to the scope in CRT and press **Try it** beside **Identify** first, then
   each command in turn, and tell you what came under it, or paste the **Communication log** (its
   **Clear log** empties it before a test). A box framed green was taken, red was not.
2. **Last error** answering a number other than 0, such as `-113,"Undefined header"`, means the scope
   did not know the command: check its spelling, the subsystem's name in this series, and whether it
   takes an argument.
3. A command that asks and gets no answer within 10 seconds is wrong or not for this scope. CRT then
   drops the connection and pauses connecting until the person presses **Connect to oscilloscope** -
   tell them to correct the box first.
4. Then **Run full test suite**, and **Test deep capture** with the probe on a pin that changes. Ask
   for what **Copy results** copies from **Test results**: every step, what was sent and answered,
   passed or failed. Suggest a correction for each that failed; its box is framed red in **Edit my
   model**.

### What never to suggest

* A command that resets the scope or erases or saves its settings or memory (`*RST`, a factory reset,
  saving or recalling a setup) - CRT puts every setting it changes back as it found it, and needs
  nothing else.
* An argument the manual does not document. On a Rigol DS2000A in particular never add a format after
  `:DISPLAY:DATA?` (such as `:DISPLAY:DATA? PNG`): its network port stops answering until the scope is
  switched off and on.
* A command for another channel than channel 1, or one that changes what the person measures with.

### When it is done

When **Run full test suite** - and **Test deep capture**, if wanted - pass, remind the person to press
**Submit** under **Edit my model**: it goes to CRT's administrator, who publishes it, and everybody
with the same scope gets it.
