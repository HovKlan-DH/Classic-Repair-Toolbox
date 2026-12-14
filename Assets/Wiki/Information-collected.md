[Wiki Home](Home)

What CRT sends home, and what it does not.

---

I want to be transparent here, and inform that I am gathering anonymous information about your setup: once a day the application does a "check-in" - when it is started, once its window has opened, and again on every later day it is left open - unless you turn it off (see [Turning it off](#turning-it-off) below). While it is open it looks every 15 minutes whether a new day has begun - the server's day, Danish time. While it is left open it sends nothing in the half hour either side of midnight, so a computer whose clock runs a little fast or slow is not counted on the wrong day (starting it then still checks in at once). A computer left on overnight checks in for the new day shortly after half past midnight, and one woken from sleep within 15 minutes of waking - or, woken round midnight, shortly after half past. It sends:

- CRT version
  - Ex. `CRT 3.0.0`
  - Used for knowing which versions are still in use
- Operating system and its version
  - Ex. `Windows` and `Microsoft Windows 10.0.19045`
  - Used for knowing if my rewrite to natively support Linux and macOS was worth it
- CPU architecture
  - Ex. `64-bit` or `ARM 64-bit`
  - Used for knowing which builds are worth making
- A random number, made new every day
  - Ex. `3f9c0a5e71b24d8e9a06c4f1d27b5e83`
  - Used for counting two computers on the same internet connection as two installations, not one. The server never stores it, and as it is new every day it cannot connect one day to the next. Your computer keeps it only until the server has answered, so a check-in sent again after a lost answer counts once

Nothing in it says who you are. The server stores it with the date and the country it came from, and nothing else - not your IP address, not the random number, and no user or installation ID.

The IP address the check-in arrives from is used for one thing only: looking up its country in a list of countries kept on the server itself ([IP to Country Lite](https://db-ip.com) by DB-IP), for pinning countries on a worldmap. The address is then forgotten - it is never stored, and never sent anywhere else.

Each installation is counted once a day: CRT checks in only once a day, and the server leaves out a second check-in with the same random number on the same day - one sent again because the first answer was lost. Older CRT versions check in at every launch and send no number, so for them the server leaves out a second check-in from the same IP address and the same setup on the same day. Either way it counts at most three installations from one IP address a day. To tell them apart the server remembers a scrambled value of each in its memory only, and forgets them all when the day is over.

Check-ins that reached the server before CRT 4.1 was released were stored with the IP address, and their country was asked of [ip-api.com](https://ip-api.com/), an outside service.

I am allowing myself to gather this data for me to build the [CRT Fun facts](https://classic-repair-toolbox.dk/funfacts/) page, which is some statistics on usage. As a developer, this is a personal motivational point to see countries using my application and of course one always hope for that "upwards trend usage"... which never happens 🤣 I find this limited data a fair amount to "pay" for using this application, taking in consideration for the effort being put in to this.

## Board views

CRT also counts which boards are being used. Every time a published board has been on screen for at least 10 seconds, that counts as one view of that board - every time, so going to another board and back counts again. A board that exists only as your own draft is never counted. It is turned off together with the check-in (below).

The views are collected on your computer and sent home in small batches, about a minute after they are counted. Without an internet connection they simply wait, and are sent the next time CRT can reach the server (views older than 30 days are dropped).

Each view sends:

- The board
  - Ex. `Commodore/C64/250407`
- When it was viewed
  - Ex. `2026-09-27 12:00:10` (UTC)
- The CRT version, operating system and CPU architecture
  - The same as the check-in above
- Whether CRT is downloading data from the BETA source
  - That is mostly maintainers checking their own work, so those views are kept apart in the statistics

When the views arrive, the server looks up which country your IP address belongs to, in the same list of countries on the server, and then forgets the IP address - it is not stored with the views, and not sent anywhere. There is no user or installation ID either, so the views cannot be connected to you. Each batch carries a random number of its own, kept apart from the views for 60 days, only so that a batch sent twice is counted once.

I use this for the [CRT Fun facts](https://classic-repair-toolbox.dk/funfacts/) page, to see which boards are used and in which countries, and it shows the maintainers of each board how much their board is used.

A pre-release of CRT (an alpha or a beta) sends its check-in and its board views to the test server instead, so they are not counted on the Fun facts page.

## Turning it off

The check-in and the board views are on by default. Uncheck "Send anonymous usage statistics" on the "Configuration" tab, under "Usage statistics", and CRT sends neither - and board views counted before and not sent yet are thrown away, never sent. Check it again, and both start again from then on.

Everything else on this page is sent only when you do something yourself - submit, share, send feedback - or is needed for CRT to work at all, such as checking for a new version or downloading the data, each with its own setting.

## When you submit a contribution

Nothing you edit leaves your computer until you click **Submit** on the "Contribute" tab. A submission sends:

- The board's data and files, as your draft has them - your credit included, unless you chose to send none (below)
- Your email address
  - So the maintainers can reply, and so you are told how it went. When you are signed in to your account, its address is used.
- The CRT version

Your email address is shown only to the maintainers of that board and to the administrator. Maintainers of other boards never see it - at most the name on your account, if you were signed in when you sent it.

The server keeps the IP address a submission came from, only to limit how many submissions one address can send in a day.

Your first change to a board adds a credit for your work to its "Board: Credits" on the "Contribute" tab, framed in green: what kind of work it was, the name and contact you gave last time, and a main contribution for you to describe - and the board's credits are shown to everybody who uses CRT. The credit is a suggestion: the board's maintainers may change it before it is published. Write "Unknown" as the name to keep the credit without your name, or press "No credit for my changes" on it to send your changes with no credit at all - "Add a credit for my changes" brings it back. The main contribution is also what the maintainers read as the description of your submission; with no credit, they see the list of what changed instead.

## When you send in an oscilloscope model

**Submit**, under "Submit this model for everybody" on the "Oscilloscope" tab, sends:

- The model: its vendor, its name and every command and setting of it
- Your email address (your account's, when you are signed in), so you are told whether it was published
- Your name, if you give one, and your message
- Whether CRT's full test suite went through on the model
- The CRT version

Only the administrator sees it. The server keeps the IP address it came from - of an IPv6 address only its network part - for two things only: to limit how many models one internet connection can send in a day, and, when you are not signed in, to know that a newer copy of your model sent from the same connection and address replaces the one still waiting. A published model is part of CRT's data for everybody - without your name or address.

While a submission is still open, CRT asks the server how it is getting on - at launch, and every minute while CRT's window is open and not minimised - using its number and the private code CRT was given when you sent it.

## When you have an account

An account is a maintainer's: it is made when you accept an invitation to maintain a board, and you sign in with it on the "Maintainer" tab. Nothing else in CRT needs one. The server keeps:

- Your email address
  - To sign in with, and for the mails about your account. It is never shown to other people, only to the administrator - and to the maintainers of a board you send something to, as above.
- Your display name
  - Shown to the maintainers and the administrator beside what you send.
- Your password - only as a scrambled check value, never the password itself
- Each sign-in: when it was made, the IP address it came from and the name your CRT gives itself (ex. `CRT 4.1.0`)
  - So the sign-ins of one account can be told apart. A sign-in ends when you sign out, or by itself when it has not been used for 30 days.
- A record of what happened to the account - made, signed in and out, a password that did not match, a changed address, name or password, locked or unlocked by the administrator - with the IP address of each sign-in and of each password that did not match
  - Kept as the server's history, which only the administrator can read, to find out what happened if an account is ever misused.

While you are signed in, CRT uses your account's email address in the "Feedback" tab, the submit dialog and when you send an oscilloscope model.

To limit how often it can happen, the server also notes the IP address of each request that sends a mail (asking for a code) and of each failed sign-in. Those notes are deleted after a day.

If an account is misused, the administrator can lock it. It can then no longer sign in.

## When you share an oscilloscope collection

Captures you collect in the component info window, under "Collect captures into", stay on your computer. Nothing is sent until you press **Share** in the collection's window. No account is needed. Sharing sends:

- Each capture: the picture of your oscilloscope's screen, the component and pin it is of, the signal name and the reading it should give, the settings your oscilloscope was read back at, when it was taken, and your headline and note on it
- Of a deep capture also its recording: every point your oscilloscope measured, so the page can replay it
- For each component captured: what the component info window says of it - its name, category, description, purpose, pins, replacement parts, links, and its files' names with the checksums that tell their bytes apart - and a picture of its pinout drawing, with where each pin is on it
  - The page links a file only when the board's published data holds those very bytes; the file itself is never sent.
- The make and model of the oscilloscope each capture was taken with
- The board, and the collection's title, its "Oscilloscope image note" and the links to the internet posts where you shared it, if you gave them - the links only while "Show these links on the shared page" is checked
- When it is to be deleted: at the end of the day 1 day, 1 week, 1 month or 1 year from that share, as you chose
- The collection's key (below)

The collection then gets a page of its own at `https://classic-repair-toolbox.dk/collections/` followed by a 12-character code, which anybody with the link can open. **The page does not name you**: not your name, not your email address - it shows the board, the oscilloscope, the captures, your words, the date it was shared and the date it will be deleted. Search engines are asked not to keep it. The server counts how many times the page is opened - a number only, nothing of who opened it - which the administrator sees.

**The page belongs to the computer it was shared from.** The first time you share a collection, CRT makes a secret key for it and keeps it with the collection on your computer; the key goes with every share, and the server keeps only a scrambled check value of it. Only with that key can the page be changed, taken offline or deleted - so CRT on another computer cannot, and if the collection is gone from your computer, its page stays online until its deletion date.

The server keeps your captures' pictures and recordings, each with the scrambled key it was sent with, so a collection only ever shows what was sent with its own key. It also notes the internet connection a collection was first shared from and each picture was sent from - the IP address, or of an IPv6 address only its network part - to limit how many can be shared from one internet connection in a day, and forgets it again a day later. It deletes the collection when its time is up, or when you press **Delete collection** in CRT; a picture no collection shows any more is deleted a day later. The administrator can see every collection and can delete one that should not be there - and can also choose that it may not be shared again: the server then keeps the checksums of its captures and marks its key, so that neither those captures nor that collection can be shared again. A deleted collection's page only says when and why it went.

Anybody reading a collection's page can press **Report content** at its foot, if something on the page should not be there. The administrator is then mailed the page's link - nothing about who pressed it. To keep the button from being used to flood the administrator with mail, the server notes the internet connection the press came from, only in its memory, and forgets it a day later.

Anybody reading a deep capture on a collection's page can press **Copy link** to copy a short link to it as it is shown - its zoom, time, trigger and the part of its time selected. The server keeps that view with the collection, and nothing about who pressed it; it goes when the collection does. To keep the button from being used to fill the server, the server notes the internet connection the press came from, only in its memory, and forgets it a day later.

## Signing in on the website

Only the site's administrator signs in on the website - to see every shared collection, and take one down. The sign-in is then kept by a cookie in the browser, which holds nothing but the sign-in, is sent only to the collection pages, the sign-in and the sign-out of `classic-repair-toolbox.dk` and cannot be read by scripts, and ends at sign-out - or by itself when it has not been used for 30 days. The account and collection pages set no other cookie. The account pages run no scripts; a collection's page runs one small script of its own - for its viewer's keys and mouse wheel, copying a link, finding a pin in "Component info" and opening its capture, and tidying the page's address when the viewer closes - which sends nothing anywhere and keeps nothing.

## When you discard a draft you have submitted

If you discard a draft (**Discard draft** on the "Contribute" tab) while something you sent from it is still being reviewed - waiting, or published to the BETA source but not yet to everyone - CRT tells the server that you discarded your draft. The maintainers of that board then see it beside your contribution, so they can check with you before publishing it. It does not withdraw what you sent.

It sends only the number of that contribution and the private code CRT was given when you sent it (which proves the contribution is yours), nothing else. Without an internet connection it waits, and is sent the next time CRT starts and can reach the server.

## When you send feedback

The "Feedback" tab sends only what you give it:

- The email address you type, if any (or your account's, when you are signed in)
- Your text
- The CRT version
- Attachments, only if you ask for them: CRT's log and crash log with "Attach application logfile and crash reports", its settings and traces files with "Attach configuration and traces data files", and any files or folder you add yourself

It arrives as an email to me. CRT's own log, crash log, settings and traces files are shown in that email; any other attached files are kept on the server for me to look at. Your IP address is not stored.

## Checking for a new version

With "Check for new version at application launch" checked in the "Configuration" tab (it is by default), CRT asks GitHub at launch (and at once when you check it) whether a newer release exists. That request goes to GitHub, not to my server. Uncheck it, and CRT does not ask.

## Downloading the data

With "Check for new or updated data at application launch" checked in the "Configuration" tab (it is by default), CRT fetches the list of data files from `classic-repair-toolbox.dk` at launch and downloads what is new or changed. Those requests carry the CRT version and nothing else.

## The web server's own log

Like every website's, the web server in front of my server notes each request it serves in its log - the IP address, the time, what was asked and the name CRT gives itself (ex. `CRT 4.1.0`) - and deletes it after about five weeks. It is used only for running the site: finding faults and stopping misuse. The check-in and the board views are left out of it. Only a request that cannot reach my server at all - while it is down - is noted with its IP address, in the web server's error log, kept as long.

## Which CRT versions use which part of the server

Every time CRT talks to the server - the check-in, sending board views or feedback, submitting a contribution, sharing a collection - it says which CRT version it is. The server counts, per day, how many times each CRT version used each part of the server. Nothing else is kept: no IP address, no account and no user or installation ID.

While you have drafts, or the "Maintainer" tab is turned on, CRT also asks the server once when it starts (or when either first comes into use) whether this CRT is still new enough for it, so those tabs can say so if CRT has to be updated. That request carries the CRT version and nothing else.

I use this to see when an old part of the server is no longer used by anybody, so it can be retired. A CRT version that still uses a retired part is told to update, instead of failing.
