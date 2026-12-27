using System;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // WHETHER THE OSCILLOSCOPE IS STILL THERE, from the pings the "Oscilloscope" tab sends it twice a second while a session is open.
    //
    // *** ONE PING LATE IS NO SCOPE GONE (owner report, 2026-12-02: "It now states the scope is not connected, though the window
    // title clearly shows it is connected"). *** A single ping not answered within 0.3 s dropped the whole session - nine times in
    // 90 seconds on a PC busy with something else - and half a second later it was opened again. So a session is dropped only
    // once several pings in a row are missed, and never while the oscilloscope is being talked to or has just answered: what it
    // does not answer of that ends the session by itself.
    // ###########################################################################################
    public sealed class ScopePresence
    {
        public const int MissedPings = 4;
        public static readonly TimeSpan AnsweredWithin = TimeSpan.FromSeconds(3);

        private bool thisIsThere = true;
        private int thisMissed;

        // ###########################################################################################
        // Whether it is there, after a ping that was answered or not: `isTalking` while a command of the session is under way,
        // `sinceAnswer` how long ago it last answered one - null for never.
        // ###########################################################################################
        public bool IsThere(bool pinged, bool isTalking, TimeSpan? sinceAnswer)
        {
            this.thisMissed = pinged ? 0 : this.thisMissed + 1;

            this.thisIsThere = pinged ||
                               (this.thisIsThere && (isTalking || sinceAnswer < AnsweredWithin || this.thisMissed < MissedPings));

            return this.thisIsThere;
        }
    }
}
