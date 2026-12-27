using System;
using System.IO;
using System.Security.Cryptography;
using System.Text;

namespace CRT.Server.Handlers.Collections
{
    // ###########################################################################################
    // A DEEP CAPTURE'S REPLAY ON A COLLECTION'S PAGE (owner request, 2026-12-03: "extend this also to the "oscilloscope collections""):
    // the page's second script, CollectionReplay.js, built into the service - only on a page with a recording on it, and as fixed as the
    // first: nothing typed is in it, and the Content-Security-Policy allows it by its hash alone.
    //
    // ITS LINES END IN "\n" whatever git made of the file: a browser hashes a script's text with its line ends made so, and one built from
    // a "\r\n" file would be refused.
    // ###########################################################################################
    public static class CollectionReplay
    {
        private const string ResourceName = "CRT.Server.CollectionReplay.js";

        public static readonly string Script = CollectionReplay.Read();

        public static readonly string ScriptHash =
            "sha256-" + Convert.ToBase64String(SHA256.HashData(Encoding.UTF8.GetBytes(CollectionReplay.Script)));

        private static string Read()
        {
            using Stream stream = typeof(CollectionReplay).Assembly.GetManifestResourceStream(ResourceName)
                ?? throw new InvalidOperationException($"The service was built without [{ResourceName}].");
            using var reader = new StreamReader(stream, Encoding.UTF8);

            return reader.ReadToEnd().ReplaceLineEndings("\n");
        }
    }
}
