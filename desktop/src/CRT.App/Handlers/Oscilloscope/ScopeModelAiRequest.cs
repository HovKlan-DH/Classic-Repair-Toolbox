using Handlers.DataHandling;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // "COPY A REQUEST FOR MY AI" - what a person pastes into an AI assistant to have it fill in their oscilloscope's model (owner
    // request, 2026-12-05: "inform the reader, that they can point their AI towards this page, and then it can help fill in the data
    // for their specific oscilloscope ... Make this clear also in the UI, that the user can instruct their AI to visit X page"): the
    // Wiki's "Oscilloscope-model" page to read first - as GitHub shows it and as plain text, which an AI reads more easily; its
    // section for AI assistants says how to work - the scope's name, and every value of the model as it is now, by the editor's
    // labels in its order, an empty one said so. Nothing about the person goes in it.
    // ###########################################################################################
    public static class ScopeModelAiRequest
    {
        public const string NotFilledIn = "(not filled in)";

        // The request for the model named `vendor` + `model`, its values as `values` holds them - for a model not made yet, the
        // model it starts from (`startingFrom`, its name).
        public static string Of(
            string vendor,
            string model,
            MainDocument.OscilloscopeRow values,
            string? startingFrom,
            string pageUrl,
            string plainPageUrl)
        {
            ArgumentNullException.ThrowIfNull(values);

            string scope = $"{vendor.Trim()} {model.Trim()}".Trim();
            if (scope.Length == 0)
            {
                scope = "my oscilloscope";
            }

            var text = new StringBuilder();
            text.Append("Please help me fill in an oscilloscope model for Classic Repair Toolbox (CRT), a free program for repairing ");
            text.Append("vintage computers that controls an oscilloscope over its network port with SCPI commands.\n\n");

            text.Append("First read this page. It says what every value is, how to find it, and has a section with instructions for AI ");
            text.Append("assistants - follow it:\n");
            text.Append(pageUrl).Append('\n');
            text.Append("The same page as plain text: ").Append(plainPageUrl).Append("\n\n");

            text.Append("My oscilloscope: ").Append(scope).Append(". Ask me for its exact model and firmware version if they matter.\n\n");

            text.Append(startingFrom is null
                ? "The values my model has now, under the names CRT shows them by:\n"
                : $"I have not made the model yet. CRT copies every value of the most similar model it has to start from, {startingFrom.Trim()} - its values, under the names CRT shows them by:\n");

            string? group = null;
            foreach (ScopeModelField field in ScopeModelFields.All)
            {
                string fieldGroup = ScopeModelFields.GroupOf(field.Kind);
                if (fieldGroup != group)
                {
                    group = fieldGroup;
                    text.Append('\n').Append(group).Append(":\n");
                }

                string value = field.Get(values).Trim();
                text.Append("- ").Append(field.Label).Append(": ").Append(value.Length == 0 ? ScopeModelAiRequest.NotFilledIn : value).Append('\n');
            }

            text.Append("\nFor each value, tell me what to type for my scope, where in its programming manual it comes from, and how sure ");
            text.Append("you are. Say clearly which ones you could not find or are guessing, so that I try those first with \"Try it\" ");
            text.Append("in CRT. Keep the format of each value exactly as the page describes it.\n");

            return text.ToString();
        }
    }
}
