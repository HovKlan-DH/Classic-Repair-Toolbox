using Avalonia.Interactivity;
using Avalonia.Threading;
using Handlers.DataHandling;
using Handlers.MaintainerHandling;
using Handlers.Online;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Threading.Tasks;

namespace CRT
{
    // ###########################################################################################
    // "SUBMIT THIS MODEL" - A MODEL OF THE USER'S OWN SENT IN FOR EVERYBODY (CRT 4.0 step 5 - the
    // plan: "Submit this model sends it to the administrator's queue on the Maintainer tab, which
    // publishes it into the main file for everybody"; the server's OscilloscopeModelFlows).
    //
    // A panel under the editor's buttons, ALWAYS SHOWN with its "Submit" in it (owner request, 2026-11-07: "it is not
    // at all clear, that when you press the button 'Submit this model', that it will then add a new panel below" - a
    // button opened it until then): the address the outcome is mailed to - the Maintainer tab's
    // account's while signed in there, read only, the typed one otherwise (ContactAddress, the Submit
    // dialog's and the Feedback tab's one rule) - a name if the user likes, and a message to the
    // administrator. It says whether "Run full test suite" went through on the model AS IT IS NOW
    // (a change since makes it not so); the server is told the same, decides nothing by it.
    //
    // Sent under the window's BusyOverlay; what the model's own rules or the server refuse is said in
    // the panel. Sent, its message is emptied and the editor says when (UserSettings, so it is
    // still said after a restart); the outcome comes by mail. Sending again replaces the one still
    // waiting (the server's rule), so a corrected model just goes again.
    //
    // "SEND IT AS" A NEW MODEL OR AN UPDATE OF A PUBLISHED ONE (the deep capture plan, owner decision 2026-12-01: the
    // shipped models' new values come as an own copy sent as an update, reviewed and published in place): an update goes
    // under the published model's name, which the server already publishes in place of that model, and the Maintainer
    // tab's card shows beside the published one ("Replaces the published model of this name"). Offered by itself only for
    // a copy whose name says what it updates (OscilloscopeModelRules.VersionOf) - any other is picked by hand.
    // ###########################################################################################
    public partial class TabOscilloscope
    {
        internal const string SubmitIntro =
            "The administrator looks at it and publishes it into CRT's data, so everybody with this scope can use it. You get " +
            "a mail when it is published, or why not. Your model stays here either way.";

        internal const string SuitePassedLine =
            "\"Run full test suite\" went through on this model as it is now - the administrator sees that.";

        internal const string SuiteNotRunLine =
            "\"Run full test suite\" has not gone through on this model as it is now. Run it first if you can - the administrator " +
            "sees whether it did.";

        internal const string NoAddress = "Type the email address you want to be told at.";

        internal const string BadAddress = "That does not look like an email address.";

        internal const string SendingModel = "Sending your oscilloscope model...";

        internal const string SendNoAnswer =
            "The server did not answer in time. It may have taken your model - if you hear nothing by mail, send it again.";

        // "Send it as": a new model under its own name - null - or an update of each published model, in the list's order.
        private readonly List<MainDocument.OscilloscopeRow?> thisSendAsChoices = new();

        internal static string SendAsNew(MainDocument.OscilloscopeRow own) => $"A new model: {own.Brand.Trim()} {own.SeriesOrModel.Trim()}";

        internal static string SendAsUpdate(MainDocument.OscilloscopeRow published) =>
            $"An update of the published {published.Brand.Trim()} {published.SeriesOrModel.Trim()}";

        internal static string UpdateNote(MainDocument.OscilloscopeRow published) =>
            $"Sent under the name {published.Brand.Trim()} {published.SeriesOrModel.Trim()}. Once published, its values replace that " +
            "model's for everybody - the administrator sees both side by side first.";

        // The Maintainer tab's sign-in, handed over by Main (ShareMaintainerSignIn) - the account
        // a model is sent with, and its address.
        private ReviewSession? thisMaintainerAccount;

        // The model "Run full test suite" last went through on, as its values (OscilloscopeModelValues.Fingerprint) -
        // set off the UI thread by the suite, read on it; a string swapped whole.
        private volatile string? thisSuitePassedFingerprint;

        // Answers a send without a server - for tests; sees the request and the token.
        internal Func<OscilloscopeModelSubmissionRequest, string?, Task<OscilloscopeModelSendOutcome>>? SendOverrideForTests { get; set; }

        internal void UseMaintainerAccount(ReviewSession? account)
        {
            this.thisMaintainerAccount = account;

            if (this.IsSubmitPanelShown)
            {
                this.FillSubmitAddress();
            }
        }

        // The send panel on screen - it is whenever a model of the user's own is open in the editor.
        internal bool IsSubmitPanelShown => this.ModelEditorBorder.IsVisible && this.EditModelPanel.IsVisible;

        // ###########################################################################################
        // The suite went through on `model` (TabOscilloscope.Capture.cs, at the end of a full run) -
        // said at once in the send panel when it is open (code review, 2026-10-29: it kept "has not
        // gone through" in the warning colour). The run ends on whichever thread it ended on.
        // ###########################################################################################
        private void NoteSuitePassed(OscilloscopeEntry model)
        {
            this.thisSuitePassedFingerprint = model.Row is MainDocument.OscilloscopeRow row ? OscilloscopeModelValues.Fingerprint(row) : null;

            if (Dispatcher.UIThread.CheckAccess())
            {
                this.ShowSubmitSuiteLineIfOpen();
            }
            else
            {
                Dispatcher.UIThread.Post(this.ShowSubmitSuiteLineIfOpen);
            }
        }

        private void ShowSubmitSuiteLineIfOpen()
        {
            if (this.IsSubmitPanelShown)
            {
                this.ShowSubmitSuiteLine();
            }
        }

        // Whether the suite went through on the model edited, as it is now.
        internal bool SuitePassedOnEditedModel =>
            this.EditedModelRow() is MainDocument.OscilloscopeRow model &&
            this.thisSuitePassedFingerprint is string passed &&
            passed == OscilloscopeModelValues.Fingerprint(model);

        internal void NoteSuitePassedForTests(OscilloscopeEntry model) => this.NoteSuitePassed(model);

        // The panel filled for the model opened (ShowModelToEdit): its words, the suite's line, what to send it as, the address
        // and the name.
        internal void ShowSubmitPanel()
        {
            if (this.EditedModelRow() is not { } own)
            {
                return;
            }

            this.SubmitModelIntroText.Text = TabOscilloscope.SubmitIntro;
            this.ShowSubmitSuiteLine();
            this.FillSendAs(own);
            this.FillSubmitAddress();

            if (string.IsNullOrWhiteSpace(this.SubmitModelNameTextBox.Text))
            {
                this.SubmitModelNameTextBox.Text = UserSettings.CreditName;
            }

            this.SubmitModelProblemText.IsVisible = false;
        }

        // Whether the suite went through on the model as it is now - said again after every change.
        internal void ShowSubmitSuiteLine()
        {
            bool passed = this.SuitePassedOnEditedModel;

            this.SubmitModelSuiteText.Text = passed ? TabOscilloscope.SuitePassedLine : TabOscilloscope.SuiteNotRunLine;
            this.SubmitModelSuiteText.Classes.Set("FieldProblem", !passed);
        }

        // ###########################################################################################
        // "Send it as": a new model, or an update of any published model - the one the copy's name says it is a version of
        // picked to start with, else a new model.
        // ###########################################################################################
        private void FillSendAs(MainDocument.OscilloscopeRow own)
        {
            IReadOnlyList<MainDocument.OscilloscopeRow> published = DataManager.PublishedScopeModels;
            this.thisSendAsChoices.Clear();
            this.thisSendAsChoices.Add(null);
            this.thisSendAsChoices.AddRange(published);
            this.SubmitModelAsComboBox.ItemsSource = this.thisSendAsChoices
                .Select(choice => choice is null ? TabOscilloscope.SendAsNew(own) : TabOscilloscope.SendAsUpdate(choice))
                .ToList();

            MainDocument.OscilloscopeRow? version = OscilloscopeModelRules.VersionOf(own, published);
            this.SubmitModelAsComboBox.SelectedIndex = version is null ? 0 : this.thisSendAsChoices.IndexOf(version);
            this.ShowSendAsNote();
        }

        // The published model the panel sends the copy as an update of - null for a new model.
        internal MainDocument.OscilloscopeRow? SendsAsUpdateOf =>
            this.SubmitModelAsComboBox.SelectedIndex is int index && index > 0 && index < this.thisSendAsChoices.Count
                ? this.thisSendAsChoices[index]
                : null;

        private void ShowSendAsNote()
        {
            MainDocument.OscilloscopeRow? updates = this.SendsAsUpdateOf;
            this.SubmitModelAsNoteText.Text = updates is null ? string.Empty : TabOscilloscope.UpdateNote(updates);
            this.SubmitModelAsNoteText.IsVisible = updates is not null;
        }

        private void FillSubmitAddress()
        {
            ContactAddress address = ContactAddress.Choose(this.thisMaintainerAccount, UserSettings.ContactEmail, DateTimeOffset.UtcNow);

            this.SubmitModelEmailTextBox.Text = address.Email;
            this.SubmitModelEmailTextBox.IsReadOnly = address.IsFromAccount;
            this.SubmitModelEmailNoteText.Text = address.IsFromAccount
                ? ContactAddress.ModelNote
                : "Used only to tell you whether your model was published.";
        }

        private async void OnSendModelClick(object? sender, RoutedEventArgs e)
        {
            // Guarded as a whole: an "async void" handler has no caller to take an exception.
            try
            {
                await this.SendModelAsync();
            }
            catch (Exception ex)
            {
                Logger.Critical($"OnSendModelClick failed - [{ex}]");
                this.ShowSubmitProblems([$"The model could not be sent: {ex.Message}"]);
            }
        }

        internal async Task SendModelAsync()
        {
            if (this.EditedModelRowFollowingReload() is not MainDocument.OscilloscopeRow model)
            {
                return;
            }

            ContactAddress address = ContactAddress.Choose(this.thisMaintainerAccount, UserSettings.ContactEmail, DateTimeOffset.UtcNow);
            string email = address.IsFromAccount ? address.Email : this.SubmitModelEmailTextBox.Text?.Trim() ?? string.Empty;
            string name = this.SubmitModelNameTextBox.Text?.Trim() ?? string.Empty;
            string message = this.SubmitModelMessageTextBox.Text?.Trim() ?? string.Empty;
            IReadOnlyDictionary<string, string> values = OscilloscopeModelValues.Of(model);

            // An update goes under the published model's name - the server publishes it in place of that one.
            MainDocument.OscilloscopeRow named = this.SendsAsUpdateOf ?? model;
            string vendor = named.Brand.Trim();
            string seriesOrModel = named.SeriesOrModel.Trim();

            var problems = OscilloscopeModelRules.SubmissionProblems(vendor, seriesOrModel, values, message).ToList();

            if (!address.IsFromAccount)
            {
                if (email.Length == 0)
                {
                    problems.Add(TabOscilloscope.NoAddress);
                }
                else if (!EmailAddressRules.IsPlausible(email))
                {
                    problems.Add(TabOscilloscope.BadAddress);
                }
            }

            if (problems.Count > 0)
            {
                this.ShowSubmitProblems(problems);
                return;
            }

            // The account's address goes with its token, as the Submit dialog sends it (code review,
            // 2026-10-29): a session the server has ended meanwhile makes no account there, and the
            // model is then taken as sent from the address - without one it was refused, and the
            // read-only box let nobody type one.
            var request = new OscilloscopeModelSubmissionRequest(
                vendor,
                seriesOrModel,
                values,
                email,
                name.Length == 0 ? null : name,
                message.Length == 0 ? null : message,
                this.SuitePassedOnEditedModel);

            string? token = address.Account?.BearerToken;

            Func<OscilloscopeModelSubmissionRequest, string?, Task<OscilloscopeModelSendOutcome>> send =
                this.SendOverrideForTests ?? ((body, bearer) => new SubmissionClient().SubmitOscilloscopeModelAsync(body, bearerToken: bearer));

            WaitResult<OscilloscopeModelSendOutcome> waited = await BusyOverlay.RunAsync(
                this,
                TabOscilloscope.SendingModel,
                _ => send(request, token));

            if (waited.IsTimedOut)
            {
                this.ShowSubmitProblems([TabOscilloscope.SendNoAnswer]);
                return;
            }

            OscilloscopeModelSendOutcome outcome = waited.Value!;

            if (outcome.Answer is null)
            {
                this.ShowSubmitProblems(outcome.Problems);
                return;
            }

            if (!address.IsFromAccount)
            {
                UserSettings.ContactEmail = email;
            }

            UserSettings.SetOscilloscopeModelSent(model.Brand, model.SeriesOrModel, DateTimeOffset.Now.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture));

            this.SubmitModelProblemText.IsVisible = false;
            this.SubmitModelMessageTextBox.Text = string.Empty;
            this.ShowModelSent(model, outcome.Answer.Message);
        }

        private void ShowSubmitProblems(IReadOnlyList<string> problems)
        {
            this.SubmitModelProblemText.Text = string.Join(Environment.NewLine, problems);
            this.SubmitModelProblemText.IsVisible = problems.Count > 0;
        }

        // "Sent in on <date>" under the editor's buttons - the server's own words right after sending.
        private void ShowModelSent(MainDocument.OscilloscopeRow model, string? justSaid = null)
        {
            string? date = UserSettings.GetOscilloscopeModelSent(model.Brand, model.SeriesOrModel);

            this.ModelSentText.Text = justSaid ?? (date is null ? string.Empty : $"Sent in for everybody on {date}. The outcome comes by mail.");
            this.ModelSentText.IsVisible = this.ModelSentText.Text.Length > 0;
        }
    }
}
