using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Input.Platform;
using Avalonia.Interactivity;
using Avalonia.Layout;
using Avalonia.LogicalTree;
using Avalonia.Threading;
using Avalonia.VisualTree;
using Handlers.DataHandling;
using Handlers.Oscilloscope;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;

namespace CRT
{
    // ###########################################################################################
    // "MY SCOPE IS NOT LISTED" - A MODEL OF THE USER'S OWN, made and edited on this tab (CRT 4.0
    // step 5 - the plan: "On the Oscilloscope tab, start from a similar model and edit each command
    // with Try it, then run the full test suite. Your own models are kept outside the synced data").
    // Before 4.0 the way was a row added to the main Excel file, which the launch's data check put
    // back unless it was switched off.
    //
    // The editor is a screen of the strip over the tab's right side, "Edit my model" (or "My scope is
    // not listed") its tab while it is open - beside "Test results" and "Communication log", which
    // keeps showing every command sent (owner request, 2026-12-05: "I want this as its own seperate
    // tab"; it stood above the log until then). Over it, "Let an AI assistant help" - the Wiki page to
    // give an AI, and a request to paste into one (ScopeModelAiRequest):
    //
    //   - "My scope is not listed" opens a form: the model to START FROM (the one shown, preselected
    //     - often one of the same vendor) and the new model's vendor and name. "Create model" copies
    //     every command of it under that name into the user's own models (OscilloscopeModelRules)
    //     and shows it in the drop-downs, ready to edit.
    //   - A model of the user's own shows "Edit my model": its name, then its values in two framed
    //     parts (ScopeModelFields.GroupOf) - the scope's settings, commands with "Try it" each and two
    //     lists of steps, then what a deep capture needs and sends. A box is SAVED
    //     AS IT IS LEFT, or Enter is pressed (Escape puts it back) - there is no Save button, as in
    //     the rest of 4.0. A setting CRT could not use is held back with the reason under it; a list
    //     of steps is saved anyway, its unreadable steps named.
    //   - "Try it" sends that one command, as the box holds it, over the session the tab has
    //     (ScopeCommandTrial), and its answer shows under the box. "Run full test suite" is the
    //     tab's own button: the model edited is the model selected.
    //   - "Delete model" asks once, inline, and takes it out of the list.
    //
    // *** A REFRESH OF THE DROP-DOWNS FOR A NEW OR RENAMED MODEL KEEPS THE CONNECTION. *** Choosing
    // another model drops the session (a different scope's commands); the editor's own refresh
    // selects the model the user is working on, on the scope already connected - so they can
    // connect with the similar model and try their own at once (thisKeepsSessionThroughListRefresh).
    // ###########################################################################################
    public partial class TabOscilloscope
    {
        internal const string NotConnectedReply = "Connect to your scope first - \"Connect to oscilloscope\", on the left.";

        internal const string TryingReply = "Waiting for the scope to answer";

        internal const string NewModelIntro =
            "CRT talks to your scope over its network port, with SCPI commands - so the scope needs a network (LAN) port " +
            "that takes them, which not every scope has. Start from the model most like yours, often one of the same " +
            "vendor, and give yours a name of its own. Your scope's programming manual lists its commands.";

        internal const string EditModelIntro =
            "Your own model. Each change is saved as you leave its box, into a file of your own the data check never " +
            "puts back. Connect to your scope, then press \"Try it\" beside a command to see its answer; \"Run full test " +
            "suite\" tries them all in turn and changes the scope's settings while it runs.";

        // The scope's part (owner request, 2026-12-05: "what most people want to focus on").
        internal const string ScopeGroupIntro =
            "What the numpad keys, synchronizing a baseline and a screen capture send - most scopes need only these.";

        internal const string CommandsIntro =
            "\"Try it\" sends the command as you typed it and shows the scope's answer under it - and every command sent " +
            "in \"Communication log\". \"Learn more\" explains a value on CRT's Wiki.";

        // A deep capture's part - each step a line, a name of CRT's in quotes; what each value is, its "Learn more" says (owner requests,
        // 2026-12-04 and 2026-12-05: "only a few hardcore wants to tackle the commands for the deep scan").
        internal static readonly IReadOnlyList<string> DeepCaptureIntro =
        [
            "Only needed for a deep capture, which reads your scope's own memory - millions of points of a pin - to replay, zoom and measure " +
            "them afterwards. Fill in the values and the commands from your scope's programming manual; choosing your scope's maker under " +
            "\"How CRT reads its points\" fills in that maker's commands where a box is empty.",
            "Then put the probe on a pin that changes and press \"Test deep capture\" - it checks them all on your scope, measures how fast " +
            "it reads and how many divisions the screen has, and puts back every setting it touches. A deep capture is offered only once it " +
            "has passed on the model as it is - a value changed is tested again. \"Submit\" then sends your model in, so everybody with " +
            "that scope gets a deep capture too.",
        ];

        // ###########################################################################################
        // "Let an AI assistant help" - over the editor, the new-model form's and a model's alike (owner request, 2026-12-05).
        // ###########################################################################################
        internal const string AiHelpHeading = "Let an AI assistant help";

        internal const string AiHelpIntro =
            "An AI assistant - ChatGPT, Claude, Gemini or another - can find your scope's commands in its programming manual and " +
            "help you fill in the values below. Give it the page below, or press \"Copy a request for my AI\" and paste that into " +
            "it: the request points it at the page and lists every value your model has now. Then type what it answers into the " +
            "boxes and check each with \"Try it\" - an AI can be wrong.";

        internal const string AiRequestCopied = "Copied - paste it into your AI assistant";

        internal const string DeepCaptureTriggerIntro =
            "Forcing a trigger, what a deep capture triggers on, and on which channel.";

        internal const string DeepCaptureCommandsIntro =
            "Reading the scope's memory, and putting back every setting a capture changes.";

        internal const string LearnMoreTip = "Opens this part of the \"Oscilloscope model\" page of CRT's Wiki in your web browser";

        // What "Learn more" opens - a test's own, so nothing is opened.
        internal Action<string> OpensWikiSection { get; set; } = url => ExternalTargetLauncher.OpenOrSay(url);

        // "Test deep capture" at the foot of a deep capture's part - the tab's own button, as "Run full test suite" is.
        private readonly Button thisModelTestDeepCaptureButton = new() { Content = "Test deep capture", FontSize = 12, Padding = new Thickness(8, 4) };

        // While the editor's own refresh of the drop-downs runs: a selection change then is the model
        // being worked on, on the same scope, and keeps the session (see the header).
        private bool thisKeepsSessionThroughListRefresh;

        // The model of the user's own the editor shows, by its name - null while the editor is
        // closed or shows the new-model form.
        private (string Vendor, string Model)? thisEditedModel;

        // What the start-from list holds, in its order.
        private List<MainDocument.OscilloscopeRow> thisStartFromModels = new();

        private sealed class ModelFieldRow
        {
            public required ScopeModelField Field { get; init; }

            public required TextBox Box { get; init; }

            public required TextBlock Problem { get; init; }

            public required TextBlock Reply { get; init; }

            public Button? TryIt { get; init; }

            // A value chosen, not typed: its drop-down list, in its box's place.
            public ComboBox? Choice { get; init; }
        }

        private readonly List<ModelFieldRow> thisModelFieldRows = new();

        // The last save the editor started - a test waits for it.
        private Task thisLastModelSave = Task.CompletedTask;

        internal Task LastModelSaveForTests => this.thisLastModelSave;

        // Open while its tab is in the strip - shown or not.
        internal bool IsModelEditorOpen => this.ModelEditorTabButton.IsVisible;

        internal (string Vendor, string Model)? EditedModelForTests => this.thisEditedModel;

        private void InitializeModelEditor()
        {
            this.SeriesOrModelComboBox.SelectionChanged += (_, _) => this.FollowSelectionInModelEditor();

            // The editor's "Run full test suite" is the tab's own, so it follows it everywhere - an
            // auto-connect and a session lost in the background included (code review, 2026-10-29).
            this.ModelRunFullTestSuiteButton.Bind(IsEnabledProperty, this.RunFullTestSuiteButton.GetObservable(IsEnabledProperty));

            foreach (TextBox nameBox in new[] { this.ModelVendorTextBox, this.ModelNameTextBox })
            {
                nameBox.LostFocus += (_, _) => this.CommitModelName();
                nameBox.KeyDown += this.OnModelNameKeyDown;
            }

            this.SubmitModelAsComboBox.SelectionChanged += (_, _) => this.ShowSendAsNote();

            this.AiHelpTitleLine.Children.Add(this.LearnMoreButton(WikiAnchors.Of(TabOscilloscope.AiHelpHeading)));
            this.AiHelpText.Text = TabOscilloscope.AiHelpIntro;
            this.AiHelpPageText.Text = AppConfig.WikiPageUrl(AppConfig.WikiPageOscilloscopeModel);

            this.BuildModelFieldRows();
            this.FollowSelectionInModelEditor();
        }

        // ###########################################################################################
        // One row per value (ScopeModelFields), made once: label, box, Try it for a command, its
        // help, its problem and its answer - in the frame of its part (ScopeModelFields.GroupOf: the
        // scope's, then a deep capture's), its title over the first, a heading where the kind of
        // value changes.
        // ###########################################################################################
        private void BuildModelFieldRows()
        {
            string? group = null;
            ScopeModelFieldKind? kind = null;
            StackPanel into = this.ModelScopeFieldsPanel;

            foreach (ScopeModelField field in ScopeModelFields.All)
            {
                if (ScopeModelFields.GroupOf(field.Kind) != group)
                {
                    group = ScopeModelFields.GroupOf(field.Kind);
                    bool isDeep = group == ScopeModelFields.DeepCaptureGroup;
                    into = isDeep ? this.ModelDeepFieldsPanel : this.ModelScopeFieldsPanel;

                    var titleLine = new StackPanel { Orientation = Orientation.Horizontal, Spacing = 8 };
                    titleLine.Children.Add(new TextBlock { Classes = { "ModelHeading" }, Text = group });
                    titleLine.Children.Add(this.LearnMoreButton(WikiAnchors.Of(group)));
                    into.Children.Add(titleLine);

                    foreach (string said in isDeep ? TabOscilloscope.DeepCaptureIntro : [TabOscilloscope.ScopeGroupIntro])
                    {
                        into.Children.Add(new TextBlock { Classes = { "ModelIntro" }, Text = said });
                    }
                }

                if (field.Kind != kind)
                {
                    kind = field.Kind;

                    string heading = ScopeModelFields.HeadingOf(field.Kind);
                    var headingLine = new StackPanel { Orientation = Orientation.Horizontal, Spacing = 8, Margin = new Thickness(0, 12, 0, 0) };
                    headingLine.Children.Add(new TextBlock { Classes = { "ModelSectionHeading" }, Text = heading });
                    headingLine.Children.Add(this.LearnMoreButton(WikiAnchors.Of(heading)));
                    into.Children.Add(headingLine);

                    string? intro = field.Kind switch
                    {
                        ScopeModelFieldKind.Command => TabOscilloscope.CommandsIntro,
                        ScopeModelFieldKind.DeepCaptureTrigger => TabOscilloscope.DeepCaptureTriggerIntro,
                        ScopeModelFieldKind.DeepCaptureCommand => TabOscilloscope.DeepCaptureCommandsIntro,
                        _ => null,
                    };

                    if (intro is not null)
                    {
                        into.Children.Add(new TextBlock { Classes = { "ModelIntro" }, Text = intro });
                    }
                }

                bool isCommand = field.Command is not null;
                var box = new TextBox
                {
                    FontSize = 12,
                    FontFamily = isCommand ? new Avalonia.Media.FontFamily("Consolas") : Avalonia.Media.FontFamily.Default,
                    TextWrapping = field.Kind == ScopeModelFieldKind.StepList ? Avalonia.Media.TextWrapping.Wrap : Avalonia.Media.TextWrapping.NoWrap,
                    PlaceholderText = field.Example.Length == 0 ? null : $"Such as {field.Example}",
                };

                ComboBox? choice = field.Key == ScopeModelFields.FamilyKey
                    ? new ComboBox { FontSize = 12, HorizontalAlignment = HorizontalAlignment.Stretch }
                    : null;
                box.IsVisible = choice is null;

                Button? tryIt = field.Command is null && !DeepValueTrial.CanTry(field)
                    ? null
                    : new Button { Content = "Try it", FontSize = 12, Padding = new Thickness(8, 4), VerticalAlignment = VerticalAlignment.Top };

                var line = new Grid { ColumnDefinitions = new ColumnDefinitions("*,6,Auto") };
                line.Children.Add(box);

                if (choice is not null)
                {
                    line.Children.Add(choice);
                }

                if (tryIt is not null)
                {
                    Grid.SetColumn(tryIt, 2);
                    line.Children.Add(tryIt);
                }

                var row = new ModelFieldRow
                {
                    Field = field,
                    Box = box,
                    Problem = new TextBlock { Classes = { "FieldProblem" }, IsVisible = false },
                    Reply = new TextBlock { Classes = { "TrialReply" }, IsVisible = false },
                    TryIt = tryIt,
                    Choice = choice,
                };

                if (choice is not null)
                {
                    choice.SelectionChanged += (_, _) => this.TakeChoice(row);

                    // Picked from the open list alone (OnClosedChoiceKeyDown).
                    choice.IsTextSearchEnabled = false;
                    choice.AddHandler(KeyDownEvent, OnClosedChoiceKeyDown, RoutingStrategies.Tunnel);
                    choice.AddHandler(PointerWheelChangedEvent, OnClosedChoiceWheel, RoutingStrategies.Tunnel);
                }

                box.LostFocus += (_, _) => this.CommitModelField(row);
                box.KeyDown += (_, e) => this.OnModelFieldKeyDown(row, e);

                if (tryIt is not null)
                {
                    tryIt.Click += (_, _) => this.OnTryItClick(row);
                }

                var labelLine = new StackPanel { Orientation = Orientation.Horizontal, Spacing = 8 };
                labelLine.Children.Add(new TextBlock { Classes = { "FieldLabel" }, Text = field.Label, VerticalAlignment = VerticalAlignment.Center });
                labelLine.Children.Add(this.LearnMoreButton(field.WikiAnchor));

                var panel = new StackPanel { Spacing = 2 };
                panel.Children.Add(labelLine);
                panel.Children.Add(line);
                panel.Children.Add(new TextBlock { Classes = { "FieldHelp" }, Text = field.Help });
                panel.Children.Add(row.Problem);
                panel.Children.Add(row.Reply);
                into.Children.Add(panel);
                this.thisModelFieldRows.Add(row);
            }

            // At the foot of a deep capture's part, as "Run full test suite" is at the scope's.
            this.thisModelTestDeepCaptureButton.Margin = new Thickness(0, 12, 0, 0);
            this.thisModelTestDeepCaptureButton.Click += this.OnTestDeepCaptureClick;
            this.ModelDeepFieldsPanel.Children.Add(this.thisModelTestDeepCaptureButton);
        }

        // ###########################################################################################
        // "Learn more" for the section of the Wiki's "Oscilloscope-model" page under `anchor` - App.axaml's link look.
        // ###########################################################################################
        private Button LearnMoreButton(string anchor)
        {
            var button = new Button
            {
                Classes = { "LearnMore" },
                VerticalAlignment = VerticalAlignment.Center,
                Content = new TextBlock { Text = "Learn more", FontSize = 12, TextDecorations = Avalonia.Media.TextDecorations.Underline },
                Tag = anchor,
            };
            ToolTip.SetTip(button, TabOscilloscope.LearnMoreTip);
            button.Click += (_, _) => this.OpensWikiSection(AppConfig.WikiSectionUrl(AppConfig.WikiPageOscilloscopeModel, anchor));
            return button;
        }

        // The anchor each "Learn more" of the editor opens, in their order.
        internal IReadOnlyList<string> LearnMoreAnchorsForTests =>
            this.ModelFieldsPanel.GetLogicalDescendants().OfType<Button>()
                .Where(button => button.Classes.Contains("LearnMore"))
                .Select(button => (string)button.Tag!)
                .ToList();

        internal void ClickLearnMoreForTests(string anchor) =>
            this.ModelFieldsPanel.GetLogicalDescendants().OfType<Button>()
                .Single(button => button.Classes.Contains("LearnMore") && Equals(button.Tag, anchor))
                .RaiseEvent(new RoutedEventArgs(Button.ClickEvent));

        internal const string NoFamilyChosen = "No deep capture";

        // While a drop-down list is being filled, its selection is nobody's choice.
        private bool thisShowingChoice;


        // ###########################################################################################
        // A value chosen: its list filled, with the value the model has - one CRT does not know as a choice of its own, so showing
        // it changes nothing.
        // ###########################################################################################
        private void ShowChoice(ModelFieldRow row)
        {
            if (row.Choice is not { } choice)
            {
                return;
            }

            string value = row.Box.Text?.Trim() ?? string.Empty;
            string shown = value.Length == 0 ? TabOscilloscope.NoFamilyChosen : WaveformFamilies.Find(value) ?? value;
            List<string> choices = [TabOscilloscope.NoFamilyChosen, .. WaveformFamilies.All];

            if (!choices.Contains(shown, StringComparer.Ordinal))
            {
                choices.Add(shown);
            }

            this.thisShowingChoice = true;

            try
            {
                choice.ItemsSource = choices;
                choice.SelectedItem = shown;
            }
            finally
            {
                this.thisShowingChoice = false;
            }
        }

        // ###########################################################################################
        // A WAY OF READING IS PICKED FROM THE OPEN LIST (code review, 2026-12-20), as the worklog bar's device is. Closed and focused, a
        // ComboBox steps its selection on Up, Down, the wheel and a typed letter - and every way passed is a choice made: from "No deep
        // capture" down to Siglent's, the first passed had written its maker's commands into every empty box, where the one meant found
        // none empty. Alt+Down, Enter, Space and F4 still open the list, and the wheel scrolls the page on, as it does over any other
        // box (ComponentPane.OnPaneWheel).
        // ###########################################################################################
        private static void OnClosedChoiceKeyDown(object? sender, KeyEventArgs e)
        {
            if (sender is ComboBox { IsDropDownOpen: false } && !e.KeyModifiers.HasFlag(KeyModifiers.Alt) && e.Key is Key.Up or Key.Down)
            {
                e.Handled = true;
            }
        }

        private const double ChoiceWheelStep = 50;

        private static void OnClosedChoiceWheel(object? sender, PointerWheelEventArgs e)
        {
            if (sender is not ComboBox { IsDropDownOpen: false, IsFocused: true } choice)
            {
                return;
            }

            e.Handled = true;

            if (choice.FindAncestorOfType<ScrollViewer>() is { } page)
            {
                page.Offset = page.Offset.WithY(page.Offset.Y - (e.Delta.Y * TabOscilloscope.ChoiceWheelStep));
            }
        }

        private void TakeChoice(ModelFieldRow row)
        {
            if (this.thisShowingChoice || row.Choice?.SelectedItem is not string chosen)
            {
                return;
            }

            WaveformFamily? before = WaveformFamilies.FamilyOf(row.Box.Text);
            row.Box.Text = chosen == TabOscilloscope.NoFamilyChosen ? string.Empty : chosen;
            this.CommitModelField(row);

            if (WaveformFamilies.FamilyOf(chosen) is { } family)
            {
                this.FillFamilysCommands(family, before);
            }
        }

        // ###########################################################################################
        // A way of reading chosen: its makers' commands written into every EMPTY command box of the model (owner decision, 2026-12-04: no
        // command of CRT's own, every one the model's, where it is seen and changed - WaveformFamily.Commands; "Rigol DS" alone until
        // 2026-12-20, when the other makers' ways of reading came) - and into every box holding another maker's command
        // (WaveformFamily.FilledInPlaceOf) - ONE save, the boxes following. A box somebody typed another command in keeps it.
        // ###########################################################################################
        private void FillFamilysCommands(WaveformFamily family, WaveformFamily? before)
        {
            if (this.EditedModelRowFollowingReload() is not MainDocument.OscilloscopeRow model)
            {
                return;
            }

            MainDocument.OscilloscopeRow filled = family.FilledInPlaceOf(before, model, DataManager.PublishedScopeModels);
            List<ModelFieldRow> changed = this.thisModelFieldRows
                .Where(fieldRow => !string.Equals(fieldRow.Field.Get(model), fieldRow.Field.Get(filled), StringComparison.Ordinal))
                .ToList();

            if (changed.Count == 0)
            {
                return;
            }

            this.SaveEditedModel(filled);

            foreach (ModelFieldRow fieldRow in changed)
            {
                fieldRow.Box.Text = fieldRow.Field.Get(filled);
                ShowTrialMark(fieldRow, null);
                fieldRow.Reply.IsVisible = false;
            }
        }

        internal ComboBox FamilyChoiceForTests => this.thisModelFieldRows.Single(row => row.Choice is not null).Choice!;

        internal Button ModelTestDeepCaptureButtonForTests => this.thisModelTestDeepCaptureButton;

        // ###########################################################################################
        // The editor follows the model selected: "Edit my model" only for one of the user's own, and
        // an open editor on another model closes - it edits the model the drop-downs show.
        // ###########################################################################################
        private void FollowSelectionInModelEditor()
        {
            OscilloscopeEntry? selected = this.GetSelectedOscilloscope();

            this.EditMyModelButton.IsVisible = selected?.IsOwn == true;

            if (this.thisKeepsSessionThroughListRefresh || this.thisEditedModel is not { } edited)
            {
                return;
            }

            if (selected is null || !string.Equals(selected.Brand.Trim(), edited.Vendor, StringComparison.OrdinalIgnoreCase) ||
                !string.Equals(selected.SeriesOrModel.Trim(), edited.Model, StringComparison.OrdinalIgnoreCase))
            {
                this.CloseModelEditor();
            }
        }

        // ###########################################################################################
        // THE MODEL LISTS READ AGAIN (Main, as soon as a load lists them - DataManager.ScopeModelsListed;
        // code reviews, 2026-10-29). A model published since under the name of a model of the user's
        // own takes it over (the same commands: the own copy goes) or names it apart ("<model> (my
        // version)"). The drop-downs were never made again, so the editor stayed on a name no own model
        // had, and every change was dropped without a word. Now the drop-downs are made again keeping
        // the session, an own model shown follows ITS rename (DataManager.OwnScopeModelRenamedTo - never
        // a guess from a name's start), and an editor whose model went closes and says why. A selection
        // that lands on another model than the one shown - the main file no longer lists it - ends the
        // session, as choosing another model does: its commands are not that scope's.
        // ###########################################################################################
        internal void FollowScopeModelsReloaded()
        {
            this.thisIsFollowingReload = true;

            try
            {
                this.FollowScopeModelsReloadedCore();
            }
            finally
            {
                this.thisIsFollowingReload = false;
            }
        }

        private void FollowScopeModelsReloadedCore()
        {
            string vendor = this.VendorComboBox.SelectedItem as string ?? string.Empty;
            string model = this.SeriesOrModelComboBox.SelectedItem as string ?? string.Empty;

            if (vendor.Length == 0 || model.Length == 0)
            {
                this.PopulateVendorDropDown();
                this.ShowModelsOfSelectedVendor();
                return;
            }

            bool wasOwn = this.thisEditedModel is not null || this.thisPublishedSelectionInputs?.SelectedOscilloscope?.IsOwn == true;
            bool stillOwn = TabOscilloscope.OwnModelNamed(vendor, model) is not null;

            string? followed = wasOwn && !stillOwn && DataManager.OwnScopeModelRenamedTo(vendor, model) is string renamed &&
                               TabOscilloscope.OwnModelNamed(vendor, renamed) is not null
                ? renamed
                : null;

            bool editing = this.thisEditedModel is not null;

            if (followed is not null && editing)
            {
                this.thisEditedModel = (vendor, followed);
                this.ModelEditorHeading.Text = $"{vendor} {followed}";

                // The name boxes follow - unless a new name is being typed into them.
                if (string.Equals(this.ModelNameTextBox.Text?.Trim(), model, StringComparison.OrdinalIgnoreCase))
                {
                    this.ModelVendorTextBox.Text = vendor;
                    this.ModelNameTextBox.Text = followed;
                }
            }

            string shown = followed ?? model;

            this.RefreshModelLists(vendor, shown);

            if (!string.Equals(this.VendorComboBox.SelectedItem as string, vendor, StringComparison.OrdinalIgnoreCase) ||
                !string.Equals(this.SeriesOrModelComboBox.SelectedItem as string, shown, StringComparison.OrdinalIgnoreCase))
            {
                this.InvalidateEstablishedOscilloscopeSession();
            }

            if (followed is not null)
            {
                string said = string.Format(CultureInfo.InvariantCulture, TabOscilloscope.KeptAsMyVersion, vendor, model, followed);

                if (editing)
                {
                    this.ModelEditorSaveStateText.Text = said;
                    this.ModelEditorSaveStateText.IsVisible = true;
                }

                this.AppendOutputLine("Info", said);
            }
            else if (wasOwn && !stillOwn)
            {
                this.CloseModelEditor();
                this.AppendOutputLine("Info", string.Format(CultureInfo.InvariantCulture, TabOscilloscope.TakenOverByPublished, vendor, model));
            }
        }

        internal const string KeptAsMyVersion =
            "{0} {1} was published with other commands than yours, so your own model is kept beside it as \"{2}\".";

        internal const string TakenOverByPublished =
            "{0} {1} was published just as your own model is, so CRT now uses the published one and your copy went.";

        private void OnScopeNotListedClick(object? sender, RoutedEventArgs e) => this.ShowNewModelForm();

        private void OnEditMyModelClick(object? sender, RoutedEventArgs e)
        {
            if (this.GetSelectedOscilloscope() is { IsOwn: true } selected)
            {
                this.ShowModelToEdit(selected.Brand, selected.SeriesOrModel);
            }
        }

        private void OnModelEditorCloseClick(object? sender, RoutedEventArgs e) => this.CloseModelEditor();

        // ###########################################################################################
        // The new-model form: every model listed to start from, the one shown preselected, its vendor
        // in the vendor box and the name left for the user.
        // ###########################################################################################
        internal void ShowNewModelForm()
        {
            this.thisEditedModel = null;
            this.thisStartFromModels = DataManager.PublishedScopeModels
                .Concat(DataManager.OwnScopeModels)
                .Where(model => !string.IsNullOrWhiteSpace(model.SeriesOrModel))
                .ToList();

            this.StartFromComboBox.ItemsSource = this.thisStartFromModels
                .Select(model => $"{model.Brand.Trim()} {model.SeriesOrModel.Trim()}")
                .ToList();

            OscilloscopeEntry? selected = this.GetSelectedOscilloscope();
            int shown = selected is null
                ? -1
                : this.thisStartFromModels.FindIndex(model => OscilloscopeModelRules.IsNamed(model, selected.Brand, selected.SeriesOrModel));

            this.StartFromComboBox.SelectedIndex = shown >= 0 ? shown : (this.thisStartFromModels.Count > 0 ? 0 : -1);
            this.NewModelVendorTextBox.Text = selected?.Brand.Trim() ?? string.Empty;
            this.NewModelNameTextBox.Text = string.Empty;
            this.NewModelProblemText.IsVisible = false;

            this.ModelEditorHeading.Text = "My scope is not listed";
            this.ModelEditorIntro.Text = TabOscilloscope.NewModelIntro;
            this.ModelEditorSaveStateText.IsVisible = false;
            this.NewModelPanel.IsVisible = true;
            this.EditModelPanel.IsVisible = false;
            this.OpenModelEditor("My scope is not listed");
        }

        private async void OnCreateModelClick(object? sender, RoutedEventArgs e)
        {
            // Guarded as a whole: an "async void" handler has no caller to take an exception.
            try
            {
                await this.CreateModelAsync();
            }
            catch (Exception ex)
            {
                Logger.Critical($"OnCreateModelClick failed - [{ex}]");
                this.ShowNewModelProblem($"The model could not be made: {ex.Message}");
            }
        }

        internal async Task CreateModelAsync()
        {
            // The own models' file could not be read at launch: written now, it would lose them.
            if (DataManager.OwnScopeModelsProblem is string notReadable)
            {
                this.ShowNewModelProblem(notReadable);
                return;
            }

            int startFrom = this.StartFromComboBox.SelectedIndex;

            if (startFrom < 0 || startFrom >= this.thisStartFromModels.Count)
            {
                this.ShowNewModelProblem("Pick the model to start from.");
                return;
            }

            string vendor = this.NewModelVendorTextBox.Text?.Trim() ?? string.Empty;
            string model = this.NewModelNameTextBox.Text?.Trim() ?? string.Empty;

            if (OscilloscopeModelRules.NameProblem(vendor, model, TabOscilloscope.EveryModel()) is string problem)
            {
                this.ShowNewModelProblem(problem);
                return;
            }

            MainDocument.OscilloscopeRow created = OscilloscopeModelRules.CopyOf(this.thisStartFromModels[startFrom], vendor, model);

            Task<string?> save = DataManager.SaveOwnScopeModelsAsync(DataManager.OwnScopeModels.Append(created).ToList());
            this.thisLastModelSave = save;

            this.RefreshModelLists(vendor, model);
            this.ShowModelToEdit(vendor, model);
            this.ShowSaveState(await save);
        }

        private void ShowNewModelProblem(string problem)
        {
            this.NewModelProblemText.Text = problem;
            this.NewModelProblemText.IsVisible = true;
        }

        // ###########################################################################################
        // What "Copy a request for my AI" copies (ScopeModelAiRequest): the model edited and its values as they are now - on the
        // new-model form, the name typed and the values of the model it starts from. Null with neither.
        // ###########################################################################################
        internal string? AiRequest()
        {
            string page = AppConfig.WikiPageUrl(AppConfig.WikiPageOscilloscopeModel);
            string plainPage = AppConfig.WikiPagePlainUrl(AppConfig.WikiPageOscilloscopeModel);

            if (this.EditModelPanel.IsVisible)
            {
                return this.EditedModelRow() is MainDocument.OscilloscopeRow row
                    ? ScopeModelAiRequest.Of(row.Brand, row.SeriesOrModel, row, null, page, plainPage)
                    : null;
            }

            int startFrom = this.StartFromComboBox.SelectedIndex;
            if (startFrom < 0 || startFrom >= this.thisStartFromModels.Count)
            {
                return null;
            }

            MainDocument.OscilloscopeRow similar = this.thisStartFromModels[startFrom];
            return ScopeModelAiRequest.Of(
                this.NewModelVendorTextBox.Text ?? string.Empty,
                this.NewModelNameTextBox.Text ?? string.Empty,
                similar,
                $"{similar.Brand.Trim()} {similar.SeriesOrModel.Trim()}",
                page,
                plainPage);
        }

        private async void OnCopyAiRequestClick(object? sender, RoutedEventArgs e)
        {
            try
            {
                if (this.AiRequest() is string request && TopLevel.GetTopLevel(this)?.Clipboard is { } clipboard)
                {
                    await clipboard.SetTextAsync(request);
                    this.AiRequestCopiedText.Text = TabOscilloscope.AiRequestCopied;
                }
            }
            catch (Exception ex)
            {
                this.AiRequestCopiedText.Text = "The clipboard could not be used just now - try again";
                Logger.Info($"Copying the request for an AI assistant failed - [{ex.Message}]");
            }
        }

        // ###########################################################################################
        // The edit panel on the user's own model named `vendor` + `model`: every box filled from it,
        // the answers of an earlier model's tries gone.
        // ###########################################################################################
        internal void ShowModelToEdit(string vendor, string model)
        {
            if (TabOscilloscope.OwnModelNamed(vendor, model) is not MainDocument.OscilloscopeRow row)
            {
                this.CloseModelEditor();
                return;
            }

            this.thisEditedModel = (row.Brand.Trim(), row.SeriesOrModel.Trim());

            this.ModelVendorTextBox.Text = row.Brand.Trim();
            this.ModelNameTextBox.Text = row.SeriesOrModel.Trim();
            this.ModelNameProblemText.IsVisible = false;

            foreach (ModelFieldRow fieldRow in this.thisModelFieldRows)
            {
                fieldRow.Box.Text = fieldRow.Field.Get(row);
                this.ShowChoice(fieldRow);
                fieldRow.Reply.IsVisible = false;
                ShowTrialMark(fieldRow, null);
                this.ShowFieldProblem(fieldRow, TabOscilloscope.IsKeptWhenWrong(fieldRow.Field) ? ScopeModelFields.ProblemOf(fieldRow.Field, fieldRow.Box.Text) : null);
            }

            // What the last test on this model said of its boxes (TabOscilloscope.TestResults.cs).
            this.ShowTestMarks();

            this.ModelEditorHeading.Text = $"{row.Brand.Trim()} {row.SeriesOrModel.Trim()}";
            this.ModelEditorIntro.Text = TabOscilloscope.EditModelIntro;
            this.ShowModelSent(row);
            this.DeleteModelConfirmPanel.IsVisible = false;
            this.DeleteModelButton.IsVisible = true;
            this.NewModelPanel.IsVisible = false;
            this.EditModelPanel.IsVisible = true;

            // The send panel, always under the model's buttons (owner request, 2026-11-07), filled for this model - a
            // message typed for another one does not go with it.
            this.SubmitModelMessageTextBox.Text = string.Empty;
            this.ShowSubmitPanel();

            this.OpenModelEditor("Edit my model");
        }

        // ###########################################################################################
        // The editor a screen of the strip, its tab named as what it shows, and shown (owner request, 2026-12-05: "When doing an
        // "Edit my model" I want this as its own seperate tab"). Closed, its tab goes and the log is shown.
        // ###########################################################################################
        private void OpenModelEditor(string tabLabel)
        {
            this.AiRequestCopiedText.Text = string.Empty;
            this.ModelEditorTabLabel.Text = tabLabel;
            this.ModelEditorTabButton.IsVisible = true;
            this.ShowOutputTab(OscilloscopeScreen.ModelEditor);
        }

        internal void CloseModelEditor()
        {
            this.thisEditedModel = null;
            bool wasShown = this.ModelEditorBorder.IsVisible;
            this.ModelEditorTabButton.IsVisible = false;

            if (wasShown)
            {
                this.ShowOutputTab(OscilloscopeScreen.CommunicationLog);
            }
        }

        // ###########################################################################################
        // A box left, or Enter: the value saved into the model - unless it is the value it has, or a
        // setting CRT could not use (held back, the reason under it). Escape puts the box back.
        // ###########################################################################################
        private void OnModelFieldKeyDown(ModelFieldRow row, KeyEventArgs e)
        {
            if (e.Key == Key.Enter)
            {
                this.CommitModelField(row);
                e.Handled = true;
            }
            else if (e.Key == Key.Escape && this.EditedModelRow() is MainDocument.OscilloscopeRow model)
            {
                row.Box.Text = row.Field.Get(model);
                this.ShowFieldProblem(row, TabOscilloscope.IsKeptWhenWrong(row.Field) ? ScopeModelFields.ProblemOf(row.Field, row.Box.Text) : null);
                e.Handled = true;
            }
        }

        private void CommitModelField(ModelFieldRow row)
        {
            if (this.EditedModelRowFollowingReload() is not MainDocument.OscilloscopeRow model)
            {
                return;
            }

            string value = row.Box.Text?.Trim() ?? string.Empty;
            string? problem = ScopeModelFields.ProblemOf(row.Field, value);

            this.ShowFieldProblem(row, problem);

            if (problem is not null && ScopeModelFields.IsHeldBackWhenWrong(row.Field))
            {
                return;
            }

            if (string.Equals(row.Field.Get(model), value, StringComparison.Ordinal))
            {
                return;
            }

            this.SaveEditedModel(OscilloscopeModelRules.With(model, copy => row.Field.Set(copy, value)));

            // What its frame said was of the command before - and what the last test said of it.
            this.FrameRow(row, null);

            // The model's port is the one "Connect" uses, as when a model is picked - but never under
            // a session, which the box's change would end (OnSeriesOrModelSelectionChanged's rule).
            if (row.Field.Key == ScopeModelFields.PortKey && !this.thisHasEstablishedOscilloscopeSession)
            {
                this.UseModelPort(value);
            }
        }

        // A value saved even when CRT cannot read it - a list of steps, a deep capture's - whose problem stays shown while it
        // is kept: one held back never is kept wrong, and a command's is the scope's business.
        private static bool IsKeptWhenWrong(ScopeModelField field) =>
            field.Kind is ScopeModelFieldKind.StepList or ScopeModelFieldKind.DeepCapture;

        private void ShowFieldProblem(ModelFieldRow row, string? problem)
        {
            row.Problem.Text = problem ?? string.Empty;
            row.Problem.IsVisible = problem is not null;
        }

        private void OnModelNameKeyDown(object? sender, KeyEventArgs e)
        {
            if (e.Key == Key.Enter)
            {
                this.CommitModelName();
                e.Handled = true;
            }
            else if (e.Key == Key.Escape && this.thisEditedModel is { } edited)
            {
                this.ModelVendorTextBox.Text = edited.Vendor;
                this.ModelNameTextBox.Text = edited.Model;
                this.ModelNameProblemText.IsVisible = false;
                e.Handled = true;
            }
        }

        // ###########################################################################################
        // A new name for the model - refused while another model has it (the reason stays under the
        // boxes, the boxes as typed); taken, the drop-downs show the model under it.
        // ###########################################################################################
        private void CommitModelName()
        {
            if (this.EditedModelRowFollowingReload() is not MainDocument.OscilloscopeRow model || this.thisEditedModel is not { } edited)
            {
                return;
            }

            string vendor = this.ModelVendorTextBox.Text?.Trim() ?? string.Empty;
            string name = this.ModelNameTextBox.Text?.Trim() ?? string.Empty;

            if (string.Equals(vendor, edited.Vendor, StringComparison.Ordinal) && string.Equals(name, edited.Model, StringComparison.Ordinal))
            {
                this.ModelNameProblemText.IsVisible = false;
                return;
            }

            IEnumerable<MainDocument.OscilloscopeRow> others = TabOscilloscope.EveryModel()
                .Where(other => !OscilloscopeModelRules.IsNamed(other, edited.Vendor, edited.Model));

            if (OscilloscopeModelRules.NameProblem(vendor, name, others) is string problem)
            {
                this.ModelNameProblemText.Text = problem;
                this.ModelNameProblemText.IsVisible = true;
                return;
            }

            this.ModelNameProblemText.IsVisible = false;
            this.MoveTestMarks(edited.Vendor, edited.Model, vendor, name);
            UserSettings.MoveDeepCaptureTestPassed(edited.Vendor, edited.Model, vendor, name);
            this.thisEditedModel = (vendor, name);
            this.SaveEditedModel(OscilloscopeModelRules.With(model, copy =>
            {
                copy.Brand = vendor;
                copy.SeriesOrModel = name;
            }), formerName: edited);

            this.RefreshModelLists(vendor, name);
            this.ModelEditorHeading.Text = $"{vendor} {name}";
        }

        // The model edited replaced by `changed` in the user's own models, and saved.
        private void SaveEditedModel(MainDocument.OscilloscopeRow changed, (string Vendor, string Model)? formerName = null)
        {
            (string Vendor, string Model) named = formerName ?? this.thisEditedModel!.Value;

            List<MainDocument.OscilloscopeRow> own = DataManager.OwnScopeModels
                .Select(model => OscilloscopeModelRules.IsNamed(model, named.Vendor, named.Model) ? changed : model)
                .ToList();

            Task<string?> save = DataManager.SaveOwnScopeModelsAsync(own);
            this.thisLastModelSave = save;

            // The workers read the selection's model from what was last published.
            this.PublishOscilloscopeSelectionInputs();
            _ = this.ShowSaveStateWhenDoneAsync(save);

            // A change since the suite went through makes that no longer so - the line follows, and
            // nothing else in the panel: the address typed there stays (code review, 2026-10-29).
            if (this.IsSubmitPanelShown)
            {
                this.ShowSubmitSuiteLine();
            }
        }

        private async Task ShowSaveStateWhenDoneAsync(Task<string?> save)
        {
            try
            {
                string? failure = await save;

                if (ReferenceEquals(save, this.thisLastModelSave))
                {
                    this.ShowSaveState(failure);
                }
            }
            catch (Exception ex)
            {
                Logger.Critical($"Saving your own oscilloscope models failed - [{ex}]");
                this.ShowSaveState(ex.Message);
            }
        }

        private void ShowSaveState(string? failure)
        {
            this.ModelEditorSaveStateText.Text = failure is null
                ? "Saved"
                : $"Could not save - {failure}. CRT keeps your change and tries again with the next one.";
            this.ModelEditorSaveStateText.IsVisible = true;
        }

        private void OnDeleteModelClick(object? sender, RoutedEventArgs e)
        {
            if (this.thisEditedModel is not { } edited)
            {
                return;
            }

            this.DeleteModelConfirmText.Text = $"Delete {edited.Vendor} {edited.Model}? It cannot be brought back.";
            this.DeleteModelConfirmPanel.IsVisible = true;
            this.DeleteModelButton.IsVisible = false;
        }

        private void OnKeepModelClick(object? sender, RoutedEventArgs e)
        {
            this.DeleteModelConfirmPanel.IsVisible = false;
            this.DeleteModelButton.IsVisible = true;
        }

        internal const string NotDeleted = "The model could not be deleted:";

        private async void OnConfirmDeleteModelClick(object? sender, RoutedEventArgs e)
        {
            // Guarded as a whole: an "async void" handler has no caller to take an exception.
            try
            {
                await this.DeleteEditedModelAsync();
            }
            catch (Exception ex)
            {
                Logger.Critical($"OnConfirmDeleteModelClick failed - [{ex}]");
                this.DeleteModelConfirmText.Text = $"{TabOscilloscope.NotDeleted} {ex.Message}";
            }
        }

        // ###########################################################################################
        // The model taken out of the user's own - and only once the file says so (code review,
        // 2026-10-29: the save's failure was dropped, the editor closed, and the model came back at
        // the next start unannounced). A delete that could not be written puts the model back in the
        // lists - the file still holds it - and says why where Delete was asked.
        // ###########################################################################################
        internal async Task DeleteEditedModelAsync()
        {
            if (this.thisEditedModel is not { } edited)
            {
                return;
            }

            IReadOnlyList<MainDocument.OscilloscopeRow> before = DataManager.OwnScopeModels;
            List<MainDocument.OscilloscopeRow> own = before
                .Where(model => !OscilloscopeModelRules.IsNamed(model, edited.Vendor, edited.Model))
                .ToList();

            Task<string?> save = DataManager.SaveOwnScopeModelsAsync(own);
            this.thisLastModelSave = save;

            if (await save is string failure)
            {
                DataManager.PutBackOwnScopeModels(before);
                this.DeleteModelConfirmText.Text = $"{TabOscilloscope.NotDeleted} {failure}";
                return;
            }

            this.CloseModelEditor();

            // Another model is shown now - picked by the drop-downs' own rule, so the session goes.
            this.PopulateVendorDropDown();
            this.ShowModelsOfSelectedVendor();
            this.FollowSelectionInModelEditor();
        }

        // ###########################################################################################
        // The drop-downs made again from the lists, `vendor` + `model` selected - keeping the session
        // (see the header): the selection handlers pick what UserSettings remembers, so that is set
        // first, and the models are shown even when the vendor's selection did not change.
        // ###########################################################################################
        private void RefreshModelLists(string vendor, string model)
        {
            UserSettings.SetLastOscilloscopeVendor(vendor);
            UserSettings.SetLastOscilloscopeSeriesForVendor(vendor, model);

            this.thisKeepsSessionThroughListRefresh = true;

            try
            {
                this.PopulateVendorDropDown();
                this.ShowModelsOfSelectedVendor();
            }
            finally
            {
                this.thisKeepsSessionThroughListRefresh = false;
            }

            this.PublishOscilloscopeSelectionInputs();
            this.FollowSelectionInModelEditor();
        }

        // ###########################################################################################
        // Try it: the command as its box holds it (committed first), on the session the tab has.
        // ###########################################################################################
        private async void OnTryItClick(ModelFieldRow row)
        {
            // Guarded as a whole: an "async void" handler has no caller to take an exception.
            try
            {
                await this.TryModelRowAsync(row);
            }
            catch (Exception ex)
            {
                Logger.Critical($"OnTryItClick failed - [{ex}]");
                this.ShowReply(row, new ScopeTrialOutcome(false, ex.Message));
            }
        }

        internal Task TryModelCommandAsync(ScopeCommand command) =>
            this.TryModelRowAsync(this.thisModelFieldRows.Single(candidate => candidate.Field.Command == command));

        internal Task TryModelValueAsync(string key) =>
            this.TryModelRowAsync(this.thisModelFieldRows.Single(candidate => candidate.Field.Key == key));

        private async Task TryModelRowAsync(ModelFieldRow row)
        {
            ScopeCommand? command = row.Field.Command;
            this.CommitModelField(row);

            if (this.EditedModelRowFollowingReload() is not MainDocument.OscilloscopeRow model)
            {
                return;
            }

            OscilloscopeSelectionSnapshot snapshot = this.CreateOscilloscopeSelectionSnapshot();

            if (!snapshot.HasActiveEstablishedSession)
            {
                this.ShowReply(row, new ScopeTrialOutcome(false, TabOscilloscope.NotConnectedReply));
                return;
            }

            // A command the scope does not know is often met with silence: the answer is waited for a shorter time than
            // the session's, but a picture can take a while - and so can setting every memory depth.
            TimeSpan limit = this.TrialAnswerLimitForTests ??
                             (command is ScopeCommand.DumpImage or ScopeCommand.QueryWaveformData || row.Field.Key == ScopeModelFields.DepthsKey
                                 ? TimeSpan.FromSeconds(30)
                                 : TimeSpan.FromSeconds(10));

            DispatcherTimer countdown = this.ShowWaitingFor(row, limit);
            this.AppendOutputLine("Debug", "---");
            this.AppendOutputLine("Debug", $"Try it - {row.Field.Label}:");

            ScopeTrialOutcome? outcome = null;
            string? failure = null;

            try
            {
                await this.RunWithEstablishedOscilloscopeSessionAsync(
                    snapshot,
                    async (scopeClient, _, cancellationToken) =>
                    {
                        using var limitSource = new CancellationTokenSource(limit);
                        using var linked = CancellationTokenSource.CreateLinkedTokenSource(limitSource.Token, cancellationToken);

                        try
                        {
                            outcome = command is { } sent
                                ? await ScopeCommandTrial.TryAsync(
                                    scopeClient,
                                    model,
                                    sent,
                                    line => this.AppendOutputLine("Debug", line),
                                    linked.Token).ConfigureAwait(false)
                                : await DeepValueTrial.TryAsync(
                                    new LoggedScopeClient(scopeClient, this.AppendOutputLine),
                                    model,
                                    row.Field.Key,
                                    linked.Token).ConfigureAwait(false);
                        }
                        catch (OperationCanceledException)
                        {
                            failure = "The scope did not answer in time. CRT let go of the connection, since the scope may still " +
                                      "answer later - check the command, and connect again.";
                            throw;
                        }
                        catch (Exception ex)
                        {
                            failure = $"{ex.Message} - CRT let go of the connection; connect again.";
                            throw;
                        }
                    },
                    CancellationToken.None,
                    writeWarnings: true,
                    // The Identify command is what connecting sends: one the scope left unanswered is never sent again on
                    // its own (thisAutomaticConnectHeld).
                    holdAutomaticConnectOnFailure: command == ScopeCommand.Identify);
            }
            finally
            {
                countdown.Stop();
            }

            this.ShowReply(row, outcome ?? new ScopeTrialOutcome(false, failure ?? TabOscilloscope.NotConnectedReply));
        }

        // How long "Try it" waits for an answer - for the tests, in place of its 10 seconds.
        internal TimeSpan? TrialAnswerLimitForTests { get; set; }

        // ###########################################################################################
        // WHILE "TRY IT" WAITS FOR THE SCOPE, ITS LINE COUNTS DOWN (owner report, 2026-11-07: "some seconds before it showed
        // anything. If there is a wait time here, then that needs to be visualized") - "Waiting for the scope to answer -
        // 7 s left", in the waiting color, no frame on the box until the outcome is in.
        // ###########################################################################################
        private DispatcherTimer ShowWaitingFor(ModelFieldRow row, TimeSpan limit)
        {
            DateTime ends = DateTime.UtcNow + limit;

            void Show()
            {
                int left = Math.Max(0, (int)Math.Ceiling((ends - DateTime.UtcNow).TotalSeconds));

                row.Reply.Text = TabOscilloscope.WaitingReply(left);
                row.Reply.Classes.Set("failed", false);
                row.Reply.Classes.Set("waiting", true);
                row.Reply.IsVisible = true;
            }

            ShowTrialMark(row, null);
            Show();

            var timer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(250) };
            timer.Tick += (_, _) => Show();
            timer.Start();
            return timer;
        }

        internal static string WaitingReply(int secondsLeft) => $"{TabOscilloscope.TryingReply} - {secondsLeft} s left";

        private void ShowReply(ModelFieldRow row, ScopeTrialOutcome outcome)
        {
            row.Reply.Text = outcome.Reply;
            row.Reply.Classes.Set("waiting", false);
            row.Reply.Classes.Set("failed", !outcome.Worked);
            row.Reply.IsVisible = true;

            // "Connect first" says nothing of the command: no frame for it.
            bool noOutcome = string.Equals(outcome.Reply, TabOscilloscope.NotConnectedReply, StringComparison.Ordinal);
            if (!noOutcome)
            {
                this.FrameRow(row, outcome.Worked);
            }
        }

        // ###########################################################################################
        // A command's box framed green or red by how its last test went (owner request, 2026-11-07: "if a test runs
        // successfully or fails, then it need to be visualized per task ... have the entire input field border in red
        // (and green if OK)") - "Try it", or the command's step of "Run full test suite". Null takes the frame away: the
        // box changed, or another model is shown.
        // ###########################################################################################
        private static void ShowTrialMark(ModelFieldRow row, bool? worked)
        {
            row.Box.Classes.Set("TrialPassed", worked == true);
            row.Box.Classes.Set("TrialFailed", worked == false);
            row.Choice?.Classes.Set("TrialPassed", worked == true);
            row.Choice?.Classes.Set("TrialFailed", worked == false);
        }

        // How a command's box is framed now - true green, false red, null none. For the tests.
        internal bool? TrialMarkForTests(ScopeCommand command) =>
            this.thisModelFieldRows.Single(row => row.Field.Command == command).Box.Classes switch
            {
                var classes when classes.Contains("TrialPassed") => true,
                var classes when classes.Contains("TrialFailed") => false,
                _ => null,
            };

        private void ClearTrialMarks()
        {
            foreach (ModelFieldRow row in this.thisModelFieldRows)
            {
                ShowTrialMark(row, null);
            }
        }

        // ###########################################################################################
        // "Run full test suite" marking the boxes as it goes - each command sent as it should be green, the one it
        // stopped at red. Only while the suite runs (thisMarkingSuite): the keyboard's palettes send the same
        // commands and say nothing of a model's test. Called on whichever thread the command ran on.
        // ###########################################################################################
        private volatile bool thisMarkingSuite;

        private void NoteSuiteCommand(ScopeCommand command, bool worked)
        {
            if (this.thisMarkingSuite)
            {
                this.NoteTestMark(ScopeModelFields.Of(command).Key, worked);
            }
        }

        internal void NoteSuiteCommandForTests(ScopeCommand command, bool worked)
        {
            if (this.thisTestMarks is null && this.thisEditedModel is { } edited)
            {
                this.StartTestMarks(edited.Vendor, edited.Model);
            }

            this.thisMarkingSuite = true;
            this.NoteSuiteCommand(command, worked);
            this.thisMarkingSuite = false;
        }

        // The Try it buttons follow the tab's own: off while a command runs. With nothing connected a
        // press says so under the command.
        private void SetTryItButtonsEnabled(bool isEnabled)
        {
            foreach (ModelFieldRow row in this.thisModelFieldRows)
            {
                if (row.TryIt is not null)
                {
                    row.TryIt.IsEnabled = isEnabled;
                }
            }
        }

        // The answer shown under a command's box - for a test.
        internal (string Text, bool Worked)? ReplyShownForTests(ScopeCommand command) =>
            this.ReplyShownForTests(ScopeModelFields.Of(command).Key);

        internal (string Text, bool Worked)? ReplyShownForTests(string key)
        {
            ModelFieldRow row = this.thisModelFieldRows.Single(candidate => candidate.Field.Key == key);

            return row.Reply.IsVisible ? (row.Reply.Text ?? string.Empty, !row.Reply.Classes.Contains("failed")) : null;
        }

        // The box of a value, its problem shown - for a test.
        internal (TextBox Box, string? Problem) FieldForTests(string key)
        {
            ModelFieldRow row = this.thisModelFieldRows.Single(candidate => candidate.Field.Key == key);

            return (row.Box, row.Problem.IsVisible ? row.Problem.Text : null);
        }

        private MainDocument.OscilloscopeRow? EditedModelRow() =>
            this.thisEditedModel is { } edited ? TabOscilloscope.OwnModelNamed(edited.Vendor, edited.Model) : null;

        // ###########################################################################################
        // The model edited, for something done to it - a box left, a name, Try it, a send. When no own
        // model has its name any more, a data check renamed or took it over and the tab has not
        // followed yet (it is told a moment after the lists change): it follows FIRST, so a change
        // typed meanwhile goes into the model as it is now named (code review, 2026-10-29: it was
        // dropped without a word, "Saved" still showing).
        // ###########################################################################################
        private MainDocument.OscilloscopeRow? EditedModelRowFollowingReload()
        {
            MainDocument.OscilloscopeRow? model = this.EditedModelRow();

            if (model is not null || this.thisEditedModel is null || this.thisIsFollowingReload)
            {
                return model;
            }

            this.FollowScopeModelsReloaded();
            return this.EditedModelRow();
        }

        // FollowScopeModelsReloaded is under way - a box left while it makes the drop-downs again does
        // not start it a second time.
        private bool thisIsFollowingReload;

        private static MainDocument.OscilloscopeRow? OwnModelNamed(string vendor, string model) =>
            DataManager.OwnScopeModels.FirstOrDefault(own => OscilloscopeModelRules.IsNamed(own, vendor, model));

        private static IEnumerable<MainDocument.OscilloscopeRow> EveryModel() =>
            DataManager.PublishedScopeModels.Concat(DataManager.OwnScopeModels);
    }
}
