using CRT.Mobile.Data;
using CRT.Mobile.KiCad;

namespace CRT.Mobile.ViewModels;

// ###########################################################################################
// ONE BOARD'S KiCad DATA AND THE NETS TRACED ON IT, shared by every picture of the board.
//
// The KiCad files are fetched and read once, the first time a picture showing a KiCad view is
// opened - a board's PCB file can be 45 MB, so never before - and kept while the board is open.
//
// A net traced by a tap stays traced on every picture of the board - the other side, the
// sheets - until it is tapped again or cleared, as the desktop CRT keeps its locked nets.
// ###########################################################################################
public sealed class BoardTraces : IDisposable
{
    private readonly DataClient data;
    private readonly BoardFile board;
    private readonly List<string> files;
    private readonly CancellationTokenSource closing = new();
    private readonly HashSet<string> traced = new(StringComparer.OrdinalIgnoreCase);
    private Task<KiCadProject>? loading;

    public BoardTraces(DataClient data, BoardFile board)
    {
        this.data = data;
        this.board = board;
        this.files = KiCadProject.FilesOf(board);
    }

    // Raised on the UI thread when a net is traced or let go.
    public event EventHandler? TracedChanged;

    // Whether the picture may show a KiCad view, before anything is fetched - a picture of none
    // fetches nothing.
    public bool MayShow(SchematicRow schematic) => KiCadProject.MayShowView(this.board, schematic, this.files);

    // The traced nets' normalised names.
    public IReadOnlySet<string> Traced => this.traced;

    // Tapping a traced net again lets it go.
    public void Toggle(string net)
    {
        if (!this.traced.Remove(net))
            this.traced.Add(net);

        this.TracedChanged?.Invoke(this, EventArgs.Empty);
    }

    public void ClearTraced()
    {
        if (this.traced.Count == 0)
            return;

        this.traced.Clear();
        this.TracedChanged?.Invoke(this, EventArgs.Empty);
    }

    // The board's KiCad data - fetched and read the first time it is asked for. A failed load is
    // tried again the next time.
    internal Task<KiCadProject> LoadAsync()
    {
        if (this.loading is { IsFaulted: false, IsCanceled: false } running)
            return running;

        return this.loading = this.FetchAndReadAsync();
    }

    private async Task<KiCadProject> FetchAndReadAsync()
    {
        CancellationToken cancel = this.closing.Token;
        string[] paths = await Task.WhenAll(this.files.Select(name => this.data.GetFileAsync(this.board, name, cancel)));
        var named = this.files.Zip(paths, (name, path) => (name, path)).ToList();

        return await Task.Run(() => KiCadProject.Load(named, cancel), cancel);
    }

    public void Dispose() => this.closing.Cancel();
}
