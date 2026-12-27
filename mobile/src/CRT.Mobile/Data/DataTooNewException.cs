namespace CRT.Mobile.Data;

// A main or board file of a format version this app does not read yet: a later desktop CRT
// changed something in it, and only an update of the app can show it.
public sealed class DataTooNewException(string what, int version)
    : Exception($"{what} needs a newer version of this app (its data is format {version}; this version reads format {DataTree.FormatVersion}). Please update the app.");
