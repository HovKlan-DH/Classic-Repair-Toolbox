using System.Xml.Linq;
using CRT.Mobile.Logic;
using CRT.Mobile.Tests.Shared;

namespace CRT.Mobile.Tests.Logic;

public sealed class LicencesTests
{
    // Every package the app is built with is either shown on the About page - as the licence
    // named - or said here not to ship. A package added to Directory.Packages.props fails the
    // test below until it is one or the other.
    private static readonly Dictionary<string, string> ShownAs = new()
    {
        ["Avalonia"] = "Avalonia",
        ["Avalonia.Themes.Fluent2"] = "Avalonia",
        ["Avalonia.iOS"] = "Avalonia",
        ["Avalonia.Android"] = "Avalonia",
        ["Avalonia.Fonts.Inter"] = "Inter (the font)",
        ["CommunityToolkit.Mvvm"] = "CommunityToolkit.Mvvm",
    };

    private static readonly HashSet<string> NotShipped =
    [
        "Avalonia.Desktop",              // the desktop preview, never shipped
        "Avalonia.Headless",             // the tests
        "AvaloniaUI.DiagnosticsSupport", // Debug builds only
        "Microsoft.NET.Test.Sdk",
        "xunit.v3.mtp-off",
        "xunit.runner.visualstudio",
    ];

    // The app's own licence first - the repository's LICENSE, the GNU GPL v3 with the app store
    // permission - and every licence listed is in the app.
    [Fact]
    public void Every_licence_listed_is_in_the_app_and_the_apps_own_comes_first()
    {
        foreach (DeviceWords device in new[] { DeviceWords.Apple, DeviceWords.Android })
        {
            IReadOnlyList<Licence> licences = Licences.On(device);
            Assert.All(licences, licence => Assert.True(licence.Text.Length > 500, $"{licence.Name} has no text in the app."));
            Assert.Equal((device.AppName, "CRT.Mobile.LICENSE"), (licences[0].Name, licences[0].ResourceName));
        }

        string own = Licences.On(DeviceWords.Apple)[0].Text;
        Assert.Equal(File.ReadAllText(Repository.PathOf("LICENSE")), own);
        Assert.Contains("GNU GENERAL PUBLIC LICENSE", own);
        Assert.Contains("Version 3, 29 June 2007", own);
        Assert.Contains("ADDITIONAL PERMISSION UNDER GNU GPL VERSION 3 SECTION 7", own);
    }

    // *** A PACKAGE SHIPPED WITHOUT ITS LICENCE SHOWN (owner request, 2026-12-11). *** The
    // licences of what the app is built with go with every copy of it.
    [Fact]
    public void Every_package_the_app_ships_with_has_its_licence_shown()
    {
        XDocument props = XDocument.Load(Repository.PathOf("Directory.Packages.props"));
        List<string> packages = props.Descendants("PackageVersion").Select(p => (string)p.Attribute("Include")!).ToList();

        Assert.NotEmpty(packages);
        Assert.All(packages, package => Assert.True(
            LicencesTests.ShownAs.ContainsKey(package) || LicencesTests.NotShipped.Contains(package),
            $"{package} is new: show its licence (Licences/, Licences.On, THIRD-PARTY-NOTICES.md) or say it does not ship."));

        foreach (DeviceWords device in new[] { DeviceWords.Apple, DeviceWords.Android })
            Assert.All(LicencesTests.ShownAs.Values, name => Assert.Contains(Licences.On(device), licence => licence.Name == name));
    }

    // Each system's own parts on that system alone: what the other is built with is not in the app.
    [Fact]
    public void Each_system_shows_what_the_app_is_built_with_there()
    {
        List<string> apple = Licences.On(DeviceWords.Apple).Select(licence => licence.Name).ToList();
        List<string> android = Licences.On(DeviceWords.Android).Select(licence => licence.Name).ToList();

        Assert.Equal(["Classic Repair Toolbox for iPhone and iPad", ".NET for iOS"], apple.Except(android));
        Assert.Equal(["Classic Repair Toolbox for Android", ".NET for Android", "AndroidX and Kotlin"], android.Except(apple));
        Assert.Contains("Apache License Version 2.0, January 2004", Licences.Paragraphs(Licences.Read("CRT.Mobile.Licences.AndroidX.txt")).Single(p => p.StartsWith("Apache License", StringComparison.Ordinal)));
    }

    // A licence's lines, broken at about 80 characters, are joined into paragraphs the phone
    // wraps; a list item, a copyright line or an address keeps a line of its own, a rule of
    // dashes parts paragraphs, and a line that merely begins with "Inc." or "COPYRIGHT HOLDERS"
    // is joined.
    [Fact]
    public void A_licences_hard_wrapped_lines_are_joined_into_paragraphs()
    {
        string text =
            "                    GNU GENERAL PUBLIC LICENSE\n" +
            "                       Version 3, 29 June 2007\n\r\n" +
            "  The licenses for most software are designed\r\n" +
            "to take away your freedom, made by Xamarin,\n" +
            "Inc. and its affiliates.\n\n" +
            "Copyright (c) 2015-2016 Xamarin, Inc.\n" +
            "Copyright (c) 2017-2018 Microsoft Corporation.\n" +
            "-----------------------------------------------\n" +
            "Redistribution is permitted provided that:\n" +
            "*       Redistributions of source code must retain\n" +
            "        the above notice.\n" +
            "  a) The work must carry notices.\n" +
            "1. Definitions follow, see\n" +
            "https://example.com/terms\n\n\n" +
            "IN NO EVENT SHALL THE AUTHORS OR\n" +
            "COPYRIGHT HOLDERS BE LIABLE.\n" +
            "Copyright 2020 The Inter Project Authors\n";

        Assert.Equal(
            [
                "GNU GENERAL PUBLIC LICENSE Version 3, 29 June 2007",
                "The licenses for most software are designed to take away your freedom, made by Xamarin, Inc. and its affiliates.",
                "Copyright (c) 2015-2016 Xamarin, Inc.\nCopyright (c) 2017-2018 Microsoft Corporation.",
                "Redistribution is permitted provided that:\n*       Redistributions of source code must retain the above notice.\na) The work must carry notices.\n1. Definitions follow, see\nhttps://example.com/terms",
                "IN NO EVENT SHALL THE AUTHORS OR COPYRIGHT HOLDERS BE LIABLE.\nCopyright 2020 The Inter Project Authors",
            ],
            Licences.Paragraphs(text));
    }

    // Notices copied from source code, as SkiaSharp's are: "#" headings, "//" lines and the
    // " * " of a /* comment */ go, and its lines are joined as any - a "*" outside one is a list.
    [Fact]
    public void A_notice_copied_from_source_code_loses_its_comment_marks()
    {
        string text =
            "################################################################################\n" +
            "# ANGLE\n" +
            "# https://github.com/Microsoft/angle\n" +
            "################################################################################\n\n" +
            "// Copyright (C) 2002-2013 The ANGLE Project Authors.\n" +
            "//\n" +
            "// Redistribution and use in source and binary\n" +
            "// forms are permitted.\n\n" +
            "/* ***** BEGIN LICENSE BLOCK *****\n" +
            " * The contents of this file are subject to the Mozilla\n" +
            " * Public License Version 1.1.\n" +
            " *\n" +
            " * Contributor(s):\n" +
            " *   Chris Saari\n" +
            " */\n" +
            "* A list item after it.\n";

        Assert.Equal(
            [
                "ANGLE\nhttps://github.com/Microsoft/angle",
                "Copyright (C) 2002-2013 The ANGLE Project Authors.",
                "Redistribution and use in source and binary forms are permitted.",
                "***** BEGIN LICENSE BLOCK ***** The contents of this file are subject to the Mozilla Public License Version 1.1.",
                "Contributor(s): Chris Saari",
                "* A list item after it.",
            ],
            Licences.Paragraphs(text));
    }
}
