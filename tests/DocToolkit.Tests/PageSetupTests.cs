using Xunit;

namespace DocToolkit.Tests;

/// <summary>
/// <see cref="PageSetup"/> on its own — geometry and validation, with no document built.
///
/// The XML and PDF ends of the chain are <c>PageSetupOutputTests</c>. Keeping them apart is what
/// lets these run without OpenXml and lets those assert on bytes rather than on properties.
/// </summary>
public class PageSetupTests
{
    // ISO A4 is 210 x 297 mm = 595.2756 x 841.8898 pt. The one-decimal values are what land on
    // Word's own 11906 x 16838 twentieths; whole points would not.
    [Fact]
    public void A4_IsPortraitIsoA4WithOneInchMargins()
    {
        var page = PageSetup.A4;

        Assert.Equal(595.3, page.WidthPoints, 3);
        Assert.Equal(841.9, page.HeightPoints, 3);
        Assert.Equal(72, page.TopPoints, 3);
        Assert.Equal(72, page.RightPoints, 3);
        Assert.Equal(72, page.BottomPoints, 3);
        Assert.Equal(72, page.LeftPoints, 3);
    }

    [Fact]
    public void Letter_IsPortraitUsLetterWithOneInchMargins()
    {
        var page = PageSetup.Letter;

        Assert.Equal(612, page.WidthPoints, 3);
        Assert.Equal(792, page.HeightPoints, 3);
        Assert.Equal(72, page.TopPoints, 3);
    }

    [Fact]
    public void Custom_KeepsTheGivenSizeAndDefaultsMarginsToOneInch()
    {
        var page = PageSetup.Custom(300, 400);

        Assert.Equal(300, page.WidthPoints, 3);
        Assert.Equal(400, page.HeightPoints, 3);
        Assert.Equal(72, page.LeftPoints, 3);
    }

    [Fact]
    public void Landscape_SwapsWidthAndHeightAndLeavesMarginsAlone()
    {
        var page = PageSetup.A4.WithMargins(10, 20, 30, 40).Landscape();

        Assert.Equal(841.9, page.WidthPoints, 3);
        Assert.Equal(595.3, page.HeightPoints, 3);
        Assert.Equal(10, page.TopPoints, 3);
        Assert.Equal(20, page.RightPoints, 3);
        Assert.Equal(30, page.BottomPoints, 3);
        Assert.Equal(40, page.LeftPoints, 3);
    }

    // Landscape() makes the long side horizontal; it does not swap blindly. Calling it twice stays
    // landscape (issue #581): an implementation that swapped every call would return to portrait,
    // and this test is the one that tells the two apart.
    [Fact]
    public void Landscape_TwiceStaysLandscape()
    {
        var page = PageSetup.A4.Landscape().Landscape();

        Assert.Equal(841.9, page.WidthPoints, 3);
        Assert.Equal(595.3, page.HeightPoints, 3);
    }

    // A caller handed a page they did not build can call Landscape() without first asking which way
    // it faces. An already-landscape page comes back as it is, margins and all.
    [Fact]
    public void Landscape_OnALandscapePage_ReturnsItUnchanged()
    {
        var page = PageSetup.Custom(800, 600).WithMargins(10, 20, 30, 40);

        Assert.Same(page, page.Landscape());
    }

    // A square page has no longer side, so it has no orientation to change. Assert.Same, not equal
    // dimensions: a swap of a square gives the same numbers, and only identity shows it was not
    // swapped — which is what separates "width > height" from "width >= height" in the check.
    [Fact]
    public void Landscape_OnASquarePage_ReturnsItUnchanged()
    {
        var page = PageSetup.Custom(500, 500).WithMargins(10, 20, 30, 40);

        Assert.Same(page, page.Landscape());
    }

    [Fact]
    public void Landscape_DoesNotMutateTheOriginal()
    {
        var portrait = PageSetup.A4;

        _ = portrait.Landscape();

        Assert.Equal(595.3, portrait.WidthPoints, 3);
    }

    [Fact]
    public void WithMargins_UniformSetsAllFour()
    {
        var page = PageSetup.A4.WithMargins(36);

        Assert.Equal(36, page.TopPoints, 3);
        Assert.Equal(36, page.RightPoints, 3);
        Assert.Equal(36, page.BottomPoints, 3);
        Assert.Equal(36, page.LeftPoints, 3);
    }

    // The four-argument order is top, right, bottom, left - clockwise from the top, as CSS does it.
    // Getting it wrong produces a document that opens fine and is laid out wrongly, so the order is
    // asserted with four distinct values rather than left to the doc comment.
    [Fact]
    public void WithMargins_FourArgumentsAreTopRightBottomLeftClockwise()
    {
        var page = PageSetup.A4.WithMargins(1, 2, 3, 4);

        Assert.Equal(1, page.TopPoints, 3);
        Assert.Equal(2, page.RightPoints, 3);
        Assert.Equal(3, page.BottomPoints, 3);
        Assert.Equal(4, page.LeftPoints, 3);
    }

    [Fact]
    public void WithMargins_KeepsTheSize()
    {
        var page = PageSetup.Custom(300, 400).WithMargins(10);

        Assert.Equal(300, page.WidthPoints, 3);
        Assert.Equal(400, page.HeightPoints, 3);
    }

    [Fact]
    public void WithMargins_DoesNotMutateTheOriginal()
    {
        var original = PageSetup.A4;

        _ = original.WithMargins(10);

        Assert.Equal(72, original.TopPoints, 3);
    }

    // =============================================================================================
    // The private With(...) helper's header slots (B13).
    //
    // Found by mutation testing rather than by reading: three surviving mutants sat on
    // `header ?? Header, footer ?? Footer` and nothing killed them. The helper's own doc comment
    // says "a derived PageSetup that silently dropped the header would be the exact failure this
    // library refuses" — and no test proved it, so the claim was decoration.
    //
    // Every `With*` method routes through that helper, so one wrong ?? there quietly loses a header
    // on any subsequent call. The three tests below kill the three mutants: swapping either operand,
    // and dropping the fallback entirely.
    // =============================================================================================

    [Fact]
    public void WithFooter_KeepsAHeaderThatWasAlreadySet()
    {
        // Kills the "remove right" mutant: `header ?? Header` becoming plain `header` would null the
        // header here, because With() is called with only the footer named.
        var page = PageSetup.A4
            .WithHeader(DocxHeader.Text("Contoso Ltd"))
            .WithFooter(DocxHeader.Text("Page 1"));

        Assert.NotNull(page.Header);
        Assert.NotNull(page.Footer);
    }

    [Fact]
    public void WithHeader_KeepsAFooterThatWasAlreadySet()
    {
        var page = PageSetup.A4
            .WithFooter(DocxHeader.Text("Page 1"))
            .WithHeader(DocxHeader.Text("Contoso Ltd"));

        Assert.NotNull(page.Header);
        Assert.NotNull(page.Footer);
    }

    [Fact]
    public void CallingWithHeaderTwiceKeepsTheSecondNotTheFirst()
    {
        // Kills both operand-swap mutants: `Header ?? header` would keep the FIRST header, because
        // by the second call the existing one is non-null and would win.
        var page = PageSetup.A4
            .WithHeader(DocxHeader.Text("First"))
            .WithHeader(DocxHeader.Text("Second"))
            .WithFooter(DocxHeader.Text("Alpha"))
            .WithFooter(DocxHeader.Text("Beta"));

        // Asserting the VALUE, not merely that a header exists — a swap leaves a header in place,
        // just the wrong one, so a null check would pass against the bug.
        var docx = DocxEditor.Create(new[] { DocxBlock.Paragraph("Body.") }, page);
        var text = DocxEditor.ExtractText(docx, includeHeadersAndFooters: true);

        Assert.Contains("Second", text, StringComparison.Ordinal);
        Assert.Contains("Beta", text, StringComparison.Ordinal);
        Assert.DoesNotContain("First", text, StringComparison.Ordinal);
        Assert.DoesNotContain("Alpha", text, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(0, 400)]
    [InlineData(-1, 400)]
    [InlineData(300, 0)]
    [InlineData(300, -1)]
    [InlineData(double.NaN, 400)]
    [InlineData(300, double.NaN)]
    public void Custom_RejectsNonPositiveOrNaNDimensions(double width, double height)
    {
        Assert.Throws<ArgumentOutOfRangeException>(() => PageSetup.Custom(width, height));
    }

    // Width x 20 must fit the integer the OOXML attributes hold. Without this the value silently
    // wraps and the document is schema-invalid rather than rejected - the same failure
    // ImageInspector needed an overflow guard for.
    [Theory]
    [InlineData(double.MaxValue, 400)]
    [InlineData(300, double.MaxValue)]
    [InlineData(double.PositiveInfinity, 400)]
    public void Custom_RejectsDimensionsThatOverflowTwentiethsOfAPoint(double width, double height)
    {
        Assert.Throws<ArgumentOutOfRangeException>(() => PageSetup.Custom(width, height));
    }

    [Fact]
    public void TheRangeMessagesNameTheUpperLimit()
    {
        // C51: the upper limit is not something a caller can guess - it is int.MaxValue twentieths
        // of a point, because that is what the OOXML attribute holds - so the message is the only
        // place they learn it. Pinned per message: the two are separate strings.
        var limit = (int.MaxValue / 20d).ToString(System.Globalization.CultureInfo.InvariantCulture);

        var size = Assert.Throws<ArgumentOutOfRangeException>(() => PageSetup.Custom(double.MaxValue, 400));
        Assert.Contains("Page dimensions", size.Message, StringComparison.Ordinal);
        Assert.Contains($"no more than {limit} points", size.Message, StringComparison.Ordinal);

        var margin = Assert.Throws<ArgumentOutOfRangeException>(() => PageSetup.A4.WithMargins(double.MaxValue));
        Assert.Contains("Margins", margin.Message, StringComparison.Ordinal);
        Assert.Contains($"no more than {limit} points", margin.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void Custom_NamesTheOffendingParameter()
    {
        var ex = Assert.Throws<ArgumentOutOfRangeException>(() => PageSetup.Custom(0, 400));

        Assert.Equal("widthPoints", ex.ParamName);
    }

    [Theory]
    [InlineData(-1, 0, 0, 0, "topPoints")]
    [InlineData(0, -1, 0, 0, "rightPoints")]
    [InlineData(0, 0, -1, 0, "bottomPoints")]
    [InlineData(0, 0, 0, -1, "leftPoints")]
    [InlineData(double.NaN, 0, 0, 0, "topPoints")]
    public void WithMargins_RejectsNegativeOrNaNMarginsAndNamesTheParameter(
        double top, double right, double bottom, double left, string expectedParam)
    {
        var ex = Assert.Throws<ArgumentOutOfRangeException>(
            () => PageSetup.A4.WithMargins(top, right, bottom, left));

        Assert.Equal(expectedParam, ex.ParamName);
    }

    [Fact]
    public void WithMargins_UniformRejectsANegativeValue()
    {
        Assert.Throws<ArgumentOutOfRangeException>(() => PageSetup.A4.WithMargins(-1));
    }

    // A margin pair wider than the page produces a document that opens and renders blank. Nothing
    // downstream errors, so this is the only place it can be caught.
    [Fact]
    public void WithMargins_RejectsHorizontalMarginsThatLeaveNoContentArea()
    {
        var page = PageSetup.Custom(100, 400);

        var ex = Assert.Throws<ArgumentException>(() => page.WithMargins(0, 60, 0, 40));

        Assert.Contains("left", ex.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("right", ex.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void WithMargins_RejectsVerticalMarginsThatLeaveNoContentArea()
    {
        var page = PageSetup.Custom(400, 100);

        var ex = Assert.Throws<ArgumentException>(() => page.WithMargins(60, 0, 40, 0));

        Assert.Contains("top", ex.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("bottom", ex.Message, StringComparison.OrdinalIgnoreCase);
    }

    // Landscape() swaps the dimensions under margins that were valid in portrait, so it has to
    // re-check rather than assume. A tall page with big vertical margins becomes a short one.
    [Fact]
    public void Landscape_RejectsASwapThatLeavesNoContentArea()
    {
        var page = PageSetup.Custom(100, 400).WithMargins(150, 0, 150, 0);

        Assert.Throws<ArgumentException>(() => page.Landscape());
    }

    [Fact]
    public void ToString_NamesTheSizeAndMargins()
    {
        Assert.Equal("595.3 x 841.9 pt, margins 72/72/72/72 pt", PageSetup.A4.ToString());
    }

    // The exact ceiling. `value > MaxPoints` mutated to `>=` survives unless something sits ON the
    // boundary - and the boundary is the whole point of the guard, since one twentieth of a point
    // further overflows the integer the OOXML attribute holds.
    [Fact]
    public void Custom_AcceptsExactlyTheLargestRepresentableSize()
    {
        const double Max = int.MaxValue / 20d;

        var page = PageSetup.Custom(Max, Max);

        Assert.Equal(Max, page.WidthPoints, 3);
    }

    [Fact]
    public void WithMargins_AcceptsExactlyTheLargestRepresentableMargin()
    {
        const double Max = int.MaxValue / 20d;

        // A margin at the ceiling needs a page larger still, or the content-area check fires first
        // and this would pass for the wrong reason.
        var page = PageSetup.Custom(Max, Max).WithMargins(0, Max / 4, 0, Max / 4);

        Assert.Equal(Max / 4, page.RightPoints, 3);
    }


    // =============================================================================================
    // The margin ceiling, from ON the boundary.
    // =============================================================================================

    /// <summary>
    /// <c>RequireMargin</c> rejects <c>value &gt; MaxPoints</c>. Mutation turned that into
    /// <c>&gt;=</c> and nothing failed, because every margin any test passes is far below the
    /// ceiling - and a boundary is only tested by something sitting exactly on it.
    ///
    /// A margin exactly on the ceiling cannot actually be accepted by anything, because
    /// <c>RequireContentArea</c> runs next and two margins of <c>MaxPoints</c> leave no content
    /// area on any page - the page itself is capped at <c>MaxPoints</c> too. So the assertion is
    /// not "it is accepted" but "it is rejected for the RIGHT reason".
    ///
    /// That distinction is the test. On the boundary the original reaches
    /// <c>RequireContentArea</c> and raises <c>ArgumentException</c>; the mutant stops one step
    /// earlier at <c>RequireMargin</c> and raises <c>ArgumentOutOfRangeException</c>. xUnit's
    /// <c>Assert.Throws&lt;T&gt;</c> matches the type exactly rather than by assignability, so the
    /// derived type fails the assertion - which is what makes the two paths distinguishable at all.
    /// </summary>
    [Fact]
    public void AMarginExactlyOnTheCeilingIsNotRejectedAsOutOfRange()
    {
        const double max = int.MaxValue / 20d;

        var ex = Assert.Throws<ArgumentException>(
            () => PageSetup.Custom(max, max).WithMargins(max));

        Assert.Equal("left", ex.ParamName);
        Assert.Contains("no content area", ex.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ByDefaultThereIsNoHeaderAndNoDistinctFirstPage()
    {
        var page = PageSetup.A4;

        Assert.Null(page.Header);
        Assert.Null(page.Footer);
        Assert.False(page.HasDistinctFirstPage);
    }

    [Fact]
    public void WithHeaderReturnsANewInstanceAndLeavesTheOriginalAlone()
    {
        var original = PageSetup.A4;

        var withHeader = original.WithHeader(DocxHeader.Text("Contoso"));

        Assert.Null(original.Header);
        Assert.NotNull(withHeader.Header);
        Assert.Equal("Contoso", withHeader.Header!.ToString());
    }

    [Fact]
    public void WithFirstPageTurnsOnTheDistinctFirstPageEvenWhenBothAreNull()
    {
        // Calling it at all is the switch. Both null means page one carries neither, which is
        // exactly a title page - and is why null cannot mean "inherit".
        var page = PageSetup.A4.WithHeader(DocxHeader.Text("running")).WithFirstPage(null, null);

        Assert.True(page.HasDistinctFirstPage);
        Assert.Null(page.FirstPageHeader);
        Assert.Null(page.FirstPageFooter);
        Assert.NotNull(page.Header);
    }

    // The trap: every other With* method builds a NEW PageSetup, so any of them could drop the
    // header on the floor. A caller who sets a header and then rotates the page would silently
    // lose it.
    [Fact]
    public void TheOtherWithMethodsPreserveTheHeaderAndFooter()
    {
        var page = PageSetup.A4
            .WithHeader(DocxHeader.Text("H"))
            .WithFooter(DocxHeader.Text("F"))
            .WithFirstPage(DocxHeader.Text("first"), null);

        foreach (var derived in new[] { page.Landscape(), page.WithMargins(36), page.WithMargins(10, 20, 30, 40) })
        {
            Assert.Equal("H", derived.Header?.ToString());
            Assert.Equal("F", derived.Footer?.ToString());
            Assert.Equal("first", derived.FirstPageHeader?.ToString());
            Assert.True(derived.HasDistinctFirstPage);
        }
    }

    // Every WithHeader/WithFooter call above is made either on PageSetup.A4 directly or BEFORE
    // WithFirstPage in the chain, so none of them exercises the private With() helper with
    // FirstPageHeader/FirstPageFooter/HasDistinctFirstPage already set. That is the one ordering
    // TheOtherWithMethodsPreserveTheHeaderAndFooter cannot reach - it calls WithFirstPage LAST. If
    // With() ever reverted those three to null, null, false, this suite would still pass without
    // this test.
    [Fact]
    public void WithHeaderAndWithFooterAfterWithFirstPagePreserveTheFirstPageState()
    {
        var page = PageSetup.A4
            .WithFirstPage(DocxHeader.Text("first header"), DocxHeader.Text("first footer"))
            .WithHeader(DocxHeader.Text("H"))
            .WithFooter(DocxHeader.Text("F"));

        Assert.Equal("H", page.Header?.ToString());
        Assert.Equal("F", page.Footer?.ToString());
        Assert.Equal("first header", page.FirstPageHeader?.ToString());
        Assert.Equal("first footer", page.FirstPageFooter?.ToString());
        Assert.True(page.HasDistinctFirstPage);
    }

    [Fact]
    public void WithHeaderRejectsNull()
    {
        Assert.Equal("header",
            Assert.Throws<ArgumentNullException>(() => PageSetup.A4.WithHeader(null!)).ParamName);
        Assert.Equal("footer",
            Assert.Throws<ArgumentNullException>(() => PageSetup.A4.WithFooter(null!)).ParamName);
    }
}
