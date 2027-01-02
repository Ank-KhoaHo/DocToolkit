namespace DocToolkit.Tests;

/// <summary>
/// A <c>rowspan</c> that reaches past the last row of its table, converted end to end.
///
/// <b>Measured 2026-08-17 over 181 real `.gov` pages, it was the most frequent conversion failure:
/// 14 pages could not be converted at all.</b> The parser indexed an accumulator with the rowspan,
/// unclamped. DocToolkit repaired the markup itself until HtmlToOpenXml 4.5.1 fixed it upstream;
/// these tests stayed, so a regression there fails here. Browsers clamp such a span to the rows
/// that exist, which is why real pages carry it.
/// </summary>
public class OverrunningRowSpanTests
{
    // ---- what it converts to -----------------------------------------------------------------------

    [Fact]
    public async Task TheDocumentThatUsedToCrash_NowConverts()
    {
        // The 46-byte reduction of the most frequent real-world failure in the corpus.
        var docx = await HtmlToDocxConverter.ConvertAsync(
            "<table><tr><td rowspan=\"2\"></td></tr></table>");

        Assert.NotEmpty(docx);
    }

    [Fact]
    public async Task TheCellContentSurvives()
    {
        // A conversion that succeeded by dropping the cell would pass every assertion above.
        var docx = await HtmlToDocxConverter.ConvertAsync(
            "<table><tr><td rowspan=\"5\">KEPT</td><td>ALSO-KEPT</td></tr></table>");

        var text = DocxEditor.ExtractText(docx);
        Assert.Contains("KEPT", text, StringComparison.Ordinal);
        Assert.Contains("ALSO-KEPT", text, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(1, 2)]
    [InlineData(1, 3)]
    [InlineData(1, 100)]     // the corpus really did carry rowspan="100"
    [InlineData(2, 3)]
    [InlineData(3, 4)]
    [InlineData(2, 103)]
    public async Task EveryOverrunningCombinationConverts(int rows, int span)
    {
        var docx = await HtmlToDocxConverter.ConvertAsync(Table(rows, span));

        Assert.NotEmpty(docx);
    }

    [Theory]
    [InlineData(1, 1)]
    [InlineData(2, 2)]
    [InlineData(4, 4)]
    public async Task EveryFittingCombinationStillConverts(int rows, int span)
    {
        // The control: a fix that mangled valid tables would satisfy the theory above.
        var docx = await HtmlToDocxConverter.ConvertAsync(Table(rows, span));

        Assert.NotEmpty(docx);
    }

    private static string Table(int rows, int span)
    {
        var sb = new System.Text.StringBuilder("<table>");
        for (var r = 0; r < rows; r++)
            sb.Append(r == 0 ? $"<tr><td rowspan=\"{span}\">c{r}</td></tr>" : $"<tr><td>c{r}</td></tr>");
        return sb.Append("</table>").ToString();
    }

    // ---- the structure the parser has to get right -------------------------------------------------

    [Fact]
    public async Task ASectionedTableThatOverrunsConverts()
    {
        // The parser sizes its accumulator PER TABLE PART, so a one-row thead overruns even when
        // the tbody below has plenty of rows.
        var docx = await HtmlToDocxConverter.ConvertAsync(
            "<table><thead><tr><td rowspan=\"9\">HEAD</td></tr></thead>"
            + "<tbody><tr><td>BODY</td></tr></tbody></table>");

        var text = DocxEditor.ExtractText(docx);
        Assert.Contains("HEAD", text, StringComparison.Ordinal);
        Assert.Contains("BODY", text, StringComparison.Ordinal);
    }

    [Fact]
    public async Task ANestedTableIsHandled()
    {
        // Nesting is what defeats every string-scanning approach to this, and the corpus is full of
        // it - the smallest real reproduction had the offending cell inside a nested table.
        var docx = await HtmlToDocxConverter.ConvertAsync(
            "<table><tr><td>OUTER<table><tr><td rowspan=\"4\">INNER</td></tr></table></td></tr></table>");

        var text = DocxEditor.ExtractText(docx);
        Assert.Contains("OUTER", text, StringComparison.Ordinal);
        Assert.Contains("INNER", text, StringComparison.Ordinal);
    }

    [Fact]
    public async Task TwoTablesWhereOnlyOneOverruns()
    {
        var docx = await HtmlToDocxConverter.ConvertAsync(
            "<table><tr><td>FINE</td></tr></table>"
            + "<table><tr><td rowspan=\"7\">BROKEN</td></tr></table>");

        var text = DocxEditor.ExtractText(docx);
        Assert.Contains("FINE", text, StringComparison.Ordinal);
        Assert.Contains("BROKEN", text, StringComparison.Ordinal);
    }

    // ---- robustness ---------------------------------------------------------------------------------

    [Fact]
    public async Task OrdinaryHtmlIsUnaffected()
    {
        var docx = await HtmlToDocxConverter.ConvertAsync(
            "<h1>Title</h1><p>Body</p><table><tr><td>a</td><td>b</td></tr></table>");

        Assert.Contains("Title", DocxEditor.ExtractText(docx), StringComparison.Ordinal);
    }
}
