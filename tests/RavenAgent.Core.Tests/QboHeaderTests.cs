using RavenAgent.Core;
using Xunit;

namespace RavenAgent.Core.Tests;

public class QboHeaderTests
{
    static QboHeader.Item I(string name, double top, double left) => new(name, top, left);

    [Fact]
    public void PicksTheCompanyFromTheAccountantHeader()
    {
        var items = new[]
        {
            I("Skip to main content", 0, 0), I("Intuit QuickBooks", 10, 10), I("Clerical Guru Inc", 14, 120),
            I("Chicago Men's Center Inc", 14, 320), I("Search", 14, 700), I("Notifications", 14, 1100), I("Help", 14, 1150),
            I("Raven Pick", 14, 1200), I("Dashboards", 160, 10), I("Transactions", 200, 10),
        };
        Assert.Equal("Chicago Men's Center Inc", QboHeader.Company(items, new[] { "Clerical Guru", "Raven" }));
    }

    [Fact]
    public void SingleWordCompaniesStillCount()
    {
        var items = new[] { I("Menu", 10, 10), I("Fabcast", 12, 60), I("Search", 12, 400), I("Settings", 12, 900) };
        Assert.Equal("Fabcast", QboHeader.Company(items));
    }

    [Fact]
    public void CleansSwitcherWording()
    {
        var items = new[] { I("Current client: Koplin Construction", 12, 300) };
        Assert.Equal("Koplin Construction", QboHeader.Company(items));
    }

    [Fact]
    public void NothingButQuickBooksButtonsMeansNoCompany()
    {
        var items = new[] { I("Search", 10, 10), I("Help", 10, 50), I("+ New", 10, 90), I("My apps", 10, 140), I("Notifications (3)", 10, 200) };
        Assert.Null(QboHeader.Company(items));
    }

    [Fact]
    public void BandCoversTopBarAndTopOfMenuOnly()
    {
        Assert.True(QboHeader.InBand(50, 900, 0, 0));    // top bar
        Assert.True(QboHeader.InBand(200, 40, 0, 0));    // top of the left menu
        Assert.False(QboHeader.InBand(200, 600, 0, 0));  // page content
        Assert.False(QboHeader.InBand(400, 40, 0, 0));   // lower in the menu
    }

    [Fact]
    public void BandTextLetsTheMatcherSeeTheHeaderOnly()
    {
        var text = QboHeader.BandText(new[] { I("B", 12, 300), I("A", 12, 10), I("A", 12, 10) });
        Assert.Equal("A\nB", text);
    }
}
