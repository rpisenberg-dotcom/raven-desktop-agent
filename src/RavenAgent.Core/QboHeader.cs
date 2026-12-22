using System.Text.RegularExpressions;

namespace RavenAgent.Core;

/// <summary>
/// QuickBooks Online: whose books are open is shown at the top of the page (the client switcher in
/// QuickBooks Online Accountant, or the company name at the top of the left menu). Everything below
/// that band is vendors, customers and payees, which say nothing about whose books these are.
/// </summary>
public static class QboHeader
{
    public sealed record Item(string Name, double Top, double Left);

    /// <summary>Height of the top bar, and of the top of the left menu, measured from the top of the page.</summary>
    public const double TopBand = 130, MenuBand = 230, MenuWidth = 300;

    public static bool InBand(double top, double left, double docTop, double docLeft) =>
        top - docTop < TopBand || (left - docLeft < MenuWidth && top - docTop < MenuBand);

    // QuickBooks' own buttons and menu entries, never a company
    static readonly HashSet<string> Ui = new(StringComparer.OrdinalIgnoreCase)
    {
        "search", "help", "settings", "notifications", "new", "+ new", "create", "create actions", "menu", "my apps", "apps",
        "app center", "accountant tools", "go to quickbooks", "go to client's quickbooks", "your practice", "your books",
        "intuit", "quickbooks", "quickbooks online", "quickbooks online accountant", "intuit assist", "qb assist", "ai agents",
        "feedback", "gift", "profile", "sign out", "close", "back", "dashboard", "dashboards", "home", "bookmarks", "feed",
        "business feed", "get things done", "business overview", "transactions", "sales", "expenses", "expenses & bills",
        "customers", "customers & leads", "vendors", "payroll", "team", "time", "projects", "inventory", "reports", "taxes",
        "sales tax", "lending", "banking", "bank transactions", "my accountant", "integrations", "commerce", "bookkeeping",
        "accounting", "chart of accounts", "reconcile", "all apps", "pinned", "more", "customize", "collapse", "expand",
        "collapse navigation", "expand navigation", "open navigation", "chat", "messages", "accountant", "clients", "work",
        "proadvisor", "practice", "firm", "switch company", "switch client", "recent", "recent transactions", "favorites",
        "privacy", "terms", "skip to main content", "main navigation", "navigation", "toolbar", "user menu", "account",
        "manage your intuit account", "what's new", "learn", "community", "contact us", "assistant", "approvals", "tasks",
        "documents", "receipts", "cash flow", "budgets", "payments", "get paid & pay", "get paid", "pay", "invoices",
        "bills", "estimates", "products & services", "workers", "employees", "contractors", "benefits", "insurance",
        "quickbooks payments", "mileage", "audit log", "subscriptions", "billing", "edit", "save", "cancel", "print",
        "full screen", "exit full screen", "loading", "logo", "intuit quickbooks", "qbo", "my experts", "experts",
    };

    static readonly Regex CompanyWords = new(
        @"\b(inc|incorporated|llc|l\.l\.c|corp|corporation|co|company|ltd|llp|lp|pllc|pa|pc|nfp|foundation|group|partners|holdings|center|centre|services|spirits|construction|enterprises|associates|solutions|industries|trust|fund|ministries|church|society|association)\b\.?",
        RegexOptions.IgnoreCase);
    static readonly Regex HasLetter = new(@"\p{L}", RegexOptions.Compiled);

    /// <summary>The header band's text (for name matching), in reading order.</summary>
    public static string BandText(IEnumerable<Item> items) =>
        string.Join("\n", Order(items).Select(i => i.Name.Trim()).Where(n => n.Length > 0).Distinct());

    /// <summary>
    /// The company whose books are open, as written in the header, or null. Names that look like a business
    /// ("Chicago Men's Center Inc") win; otherwise the first header text that isn't one of QuickBooks' own.
    /// <paramref name="exclude"/> are names never to pick (your own firm).
    /// </summary>
    public static string? Company(IEnumerable<Item> items, IEnumerable<string>? exclude = null)
    {
        var skip = (exclude ?? Array.Empty<string>()).Where(e => !string.IsNullOrWhiteSpace(e)).ToList();
        var candidates = Order(items).Select(i => Clean(i.Name)).Where(n => n != null && IsCandidate(n!, skip)).Select(n => n!).Distinct().ToList();
        return candidates.FirstOrDefault(c => CompanyWords.IsMatch(c)) ?? candidates.FirstOrDefault(c => c.Contains(' ') || c.Length >= 5);
    }

    static IEnumerable<Item> Order(IEnumerable<Item> items) => items.OrderBy(i => Math.Round(i.Top / 8)).ThenBy(i => i.Left);

    /// <summary>"Chicago Men's Center Inc, current client" / "Client: X" -> "X"</summary>
    static string? Clean(string raw)
    {
        var s = (raw ?? "").Replace('\n', ' ').Trim();
        s = Regex.Replace(s, @"^(current (client|company)|client|company|switch (client|company)|selected client)\s*[:\-–]\s*", "", RegexOptions.IgnoreCase);
        s = Regex.Replace(s, @"[,\-–]\s*(current (client|company)|selected|switch (client|company)|expanded|collapsed|menu|button)$", "", RegexOptions.IgnoreCase);
        s = s.Trim().TrimEnd('▾', '▼', '⌄', '›').Trim();
        return s.Length == 0 ? null : s;
    }

    static bool IsCandidate(string s, List<string> skip)
    {
        if (s.Length < 3 || s.Length > 70 || !HasLetter.IsMatch(s)) return false;
        if (Ui.Contains(s)) return false;
        if (Regex.IsMatch(s, @"^\d|\d{3,}|@|https?:|\.com\b|\(\d+\)$", RegexOptions.IgnoreCase)) return false; // counts, phone numbers, emails, links
        if (s.Split(' ').Length > 8) return false; // sentences (tips, banners)
        if (Regex.IsMatch(s, @"\b(quickbooks|intuit|search|notification|settings|navigation|menu|help|assist)\b", RegexOptions.IgnoreCase)) return false;
        if (skip.Any(x => s.Contains(x, StringComparison.OrdinalIgnoreCase))) return false;
        return true;
    }
}
