using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Security;

namespace OfficeToolkit.Services;

/// <summary>Construit le fichier de configuration de l'Office Deployment Tool.</summary>
public sealed class OdtOptions
{
    public string ProductId { get; set; } = "O365BusinessRetail";
    public string Channel { get; set; } = "MonthlyEnterprise";
    public bool Is64 { get; set; } = true;
    public List<string> Languages { get; set; } = new() { "fr-fr" };
    public List<string> ExcludeApps { get; set; } = new() { "Access", "Groove", "Lync", "Publisher" };
    public bool RemoveMsi { get; set; } = true;
    public bool SilentDisplay { get; set; } = true;
    public bool SharedComputerLicensing { get; set; }
    public bool UpdatesEnabled { get; set; } = true;
}

public static class OdtBuilder
{
    public static readonly (string Id, string Label, string Detail)[] Products =
    {
        ("O365BusinessRetail", "Microsoft 365 Apps for business", "Jusqu'à 300 utilisateurs"),
        ("O365ProPlusRetail", "Microsoft 365 Apps for enterprise", "Plans E3 / E5 / Microsoft 365 Apps for enterprise"),
        ("ProPlus2024Volume", "Office LTSC Professionnel Plus 2024 (volume)", "Licence perpétuelle, canal PerpetualVL2024"),
    };

    public static readonly (string Id, string Label)[] Channels =
    {
        ("MonthlyEnterprise", "Entreprise mensuel (recommandé)"),
        ("Current", "Actuel"),
        ("SemiAnnual", "Entreprise semestriel"),
    };

    public static readonly (string Id, string Label)[] Languages =
    {
        ("fr-fr", "Français"), ("nl-nl", "Néerlandais"), ("en-us", "Anglais"), ("de-de", "Allemand"),
    };

    public static readonly (string Id, string Label)[] Apps =
    {
        ("Access", "Access"), ("Publisher", "Publisher"), ("Lync", "Skype Entreprise"), ("Groove", "OneDrive Entreprise (ancien)"),
        ("OneNote", "OneNote"), ("Teams", "Teams"), ("Outlook", "Outlook"), ("OneDrive", "OneDrive"), ("Bing", "Bing (Chrome)"),
    };

    static string X(string s) => SecurityElement.Escape(s) ?? "";

    public static string Build(OdtOptions o)
    {
        var channel = o.ProductId.EndsWith("2024Volume") ? "PerpetualVL2024" : o.Channel;
        var sb = new StringBuilder();
        sb.AppendLine("<Configuration>");
        sb.Append("  <Add OfficeClientEdition=\"").Append(o.Is64 ? "64" : "32").Append("\" Channel=\"").Append(X(channel)).Append('"');
        if (o.Is64) sb.Append(" MigrateArch=\"TRUE\"");
        sb.AppendLine(">");
        sb.Append("    <Product ID=\"").Append(X(o.ProductId)).AppendLine("\">");
        var langs = o.Languages.Count == 0 ? new List<string> { "MatchOS" } : o.Languages;
        foreach (var l in langs) sb.Append("      <Language ID=\"").Append(X(l)).AppendLine("\" />");
        foreach (var a in o.ExcludeApps.Distinct()) sb.Append("      <ExcludeApp ID=\"").Append(X(a)).AppendLine("\" />");
        sb.AppendLine("    </Product>");
        sb.AppendLine("  </Add>");
        if (o.RemoveMsi) sb.AppendLine("  <RemoveMSI />");
        sb.Append("  <Updates Enabled=\"").Append(o.UpdatesEnabled ? "TRUE" : "FALSE").Append("\" Channel=\"").Append(X(channel)).AppendLine("\" />");
        if (o.SharedComputerLicensing) sb.AppendLine("  <Property Name=\"SharedComputerLicensing\" Value=\"1\" />");
        sb.AppendLine("  <Property Name=\"FORCEAPPSHUTDOWN\" Value=\"TRUE\" />");
        sb.Append("  <Display Level=\"").Append(o.SilentDisplay ? "None" : "Full").AppendLine("\" AcceptEULA=\"TRUE\" />");
        sb.AppendLine("</Configuration>");
        return sb.ToString();
    }
}
