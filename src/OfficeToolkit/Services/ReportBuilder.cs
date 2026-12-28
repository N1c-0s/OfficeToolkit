using System;
using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Text;

namespace OfficeToolkit.Services;

public sealed class ReportData
{
    public string Ticket { get; set; } = "";
    public string Subject { get; set; } = "";
    public string Note { get; set; } = "";
    public string Technician { get; set; } = "";
    public string Computer { get; set; } = "";
    public string User { get; set; } = "";
    public bool Resolved { get; set; } = true;
    public List<string> Findings { get; set; } = new();
    public List<ActionRun> Runs { get; set; } = new();
    public List<LogEntry> Log { get; set; } = new();
    public bool IncludeLog { get; set; }
}

/// <summary>Rapport HTML autonome (sans ressource externe) à joindre à un ticket.</summary>
public static class ReportBuilder
{
    static string H(string? s) => WebUtility.HtmlEncode(s ?? "");

    public static string Html(ReportData d)
    {
        var sb = new StringBuilder();
        sb.Append("<!DOCTYPE html><html lang=\"fr\"><head><meta charset=\"utf-8\"><meta name=\"viewport\" content=\"width=device-width, initial-scale=1\">");
        sb.Append("<title>").Append(H($"Ticket {d.Ticket} - {d.Subject}")).Append("</title><style>");
        sb.Append("body{margin:0;background:#eef1f4;font:15px/1.5 'Segoe UI',Arial,sans-serif;color:#1b1b1b}");
        sb.Append("main{max-width:820px;margin:24px auto;background:#fff;padding:28px 32px;box-shadow:0 1px 3px rgba(0,0,0,.12)}");
        sb.Append("header{display:flex;justify-content:space-between;gap:12px;flex-wrap:wrap;border-bottom:2px solid #0067c0;padding-bottom:12px}");
        sb.Append("h1{margin:0;font-size:24px;font-weight:600}h2{font-size:16px;margin:22px 0 8px}.k{font-size:12px;color:#5c5c5c}");
        sb.Append(".st{align-self:center;font-weight:600;padding:4px 12px;border-radius:12px}.ok{background:#dff6dd;color:#0e5c0e}.ko{background:#fff4ce;color:#6b4300}");
        sb.Append(".meta{display:grid;grid-template-columns:repeat(auto-fit,minmax(160px,1fr));gap:10px;margin-top:14px}.note{background:#f5f8fb;border-radius:6px;padding:10px 12px;margin-top:14px}");
        sb.Append("table{width:100%;border-collapse:collapse;font-size:14px}td,th{text-align:left;padding:7px 8px;border-top:1px solid #e5e5e5;vertical-align:top}th{font-size:12px;color:#5c5c5c;border-top:0}");
        sb.Append("pre{background:#1f1f1f;color:#ddd;padding:12px;border-radius:6px;white-space:pre-wrap;font:12px/1.5 Consolas,monospace}footer{margin-top:20px;font-size:12px;color:#5c5c5c}");
        sb.Append("</style></head><body><main><header><div><div class=\"k\">Ticket ").Append(H(d.Ticket)).Append("</div><h1>").Append(H(d.Subject)).Append("</h1></div>");
        sb.Append("<span class=\"st ").Append(d.Resolved ? "ok\">Résolu" : "ko\">En cours").Append("</span></header>");
        sb.Append("<div class=\"meta\">");
        void Meta(string k, string v) => sb.Append("<div><div class=\"k\">").Append(H(k)).Append("</div>").Append(H(v)).Append("</div>");
        Meta("Poste", d.Computer); Meta("Utilisateur", d.User); Meta("Technicien", d.Technician); Meta("Date", DateTime.Now.ToString("dd/MM/yyyy HH:mm"));
        sb.Append("</div>");
        if (!string.IsNullOrWhiteSpace(d.Note)) sb.Append("<div class=\"note\">").Append(H(d.Note).Replace("\n", "<br>")).Append("</div>");
        if (d.Findings.Count > 0)
        {
            sb.Append("<h2>Constats du diagnostic</h2><ul>");
            foreach (var f in d.Findings) sb.Append("<li>").Append(H(f)).Append("</li>");
            sb.Append("</ul>");
        }
        if (d.Runs.Count > 0)
        {
            sb.Append("<h2>Actions réalisées</h2><table><tr><th>Heure</th><th>Action</th><th>Cible</th><th>Résultat</th><th>Détail</th></tr>");
            foreach (var r in d.Runs)
                sb.Append("<tr><td>").Append(H(r.TimeText)).Append("</td><td>").Append(H(r.Title)).Append("</td><td>").Append(H(r.Target))
                  .Append("</td><td>").Append(H(r.Status)).Append("</td><td>").Append(H(r.Details)).Append("</td></tr>");
            sb.Append("</table>");
        }
        if (d.IncludeLog && d.Log.Count > 0)
        {
            sb.Append("<h2>Journal</h2><pre>");
            foreach (var l in d.Log) sb.Append(H($"{l.TimeText} [{l.LevelText}] {l.Message}")).Append('\n');
            sb.Append("</pre>");
        }
        sb.Append("<footer>Rapport créé par Office Toolkit. Sauvegardes du registre et des dossiers : C:\\OfficeToolkit\\Sauvegardes sur le poste concerné.</footer>");
        sb.Append("</main></body></html>");
        return sb.ToString();
    }

    public static string Text(ReportData d)
    {
        var sb = new StringBuilder();
        sb.AppendLine($"Ticket {d.Ticket} - {d.Subject} ({(d.Resolved ? "résolu" : "en cours")})");
        sb.AppendLine($"Poste : {d.Computer} | Utilisateur : {d.User} | Technicien : {d.Technician} | {DateTime.Now:dd/MM/yyyy HH:mm}");
        if (!string.IsNullOrWhiteSpace(d.Note)) sb.AppendLine().AppendLine(d.Note);
        if (d.Findings.Count > 0) { sb.AppendLine().AppendLine("Constats :"); foreach (var f in d.Findings) sb.AppendLine("- " + f); }
        if (d.Runs.Count > 0) { sb.AppendLine().AppendLine("Actions :"); foreach (var r in d.Runs) sb.AppendLine($"- {r.TimeText} {r.Title} ({r.Target}) : {r.Status}{(string.IsNullOrEmpty(r.Details) ? "" : " - " + r.Details)}"); }
        return sb.ToString();
    }
}
