using System;
using System.Drawing;
using System.Windows.Forms;
using Microsoft.Win32;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace LiveWebRegion
{
    /// <summary>
    /// Folien-Typ „Kreislauf-Frage“: ein Live-Web-Frame mit der Kreislauf-Seite /addin/folie (eine Frage je Folie).
    /// Die Seite koppelt, startet und schaltet selbst (Leitungs-WebSocket, „gehe“). Das Add-in liefert nur, was
    /// Office.js nicht kann: die Tastatur. Eine unsichtbare Animation auf der Folie macht den ersten Druck auf
    /// Leertaste/Enter/Presenter zu einem Klickschritt (Auflösung); der nächste geht zur nächsten Folie.
    /// In der Präsentation stehen nur id, code und nr der Fragerunde (wie beim Office.js-Add-in), nie ein Token.
    /// </summary>
    internal static class Kreislauf
    {
        public const string Tag = "Kreislauf";
        private const string StepName = "KreislaufSchritt";
        private const string RegKey = @"Software\LiveWebRegion";

        public static string Server
        {
            get { try { using (var k = Registry.CurrentUser.OpenSubKey(RegKey)) return (k?.GetValue("KreislaufServer") as string) ?? ""; } catch { return ""; } }
            set { try { using (var k = Registry.CurrentUser.CreateSubKey(RegKey)) k.SetValue("KreislaufServer", value ?? ""); } catch { } }
        }

        public static bool IsKreislauf(dynamic shape)
        {
            if (shape == null) return false;
            try { string v = shape.Tags.Item(Tag); return v == "1"; }
            catch (Exception ex) { Log.Error("IsKreislauf failed", ex); return false; }
        }

        /// <summary>Adresse für die Präsentation: Frage oder Auflösung je nach Klickschritt der Folie.</summary>
        public static string ShowUrl(string target, string teil) => target + "&zeigen&teil=" + teil;

        public static string TeilFor(dynamic view)
        {
            try { return (int)view.GetClickIndex() >= 1 ? "aufloesung" : "frage"; } catch { return "frage"; }
        }

        /// <summary>Ribbon „Kreislauf-Frage“: markierten Kreislauf-Frame ändern oder einen neuen einfügen.</summary>
        public static void CreateOrEdit(dynamic app, CoreWebView2Environment env)
        {
            if (env == null) { Native.Warn("Der Browser startet noch. Bitte gleich noch einmal."); return; }
            dynamic shape = ShapeRegions.GetSelectedShape(app);
            bool neu = !IsKreislauf(shape);
            string alt = neu ? "" : ShapeRegions.GetPath(shape);

            string ziel;
            using (var dlg = new KreislaufDialog(env, alt))
            {
                dlg.ShowDialog();
                ziel = dlg.Ziel; // Planspiel: bleibt offen (QR-Code fürs Handy), gewählt ist es trotzdem
                if (ziel == null) return;
            }
            if (neu)
            {
                shape = ShapeRegions.InsertRegionShape(app);
                if (shape == null) { Native.Warn("Es konnte kein Frame eingefügt werden. Ist eine Folie geöffnet?"); return; }
            }
            // Klick-durch: die Seite bekommt keinen Fokus, Leertaste und Presenter bleiben bei PowerPoint.
            ShapeRegions.SetRegion(shape, new LinkResult { Value = ziel, Options = new RegionOptions { Interactive = false } });
            shape.Tags.Add(Tag, "1");
            Beschriften(shape, ziel);
            if (Param(ziel, "art") == "") EnsureStep(shape.Parent); // Spiele: Steuerung am Handy bzw. keine nötig
            Log.Info("Kreislauf-Frage -> " + ziel);
        }

        private static void Beschriften(dynamic shape, string ziel)
        {
            string nr = Param(ziel, "nr");
            int n;
            string art = Param(ziel, "art");
            string text = art == "planspiel" ? "Kreislauf · Planspiel" : art == "spielrunde" ? "Kreislauf · Spiel mit Rangliste"
                : int.TryParse(nr, out n) ? "Kreislauf · Frage " + (n + 1) : "Kreislauf · Fragerunde";
            try { shape.TextFrame.TextRange.Text = text; } catch { }
            try { shape.AlternativeText = "Kreislauf-Frage: " + ziel; } catch { }
            // Ohne Add-in führt ein Klick in der Präsentation zur Download-Seite von Kreislauf.
            try { shape.ActionSettings.Item(1).Hyperlink.Address = Server.TrimEnd('/') + "/addin/geraete"; } catch { }
            try { shape.ActionSettings.Item(1).Hyperlink.ScreenTip = "PowerPoint-Add-in für Kreislauf"; } catch { }
        }

        // Unsichtbare Form mit „Erscheinen bei Klick“ als ERSTER Schritt. Ganz ohne Füllung verwirft PowerPoint die
        // Animation (0 Klickschritte, im Versuch 21.12.2026 geprüft); 100 % transparente Füllung zählt.
        private static void EnsureStep(dynamic slide)
        {
            dynamic shapes = slide.Shapes;
            for (int i = 1; i <= (int)shapes.Count; i++)
                if ((string)shapes.Item(i).Name == StepName) return;
            dynamic m = shapes.AddShape(1, 0, 0, 2, 2); // msoShapeRectangle
            m.Name = StepName;
            m.Line.Visible = 0;
            m.Fill.Visible = -1;
            m.Fill.Transparency = 1.0f;
            slide.TimeLine.MainSequence.AddEffect(m, 1, 0, 1, 1); // Erscheinen, bei Klick, an Position 1
        }

        public static string Param(string url, string name)
        {
            int h = url.IndexOf('#');
            if (h < 0) return "";
            foreach (string p in url.Substring(h + 1).Split('&'))
            {
                int eq = p.IndexOf('=');
                if (eq > 0 && p.Substring(0, eq) == name) return Uri.UnescapeDataString(p.Substring(eq + 1));
            }
            return "";
        }
    }

    /// <summary>Server-Adresse + die Kreislauf-Seite /addin/folie im Bearbeiten-Modus (Koppeln, Fragerunde und Frage wählen).</summary>
    internal sealed class KreislaufDialog : Form
    {
        private readonly TextBox _adresse = new TextBox { Dock = DockStyle.Fill };
        private readonly WebView2 _web = new WebView2 { Dock = DockStyle.Fill };
        private readonly CoreWebView2Environment _env;
        private string _hash;
        public string Ziel { get; private set; }

        public KreislaufDialog(CoreWebView2Environment env, string alt)
        {
            _env = env;
            Text = "Kreislauf-Frage";
            Size = new Size(760, 620);
            StartPosition = FormStartPosition.CenterScreen;
            Font = new Font("Segoe UI", 10f);

            string server = Kreislauf.Server;
            int h = alt.IndexOf('#');
            if (h > 0) { server = alt.Substring(0, alt.IndexOf("/addin/folie", StringComparison.Ordinal)); _hash = alt.Substring(h); }
            _adresse.Text = server;

            var laden = new Button { Text = "Laden", AutoSize = true, Dock = DockStyle.Right };
            laden.Click += (s, e) => Laden();
            _adresse.KeyDown += (s, e) => { if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; Laden(); } };
            var oben = new Panel { Dock = DockStyle.Top, Height = 34, Padding = new Padding(6) };
            oben.Controls.Add(_adresse);
            oben.Controls.Add(new Label { Text = "Kreislauf-Server:", AutoSize = true, Dock = DockStyle.Left, Padding = new Padding(0, 3, 6, 0) });
            oben.Controls.Add(laden);
            Controls.Add(_web);
            Controls.Add(oben);

            _web.CoreWebView2InitializationCompleted += (s, e) =>
            {
                if (!e.IsSuccess) { Log.Error("Kreislauf WebView2 init failed", e.InitializationException); return; }
                _web.CoreWebView2.WebMessageReceived += Empfangen;
                if (_adresse.Text.Length > 0) Laden();
            };
            Shown += (s, e) => _web.EnsureCoreWebView2Async(_env);
        }

        private string Basis()
        {
            string a = _adresse.Text.Trim().TrimEnd('/');
            if (a.Length > 0 && !a.StartsWith("http://", StringComparison.OrdinalIgnoreCase) &&
                !a.StartsWith("https://", StringComparison.OrdinalIgnoreCase)) a = "https://" + a;
            return a;
        }

        private void Laden()
        {
            string b = Basis();
            if (b.Length == 0 || _web.CoreWebView2 == null) return;
            _adresse.Text = b;
            try { _web.CoreWebView2.Navigate(b + "/addin/folie" + (_hash ?? "#com")); }
            catch (Exception ex) { Native.Warn("Adresse ungültig: " + ex.Message); }
        }

        // Die Seite meldet die gewählte Folie als "id=…&code=…&nr=…" (nur von der eigenen Server-Adresse angenommen).
        private void Empfangen(object sender, CoreWebView2WebMessageReceivedEventArgs e)
        {
            string b = Basis();
            if (!e.Source.StartsWith(b + "/", StringComparison.OrdinalIgnoreCase)) return;
            string folie;
            try { folie = e.TryGetWebMessageAsString(); } catch { return; }
            if (string.IsNullOrEmpty(folie) || folie.Length > 300) return;
            Kreislauf.Server = b;
            Ziel = b + "/addin/folie#com&" + folie;
            if (Kreislauf.Param(Ziel, "art") == "planspiel") return; // Seite zeigt jetzt Start und QR-Code fürs Handy
            DialogResult = DialogResult.OK;
            Close();
        }
    }
}
