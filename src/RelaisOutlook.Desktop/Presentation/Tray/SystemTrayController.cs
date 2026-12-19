// Importation de System.Drawing (inclus dans WinForms Desktop SDK, zéro NuGet) pour dessiner l'icône proprement.
using System.Drawing;
using System.Drawing.Drawing2D;
// Importation de NotifyIcon et ContextMenuStrip WinForms natifs pour la zone de notification Windows 10/11.
using WinForms = System.Windows.Forms;
// Importation des constantes métier.
using RelaisOutlook.Domain.Constants;

// Déclaration de l'espace de noms dédié au contrôleur de zone de notification Windows.
namespace RelaisOutlook.Desktop.Presentation.Tray;

/// <summary>
/// Gère l'icône native dans la zone de notification (System Tray) Windows 10 et Windows 11 sans aucun package NuGet.
/// Permet le démarrage masqué (--hidden), le menu contextuel rapide et les notifications discrètes.
/// </summary>
public sealed class SystemTrayController : IDisposable
{
    // Icône système native affichée près de l'horloge Windows.
    private readonly WinForms.NotifyIcon _notifyIcon;

    // Icône vectorielle générée en mémoire et libérée proprement à la fermeture.
    private readonly Icon _generatedIcon;

    // Élément de menu dynamique affichant "Démarrer l'écoute" ou "Arrêter l'écoute".
    private readonly WinForms.ToolStripMenuItem _toggleListenerMenuItem;

    // Indique si l'objet a déjà été libéré.
    private bool _disposed;

    /// <summary>
    /// Événement déclenché lorsque l'utilisateur demande l'ouverture ou la restauration de la fenêtre principale.
    /// </summary>
    public event EventHandler? OpenRequested;

    /// <summary>
    /// Événement déclenché lorsque l'utilisateur bascule l'écoute depuis le menu du System Tray.
    /// </summary>
    public event EventHandler? ToggleListenerRequested;

    /// <summary>
    /// Événement déclenché lorsque l'utilisateur demande la fermeture complète de l'application.
    /// </summary>
    public event EventHandler? ExitRequested;

    /// <summary>
    /// Initialise l'icône System Tray, son icône bleue Outlook dessinée en mémoire et son menu contextuel.
    /// </summary>
    public SystemTrayController()
    {
        // Crée dynamiquement une icône 32x32 nette sans nécessiter de fichier .ico externe.
        _generatedIcon = CreateOutlookRelayIcon();

        // Crée le menu contextuel du clic droit sur l'icône System Tray.
        WinForms.ContextMenuStrip menu = new();

        // Entrée 1 : Ouvrir / afficher la fenêtre principale.
        WinForms.ToolStripMenuItem openItem = new("Ouvrir Relais Outlook");
        openItem.Click += (_, _) => OpenRequested?.Invoke(this, EventArgs.Empty);

        // Entrée 2 : Démarrer / Arrêter l'écoute NewMailEx.
        _toggleListenerMenuItem = new WinForms.ToolStripMenuItem("Démarrer l'écoute");
        _toggleListenerMenuItem.Click += (_, _) => ToggleListenerRequested?.Invoke(this, EventArgs.Empty);

        // Entrée 3 : Quitter proprement l'application.
        WinForms.ToolStripMenuItem exitItem = new("Quitter");
        exitItem.Click += (_, _) => ExitRequested?.Invoke(this, EventArgs.Empty);

        // Assemble le menu avec un séparateur visuel avant Quitter.
        menu.Items.Add(openItem);
        menu.Items.Add(_toggleListenerMenuItem);
        menu.Items.Add(new WinForms.ToolStripSeparator());
        menu.Items.Add(exitItem);

        // Configure l'icône dans la zone de notification Windows.
        _notifyIcon = new WinForms.NotifyIcon
        {
            Icon = _generatedIcon,
            Text = $"{OutlookConstants.ApplicationDisplayName} — En veille",
            ContextMenuStrip = menu,
            Visible = true
        };

        // Un double-clic sur l'icône restaure immédiatement la fenêtre principale.
        _notifyIcon.DoubleClick += (_, _) => OpenRequested?.Invoke(this, EventArgs.Empty);
    }

    /// <summary>
    /// Met à jour l'infobulle et le libellé du menu selon que l'écoute temps réel est active ou en veille.
    /// </summary>
    public void UpdateListenerStatus(bool isListening)
    {
        // Met à jour le texte de l'action de bascule dans le menu contextuel.
        _toggleListenerMenuItem.Text = isListening ? "Arrêter l'écoute" : "Démarrer l'écoute";
        // Met à jour l'infobulle (limitée à 63 caractères par Windows).
        _notifyIcon.Text = isListening
            ? $"{OutlookConstants.ApplicationDisplayName} — Écoute active"
            : $"{OutlookConstants.ApplicationDisplayName} — En veille";
    }

    /// <summary>
    /// Affiche une notification discrète Windows (BalloonTip) lorsque la fenêtre est masquée dans la barre des tâches.
    /// </summary>
    public void ShowBalloonNotification(string title, string message)
    {
        // Ignore si déjà libéré ou message vide.
        if (_disposed || string.IsNullOrWhiteSpace(message))
        {
            return;
        }

        // Déclenche la bulle de notification Windows 10/11 pendant 3 secondes.
        _notifyIcon.ShowBalloonTip(3000, title, message, WinForms.ToolTipIcon.Info);
    }

    /// <summary>
    /// Dessine en mémoire une icône vectorielle bleue Outlook (#0F6CBD) avec une enveloppe blanche nette.
    /// </summary>
    private static Icon CreateOutlookRelayIcon()
    {
        // Crée une image bitmap carrée 32x32 haute qualité.
        using Bitmap bitmap = new(32, 32);
        using Graphics graphics = Graphics.FromImage(bitmap);
        // Active l'anticrénelage pour un rendu net sur Windows 10 et Windows 11.
        graphics.SmoothingMode = SmoothingMode.AntiAlias;
        graphics.Clear(Color.Transparent);

        // Dessine le fond bleu arrondi Outlook (#0F6CBD).
        using SolidBrush blueBrush = new(Color.FromArgb(255, 15, 108, 189));
        graphics.FillRectangle(blueBrush, 2, 2, 28, 28);

        // Dessine le contour blanc de l'enveloppe au centre.
        using Pen whitePen = new(Color.White, 2.2f);
        graphics.DrawRectangle(whitePen, 7, 9, 18, 14);
        // Dessine le rabat supérieur de l'enveloppe en V.
        graphics.DrawLine(whitePen, 7, 10, 16, 17);
        graphics.DrawLine(whitePen, 25, 10, 16, 17);

        // Convertit le bitmap en poignée HICON puis clone un objet Icon autonome géré.
        nint hIcon = bitmap.GetHicon();
        try
        {
            using Icon temp = Icon.FromHandle(hIcon);
            return (Icon)temp.Clone();
        }
        finally
        {
            // Libère la poignée native temporaire.
            DestroyIcon(hIcon);
        }
    }

    // Déclaration P/Invoke minimale pour libérer la poignée HICON temporaire sans fuite GDI.
    [System.Runtime.InteropServices.DllImport("user32.dll", SetLastError = true)]
    [return: System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.Bool)]
    private static extern bool DestroyIcon(nint hIcon);

    /// <summary>
    /// Masque l'icône System Tray et libère toutes les ressources GDI/WinForms.
    /// </summary>
    public void Dispose()
    {
        if (_disposed)
        {
            return;
        }

        // Masque immédiatement l'icône pour ne pas laisser d'icône fantôme dans la barre des tâches.
        _notifyIcon.Visible = false;
        _notifyIcon.Dispose();
        _generatedIcon.Dispose();
        _disposed = true;
    }
}
