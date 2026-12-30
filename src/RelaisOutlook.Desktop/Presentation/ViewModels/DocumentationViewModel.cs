// Importation des collections observables et du presse-papiers WPF.
using System.Collections.ObjectModel;
using System.Windows;
// Importation des primitives MVVM.
using RelaisOutlook.Desktop.Presentation.Mvvm;
// Importation des énumérations du domaine pour les raccourcis de navigation.
using RelaisOutlook.Domain.Enums;

// Déclaration de l'espace de noms dédié aux ViewModels WPF.
namespace RelaisOutlook.Desktop.Presentation.ViewModels;

/// <summary>
/// Représente une étape numérotée dans une fiche de documentation, avec commande/chemin copiable optionnel.
/// </summary>
public sealed class DocumentationStep
{
    public int Number { get; init; }
    public string Title { get; init; } = string.Empty;
    public string Description { get; init; } = string.Empty;
    public string? CodeSnippet { get; init; }
    public bool HasCodeSnippet => !string.IsNullOrWhiteSpace(CodeSnippet);
}

/// <summary>
/// Représente un encadré d'information, d'astuce ou d'avertissement en bas d'une fiche de documentation.
/// </summary>
public sealed class DocumentationCallout
{
    // Type d'encadré : "Info", "Tip" ou "Warning".
    public string Kind { get; init; } = "Info";
    public string Title { get; init; } = string.Empty;
    public string Body { get; init; } = string.Empty;
    public bool IsWarning => string.Equals(Kind, "Warning", StringComparison.OrdinalIgnoreCase);
    public bool IsTip => string.Equals(Kind, "Tip", StringComparison.OrdinalIgnoreCase);
}

/// <summary>
/// Représente un article feuille dans l'arborescence de documentation intégrée.
/// </summary>
public sealed class DocumentationTopic : ObservableObject
{
    private bool _isSelected;

    public string Id { get; init; } = string.Empty;
    public string CategoryTitle { get; init; } = string.Empty;
    public string Title { get; init; } = string.Empty;
    public string Summary { get; init; } = string.Empty;
    public string Badge { get; init; } = string.Empty;
    public IReadOnlyList<DocumentationStep> Steps { get; init; } = Array.Empty<DocumentationStep>();
    public IReadOnlyList<DocumentationCallout> Callouts { get; init; } = Array.Empty<DocumentationCallout>();
    public NavigationSection? TargetSection { get; init; }
    public string? TargetSectionLabel { get; init; }

    public bool HasTargetSection => TargetSection.HasValue && !string.IsNullOrWhiteSpace(TargetSectionLabel);
    public bool HasCallouts => Callouts.Count > 0;
    public bool HasBadge => !string.IsNullOrWhiteSpace(Badge);

    // Indique si cet article est actuellement ouvert (mise en surbrillance dans l'arborescence).
    public bool IsSelected
    {
        get => _isSelected;
        set => SetProperty(ref _isSelected, value);
    }
}

/// <summary>
/// Représente une branche (catégorie) pliable dans l'arborescence de documentation.
/// </summary>
public sealed class DocumentationCategory : ObservableObject
{
    private bool _isExpanded = true;

    public string Id { get; init; } = string.Empty;
    public string Icon { get; init; } = string.Empty;
    public string Title { get; init; } = string.Empty;
    public ObservableCollection<DocumentationTopic> Topics { get; } = new();

    // État déplié / replié de la catégorie dans l'arborescence.
    public bool IsExpanded
    {
        get => _isExpanded;
        set
        {
            if (SetProperty(ref _isExpanded, value))
            {
                OnPropertyChanged(nameof(ChevronGlyph));
            }
        }
    }

    public string ChevronGlyph => _isExpanded ? "▾" : "▸";
}

/// <summary>
/// ViewModel du module "Guide &amp; Documentation" : arborescence hiérarchique pliable, recherche instantanée,
/// copie rapide des commandes/chemins, navigation Précédent/Suivant et accès direct aux onglets de l'outil.
/// </summary>
public sealed class DocumentationViewModel : ObservableObject
{
    // Catalogue complet immuable de toutes les catégories et fiches.
    private readonly List<DocumentationCategory> _allCategories;
    private readonly List<DocumentationTopic> _orderedTopics;

    // Rappels vers MainViewModel pour ouvrir une section ou afficher une notification.
    private readonly Action<NavigationSection> _navigateToSection;
    private readonly Action<string> _raiseNotice;

    private string _searchQuery = string.Empty;
    private DocumentationTopic? _selectedTopic;

    // Catégories filtrées affichées dans l'arborescence de gauche.
    public ObservableCollection<DocumentationCategory> VisibleCategories { get; } = new();

    // Commandes exposées à la vue XAML.
    public RelayCommand SelectTopicCommand { get; }
    public RelayCommand ToggleCategoryCommand { get; }
    public RelayCommand ExpandAllCommand { get; }
    public RelayCommand CollapseAllCommand { get; }
    public RelayCommand PreviousTopicCommand { get; }
    public RelayCommand NextTopicCommand { get; }
    public RelayCommand CopySnippetCommand { get; }
    public RelayCommand OpenTargetSectionCommand { get; }

    /// <summary>
    /// Initialise le module de documentation intégrée avec toute son arborescence structurée.
    /// </summary>
    public DocumentationViewModel(Action<NavigationSection> navigateToSection, Action<string> raiseNotice)
    {
        _navigateToSection = navigateToSection ?? throw new ArgumentNullException(nameof(navigateToSection));
        _raiseNotice = raiseNotice ?? throw new ArgumentNullException(nameof(raiseNotice));

        _allCategories = BuildCatalog();
        _orderedTopics = _allCategories.SelectMany(static c => c.Topics).ToList();

        SelectTopicCommand = new RelayCommand(param =>
        {
            if (param is DocumentationTopic topic)
            {
                SelectedTopic = topic;
            }
        });

        ToggleCategoryCommand = new RelayCommand(param =>
        {
            if (param is DocumentationCategory category)
            {
                category.IsExpanded = !category.IsExpanded;
            }
        });

        ExpandAllCommand = new RelayCommand(() =>
        {
            foreach (DocumentationCategory cat in VisibleCategories)
            {
                cat.IsExpanded = true;
            }
        });

        CollapseAllCommand = new RelayCommand(() =>
        {
            foreach (DocumentationCategory cat in VisibleCategories)
            {
                cat.IsExpanded = false;
            }
        });

        PreviousTopicCommand = new RelayCommand(ExecutePreviousTopic, () => CanGoPrevious);
        NextTopicCommand = new RelayCommand(ExecuteNextTopic, () => CanGoNext);

        CopySnippetCommand = new RelayCommand(param =>
        {
            if (param is string text && !string.IsNullOrWhiteSpace(text))
            {
                try
                {
                    Clipboard.SetText(text);
                    _raiseNotice("Commande / chemin copié dans le presse-papiers.");
                }
                catch
                {
                    _raiseNotice("Impossible d'accéder au presse-papiers Windows.");
                }
            }
        });

        OpenTargetSectionCommand = new RelayCommand(() =>
        {
            if (_selectedTopic?.TargetSection is NavigationSection target)
            {
                _navigateToSection(target);
            }
        }, () => _selectedTopic?.HasTargetSection == true);

        RebuildVisibleTree();
        SelectedTopic = _orderedTopics.FirstOrDefault();
    }

    // Texte de recherche filtrant l'arborescence en temps réel.
    public string SearchQuery
    {
        get => _searchQuery;
        set
        {
            if (SetProperty(ref _searchQuery, value))
            {
                RebuildVisibleTree();
            }
        }
    }

    // Article actuellement affiché dans le panneau de lecture à droite.
    public DocumentationTopic? SelectedTopic
    {
        get => _selectedTopic;
        set
        {
            if (_selectedTopic == value)
            {
                return;
            }

            if (_selectedTopic is not null)
            {
                _selectedTopic.IsSelected = false;
            }

            _selectedTopic = value;

            if (_selectedTopic is not null)
            {
                _selectedTopic.IsSelected = true;
                // S'assure que la catégorie parente est dépliée pour garder la sélection visible.
                DocumentationCategory? parent = VisibleCategories.FirstOrDefault(c => c.Topics.Contains(_selectedTopic));
                if (parent is not null)
                {
                    parent.IsExpanded = true;
                }
            }

            OnPropertyChanged(nameof(SelectedTopic));
            OnPropertyChanged(nameof(SelectedBreadcrumb));
            OnPropertyChanged(nameof(ProgressIndicator));
            OnPropertyChanged(nameof(CanGoPrevious));
            OnPropertyChanged(nameof(CanGoNext));
            OnPropertyChanged(nameof(PreviousTopicTitle));
            OnPropertyChanged(nameof(NextTopicTitle));
            PreviousTopicCommand.NotifyCanExecuteChanged();
            NextTopicCommand.NotifyCanExecuteChanged();
            OpenTargetSectionCommand.NotifyCanExecuteChanged();
        }
    }

    public bool HasNoResults => VisibleCategories.Count == 0;
    public int TotalTopicsCount => _orderedTopics.Count;

    public string HeaderSummary =>
        $"{_allCategories.Count} rubriques  ·  {_orderedTopics.Count} guides complets  ·  Workflow, écrans, déploiement, mode discret et désinstallation";

    public string SelectedBreadcrumb => _selectedTopic is not null
        ? $"{_selectedTopic.CategoryTitle}  /  {_selectedTopic.Title}"
        : string.Empty;

    public string ProgressIndicator
    {
        get
        {
            int idx = GetSelectedIndex();
            return idx >= 0 ? $"Guide {idx + 1} sur {_orderedTopics.Count}" : string.Empty;
        }
    }

    public bool CanGoPrevious => GetSelectedIndex() > 0;
    public bool CanGoNext => GetSelectedIndex() is int idx && idx >= 0 && idx < _orderedTopics.Count - 1;

    public string PreviousTopicTitle
    {
        get
        {
            int idx = GetSelectedIndex();
            return idx > 0 ? $"←  {_orderedTopics[idx - 1].Title}" : "←  Précédent";
        }
    }

    public string NextTopicTitle
    {
        get
        {
            int idx = GetSelectedIndex();
            return idx >= 0 && idx < _orderedTopics.Count - 1 ? $"{_orderedTopics[idx + 1].Title}  →" : "Suivant  →";
        }
    }

    private int GetSelectedIndex() => _selectedTopic is null ? -1 : _orderedTopics.IndexOf(_selectedTopic);

    private void ExecutePreviousTopic()
    {
        int idx = GetSelectedIndex();
        if (idx > 0)
        {
            SelectedTopic = _orderedTopics[idx - 1];
        }
    }

    private void ExecuteNextTopic()
    {
        int idx = GetSelectedIndex();
        if (idx >= 0 && idx < _orderedTopics.Count - 1)
        {
            SelectedTopic = _orderedTopics[idx + 1];
        }
    }

    /// <summary>
    /// Filtre l'arborescence des catégories et articles selon la requête saisie.
    /// </summary>
    private void RebuildVisibleTree()
    {
        string query = _searchQuery.Trim().ToLowerInvariant();
        VisibleCategories.Clear();

        foreach (DocumentationCategory sourceCat in _allCategories)
        {
            List<DocumentationTopic> matching = string.IsNullOrEmpty(query)
                ? sourceCat.Topics.ToList()
                : sourceCat.Topics.Where(t => MatchesQuery(t, query)).ToList();

            if (matching.Count == 0)
            {
                continue;
            }

            DocumentationCategory filteredCat = new()
            {
                Id = sourceCat.Id,
                Icon = sourceCat.Icon,
                Title = sourceCat.Title,
                IsExpanded = !string.IsNullOrEmpty(query) || sourceCat.IsExpanded
            };

            foreach (DocumentationTopic topic in matching)
            {
                filteredCat.Topics.Add(topic);
            }

            VisibleCategories.Add(filteredCat);
        }

        OnPropertyChanged(nameof(HasNoResults));

        // Si la recherche exclut l'article courant, sélectionne automatiquement le premier résultat trouvé.
        if (_selectedTopic is null || !VisibleCategories.Any(c => c.Topics.Contains(_selectedTopic)))
        {
            DocumentationTopic? firstVisible = VisibleCategories.FirstOrDefault()?.Topics.FirstOrDefault();
            if (firstVisible is not null)
            {
                SelectedTopic = firstVisible;
            }
        }
    }

    private static bool MatchesQuery(DocumentationTopic topic, string lowerQuery)
    {
        if (topic.Title.Contains(lowerQuery, StringComparison.OrdinalIgnoreCase)
            || topic.Summary.Contains(lowerQuery, StringComparison.OrdinalIgnoreCase)
            || topic.CategoryTitle.Contains(lowerQuery, StringComparison.OrdinalIgnoreCase)
            || topic.Badge.Contains(lowerQuery, StringComparison.OrdinalIgnoreCase))
        {
            return true;
        }

        foreach (DocumentationStep step in topic.Steps)
        {
            if (step.Title.Contains(lowerQuery, StringComparison.OrdinalIgnoreCase)
                || step.Description.Contains(lowerQuery, StringComparison.OrdinalIgnoreCase)
                || (step.CodeSnippet?.Contains(lowerQuery, StringComparison.OrdinalIgnoreCase) ?? false))
            {
                return true;
            }
        }

        foreach (DocumentationCallout callout in topic.Callouts)
        {
            if (callout.Title.Contains(lowerQuery, StringComparison.OrdinalIgnoreCase)
                || callout.Body.Contains(lowerQuery, StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }
        }

        return false;
    }

    /// <summary>
    /// Construit l'arborescence complète de la documentation utilisateur embarquée (6 rubriques, 21 guides).
    /// </summary>
    private static List<DocumentationCategory> BuildCatalog()
    {
        List<DocumentationCategory> categories = new();

        // =====================================================================
        // 1. DÉMARRAGE RAPIDE & WORKFLOW
        // =====================================================================
        DocumentationCategory quickStart = new() { Id = "quickstart", Icon = "1.", Title = "Démarrage rapide & Workflow", IsExpanded = true };
        quickStart.Topics.Add(new DocumentationTopic
        {
            Id = "overview",
            CategoryTitle = quickStart.Title,
            Title = "Prise en main en 3 minutes",
            Badge = "Essentiel",
            Summary = "Comprenez l'essentiel de Relais Outlook et activez votre première redirection automatique en 3 étapes simples.",
            TargetSection = NavigationSection.Recipients,
            TargetSectionLabel = "Ouvrir Redirections & Règles",
            Steps = new[]
            {
                new DocumentationStep
                {
                    Number = 1,
                    Title = "Avoir Microsoft Outlook Classic installé et configuré",
                    Description = "Vérifiez que votre profil Exchange/Outlook Classic est configuré sur votre session Windows 10 ou Windows 11. Dans le pied de la barre latérale gauche, « Liaison » doit afficher « Outlook COM natif » (la fenêtre Outlook n'a même pas besoin de rester ouverte)."
                },
                new DocumentationStep
                {
                    Number = 2,
                    Title = "Ajouter au moins une adresse de redirection",
                    Description = "Ouvrez l'onglet « Redirections & Règles », saisissez une ou plusieurs adresses email destinataires puis cliquez sur « + Ajouter ». Vérifiez que la case « Actif » est cochée."
                },
                new DocumentationStep
                {
                    Number = 3,
                    Title = "Démarrer l'écoute temps réel",
                    Description = "Cliquez sur le bouton bleu « ▶ Démarrer l'écoute » en haut à droite. Chaque nouvel email reçu dans votre boîte Outlook sera transféré automatiquement selon vos règles MAPI."
                },
                new DocumentationStep
                {
                    Number = 4,
                    Title = "Vue rapide de tous les onglets",
                    Description = "• Transferts récents : historique persistant des emails envoyés et renvoi manuel.\n• Redirections & Règles : adresses cibles, démarrage Windows et règles MAPI.\n• Boîtes Outlook : explorateur de vos dossiers locaux et transfert unitaire.\n• Archives & PST : montage de fichiers .pst et redirections par lot.\n• Déploiement Bureau : diagnostic de liaison, pont local optionnel et exports .zip/.ps1."
                }
            },
            Callouts = new[]
            {
                new DocumentationCallout
                {
                    Kind = "Tip",
                    Title = "Zéro droit administrateur, zéro dépendance externe",
                    Body = "Relais Outlook fonctionne entièrement dans votre session utilisateur Windows (manifeste asInvoker) et enregistre toute sa configuration dans %LOCALAPPDATA%\\RelaisOutlook\\config.json."
                }
            }
        });

        quickStart.Topics.Add(new DocumentationTopic
        {
            Id = "workflow-end-to-end",
            CategoryTitle = quickStart.Title,
            Title = "Workflow complet & lecture de l'interface",
            Badge = "Workflow",
            Summary = "Comprenez exactement le parcours d'un email de sa réception sur Exchange jusqu'à son transfert, ainsi que chaque indicateur de la fenêtre principale.",
            Steps = new[]
            {
                new DocumentationStep
                {
                    Number = 1,
                    Title = "Parcours complet d'un nouvel email (temps réel & multi-boîtes)",
                    Description = "1. Un message arrive dans l'une de vos boîtes Exchange / Outlook configurées dans le profil (boîte principale, compte secondaire ou boîte partagée).\n2. Relais Outlook le détecte via l'événement COM « NewMailEx » et via la veille périodique multi-boîtes (qui interroge la boîte de réception de chaque boîte active + synchronisation silencieuse SendAndReceive).\n3. Les règles métier sont vérifiées : email standard Classe 43, expéditeur hors domaines exclus, non déjà transféré (catégorie RelaisOutlookTransfere).\n4. Outlook crée un transfert natif (Forward) conservant les pièces jointes, ajoute toutes vos adresses actives et l'envoie.\n5. Le message original est marqué comme lu (si activé) et étiqueté avec la catégorie anti-doublon.\n6. Le transfert apparaît dans « Transferts récents » avec son dossier exact d'origine et est sauvegardé dans config.json.",
                    CodeSnippet = "Multi-boîtes Exchange → NewMailEx / Veille → Filtres MAPI → Forward().Send() → Catégorie + Lu → Historique JSON"
                },
                new DocumentationStep
                {
                    Number = 2,
                    Title = "Parcours d'un transfert manuel ou par lot (Boîtes / Archives / .pst)",
                    Description = "• Transfert ponctuel : dans « Boîtes Outlook », cliquez sur « Transférer » sur un message précis.\n• Transfert massif : dans « Archives & PST », montez un .pst ou scannez vos archives, cochez les messages voulus, validez la modale de confirmation et suivez la barre de progression (Pause / Reprendre / Annuler)."
                },
                new DocumentationStep
                {
                    Number = 3,
                    Title = "Signification des indicateurs de la barre latérale gauche",
                    Description = "• Compteurs sur les onglets : nombre total de transferts enregistrés, nombre de destinataires actifs, et badge orange du nombre d'archives encore à rediriger.\n• Écoute NewMailEx : « Active » (transfert automatique en marche) ou « En veille » (aucun transfert automatique).\n• Liaison : « Outlook COM natif » (connexion directe recommandée), « Agent Windows connecté » (pont HTTP local 127.0.0.1 actif) ou « Outlook non connecté » (Outlook Classic absent/indisponible).\n• Bouton thème : bascule instantanément entre thème Clair et thème Sombre (mémorisé au redémarrage)."
                },
                new DocumentationStep
                {
                    Number = 4,
                    Title = "Barre supérieure et bandeaux de notification",
                    Description = "En haut à gauche figure le fil d'Ariane de la page active. En haut à droite, le bouton principal démarre (bleu) ou arrête (rouge) l'écoute. Un bandeau contextuel apparaît temporairement sous la barre pour confirmer chaque action (ou en bulle Windows lorsque la fenêtre est cachée)."
                }
            }
        });

        quickStart.Topics.Add(new DocumentationTopic
        {
            Id = "prerequisites",
            CategoryTitle = quickStart.Title,
            Title = "Prérequis & compatibilité Outlook / Exchange",
            Badge = "Prérequis",
            Summary = "Vérifiez la compatibilité entre votre serveur Exchange (Microsoft 365 ou sur site), Outlook Classic et votre poste Windows.",
            TargetSection = NavigationSection.Desktop,
            TargetSectionLabel = "Vérifier mon diagnostic",
            Steps = new[]
            {
                new DocumentationStep
                {
                    Number = 1,
                    Title = "Microsoft Exchange + Outlook Classic (Bureau) — Compatibilité Nouvel Outlook",
                    Description = "Microsoft Exchange (Exchange Online / Microsoft 365 ou Exchange Server) est parfaitement supporté dès lors que votre compte est configuré dans Microsoft Outlook Classic (Office 2016, 2019, 2021 ou Microsoft 365 Desktop).\nLe « Nouvel Outlook » (application Web / Microsoft Store) seul ne suffit pas car Microsoft y a supprimé l'API COM/MAPI locale."
                },
                new DocumentationStep
                {
                    Number = 2,
                    Title = "Astuce : utiliser le Nouvel Outlook au quotidien tout en gardant Outlook Classic en arrière-plan",
                    Description = "Outlook Classic et le Nouvel Outlook peuvent coexister sur le même PC sans conflit. Si vous préférez travailler dans le Nouvel Outlook, configurez simplement votre compte Exchange une seule fois dans un profil Outlook Classic puis fermez sa fenêtre : Relais Outlook utilisera automatiquement le moteur MAPI d'Outlook Classic en arrière-plan (sans jamais afficher la fenêtre d'Outlook Classic) pendant que vous utilisez le Nouvel Outlook."
                },
                new DocumentationStep
                {
                    Number = 3,
                    Title = "Support 100 % multi-boîtes (comptes secondaires & boîtes partagées)",
                    Description = "Si plusieurs boîtes mail sont configurées dans votre profil Outlook (compte principal, comptes secondaires Exchange/IMAP et boîtes partagées), Relais Outlook scanne et surveille automatiquement la boîte de réception de chaque boîte active. Les archives en ligne et fichiers .pst restent volontairement hors écoute temps réel afin d'éviter des transferts massifs involontaires."
                },
                new DocumentationStep
                {
                    Number = 4,
                    Title = "Historique du mode Exchange mis en cache (.ost) & Windows sans admin",
                    Description = "• Dans Outlook Classic connecté à Exchange, si le curseur de cache est réglé sur « 1 an », seuls les emails de la dernière année sont synchronisés dans la boîte principale (réglez-le sur « Tous » dans Fichier → Paramètres du compte → Modifier pour scanner plus loin, ou utilisez l'Archive en ligne / vos .pst).\n• Aucun compte administrateur ni élévation UAC n'est nécessaire sur Windows 10 et Windows 11, et aucun Runtime .NET n'est à installer : la version distribuée est autonome (le runtime .NET 9 est embarqué dans RelaisOutlook.exe)."
                }
            },
            Callouts = new[]
            {
                new DocumentationCallout
                {
                    Kind = "Warning",
                    Title = "Comment distinguer Outlook Classic du Nouvel Outlook ?",
                    Body = "Dans Outlook Classic, le ruban supérieur affiche l'onglet « Fichier » (avec Paramètres du compte et Ouvrir et exporter → Fichier de données Outlook .pst). Si seul le Nouvel Outlook est ouvert, désactivez l'interrupteur « Nouvel Outlook » en haut à droite une fois pour configurer votre profil Outlook Classic, puis vous pourrez repasser sur le Nouvel Outlook si vous le souhaitez."
                },
                new DocumentationCallout
                {
                    Kind = "Info",
                    Title = "Et si Outlook Classic n'est pas disponible du tout sur le poste ?",
                    Body = "Si votre organisation n'autorise que le Nouvel Outlook (sans Outlook Classic installé), utilisez directement une règle serveur dans le Nouvel Outlook (Paramètres → Courrier → Règles) ou un flux Power Automate."
                }
            }
        });
        categories.Add(quickStart);

        // =====================================================================
        // 2. INSTALLATION — TOUS LES SCÉNARIOS
        // =====================================================================
        DocumentationCategory install = new() { Id = "install", Icon = "2.", Title = "Installation (tous les scénarios)", IsExpanded = true };
        install.Topics.Add(new DocumentationTopic
        {
            Id = "install-standard",
            CategoryTitle = install.Title,
            Title = "Scénario 1 : Installation sans droits admin (Recommandé)",
            Badge = "Recommandé",
            Summary = "Installe proprement Relais Outlook dans votre profil utilisateur, crée un raccourci Bureau et propose le démarrage discret automatique.",
            Steps = new[]
            {
                new DocumentationStep
                {
                    Number = 1,
                    Title = "Récupérer le package autonome",
                    Description = "Téléchargez RelaisOutlook-win-x64-autonome.zip (page Releases GitHub) et extrayez-le, ou copiez le dossier publish\\win-x64-self-contained sur le poste cible Windows 10/11. Rien d'autre n'est à installer : le runtime .NET 9 est déjà inclus."
                },
                new DocumentationStep
                {
                    Number = 2,
                    Title = "Exécuter Installer-Sans-Admin.bat",
                    Description = "Double-cliquez sur le script Installer-Sans-Admin.bat. Aucune fenêtre d'élévation administrateur (UAC) n'apparaît.",
                    CodeSnippet = "Installer-Sans-Admin.bat"
                },
                new DocumentationStep
                {
                    Number = 3,
                    Title = "Ce que fait automatiquement l'installeur",
                    Description = "• Copie les fichiers dans votre profil : %LOCALAPPDATA%\\RelaisOutlook\n• Préserve un éventuel fichier config.json déjà existant\n• Crée un raccourci sur votre Bureau : %USERPROFILE%\\Desktop\\Relais Outlook.cmd\n• Vous propose d'activer le démarrage automatique discret (--hidden) via le dossier Démarrage utilisateur.",
                    CodeSnippet = "%LOCALAPPDATA%\\RelaisOutlook\\RelaisOutlook.exe"
                },
                new DocumentationStep
                {
                    Number = 4,
                    Title = "Lancer l'application",
                    Description = "Répondez « O » à la dernière question du script ou utilisez le raccourci « Relais Outlook » créé sur votre Bureau."
                }
            },
            Callouts = new[]
            {
                new DocumentationCallout
                {
                    Kind = "Info",
                    Title = "Mises à jour sans perte de configuration",
                    Body = "Relancer Installer-Sans-Admin.bat avec une version plus récente met à jour les binaires dans %LOCALAPPDATA%\\RelaisOutlook sans effacer vos destinataires, règles ni historique (config.json)."
                },
                new DocumentationCallout
                {
                    Kind = "Tip",
                    Title = "Message bleu « Windows a protégé votre ordinateur » (SmartScreen)",
                    Body = "Au premier lancement d'une application téléchargée non signée, Windows peut afficher cet avertissement. Cliquez sur « Informations complémentaires » puis « Exécuter quand même ». Aucun droit administrateur n'est demandé."
                }
            }
        });

        install.Topics.Add(new DocumentationTopic
        {
            Id = "install-portable",
            CategoryTitle = install.Title,
            Title = "Scénario 2 : Exécution 100 % portable (sans installation)",
            Badge = "0 installation",
            Summary = "Utilisez Relais Outlook directement depuis un dossier personnel (Documents, Bureau ou clé USB) sans créer de raccourci ni modifier la session.",
            Steps = new[]
            {
                new DocumentationStep
                {
                    Number = 1,
                    Title = "Copier le dossier autonome",
                    Description = "Placez le contenu du package autonome (RelaisOutlook.exe et ses 5 DLL natives WPF) dans n'importe quel répertoire accessible par votre utilisateur (Documents, Bureau, clé USB). Gardez bien tous les fichiers ensemble dans le même dossier."
                },
                new DocumentationStep
                {
                    Number = 2,
                    Title = "Démarrer directement RelaisOutlook.exe",
                    Description = "Double-cliquez sur RelaisOutlook.exe. L'application s'ouvre immédiatement et se connecte à votre profil Outlook Classic.",
                    CodeSnippet = "RelaisOutlook.exe"
                },
                new DocumentationStep
                {
                    Number = 3,
                    Title = "Où est sauvegardée la configuration ?",
                    Description = "Même en mode portable, vos réglages et votre historique de transferts sont sauvegardés automatiquement de manière atomique dans votre profil utilisateur Windows :",
                    CodeSnippet = "%LOCALAPPDATA%\\RelaisOutlook\\config.json"
                }
            },
            Callouts = new[]
            {
                new DocumentationCallout
                {
                    Kind = "Tip",
                    Title = "Lancement discret en ligne de commande",
                    Body = "Ajoutez l'argument --hidden pour démarrer directement l'application masquée près de l'horloge Windows (System Tray) : RelaisOutlook.exe --hidden"
                }
            }
        });

        install.Topics.Add(new DocumentationTopic
        {
            Id = "install-self-contained",
            CategoryTitle = install.Title,
            Title = "Scénario 3 : Produire le package autonome (rien à installer chez l'utilisateur)",
            Badge = "Autonome",
            Summary = "Comment est fabriquée la version autonome qui embarque le runtime .NET 9 Desktop, pour que l'utilisateur final n'installe strictement rien.",
            Steps = new[]
            {
                new DocumentationStep
                {
                    Number = 1,
                    Title = "Méthode en un clic sur le poste de build",
                    Description = "Lancez scripts\\Build-Portable.bat. Il compile, teste, récupère une seule fois les runtime packs officiels Microsoft (Internet requis uniquement sur ce poste de build) et produit publish\\win-x64-self-contained (≈ 70 Mo). Depuis Visual Studio : clic droit sur RelaisOutlook.Desktop → Publier → profil « Autonome-win-x64 ».",
                    CodeSnippet = "scripts\\Build-Portable.bat"
                },
                new DocumentationStep
                {
                    Number = 2,
                    Title = "Commande équivalente",
                    Description = "Le profil de publication correspond à la commande suivante (mono-fichier compressé, DLL natives WPF conservées à côté de l'exécutable pour ne rien extraire dans %TEMP%) :",
                    CodeSnippet = "dotnet publish src/RelaisOutlook.Desktop/RelaisOutlook.Desktop.csproj -p:PublishProfile=Autonome-win-x64 -p:TargetPlatformDisplayName=\"Windows 10.0\""
                },
                new DocumentationStep
                {
                    Number = 3,
                    Title = "Outlook 32 bits : rien de spécial à faire",
                    Description = "Outlook est un serveur COM hors processus : l'exécutable 64 bits dialogue normalement avec un Outlook Classic 32 bits. Une variante win-x86 n'est utile que pour une édition 32 bits de Windows 10."
                }
            },
            Callouts = new[]
            {
                new DocumentationCallout
                {
                    Kind = "Info",
                    Title = "Toujours zéro bibliothèque tierce",
                    Body = "Les runtime packs téléchargés sur le poste de build sont le runtime .NET officiel de Microsoft, simplement copié dans le package. Le code source ne contient toujours aucune référence NuGet (0 <PackageReference>)."
                }
            }
        });

        install.Topics.Add(new DocumentationTopic
        {
            Id = "install-offline-build",
            CategoryTitle = install.Title,
            Title = "Scénario 4 : Compiler depuis les sources (développeurs)",
            Badge = "Sources",
            Summary = "Compilez, testez et lancez l'application depuis le code source avec le SDK .NET 9 (aucune bibliothèque tierce à télécharger).",
            Steps = new[]
            {
                new DocumentationStep
                {
                    Number = 1,
                    Title = "Méthode en un clic : Build-Portable.bat",
                    Description = "Double-cliquez sur scripts\\Build-Portable.bat. Il compile la solution en Release, exécute tous les tests unitaires et publie le package autonome dans publish\\win-x64-self-contained.",
                    CodeSnippet = "scripts\\Build-Portable.bat"
                },
                new DocumentationStep
                {
                    Number = 2,
                    Title = "Méthode manuelle (PowerShell / Invite de commandes)",
                    Description = "Exécutez les commandes suivantes depuis la racine du dépôt (le fichier nuget.config contient <clear /> pour bloquer tout accès externe) :",
                    CodeSnippet = "dotnet build RelaisOutlook.sln -c Release -p:TargetPlatformDisplayName=\"Windows 10.0\"\ndotnet run --project tests/RelaisOutlook.Tests/RelaisOutlook.Tests.csproj -c Release --no-build"
                },
                new DocumentationStep
                {
                    Number = 3,
                    Title = "Lancer depuis Visual Studio 2022 (17.12+)",
                    Description = "Ouvrez RelaisOutlook.sln, faites un clic droit sur « RelaisOutlook.Desktop » → « Définir en tant que projet de démarrage », puis appuyez sur F5."
                }
            }
        });

        install.Topics.Add(new DocumentationTopic
        {
            Id = "install-powershell",
            CategoryTitle = install.Title,
            Title = "Scénario 5 : Déploiement par script PowerShell autonome (.ps1)",
            Badge = "Script .ps1",
            Summary = "Exportez un script PowerShell pré-rempli avec vos destinataires, règles et fichiers .pst si vous souhaitez exécuter le relais en ligne de commande.",
            TargetSection = NavigationSection.Desktop,
            TargetSectionLabel = "Ouvrir Déploiement Bureau",
            Steps = new[]
            {
                new DocumentationStep
                {
                    Number = 1,
                    Title = "Configurer d'abord vos destinataires et règles",
                    Description = "Les scripts exportés reprennent automatiquement vos destinataires actifs, vos exclusions de domaines, vos règles MAPI et la liste de vos fichiers .pst."
                },
                new DocumentationStep
                {
                    Number = 2,
                    Title = "Exporter depuis « Déploiement Bureau »",
                    Description = "Ouvrez l'onglet « Déploiement Bureau » et cliquez sur « Exporter Relais-Outlook.ps1 » ou « Exporter le pack Windows (.zip) »."
                },
                new DocumentationStep
                {
                    Number = 3,
                    Title = "Exécuter le script sans droits administrateur",
                    Description = "Lancez le script dans une console PowerShell standard (en mode -STA obligatoire pour COM Outlook) :",
                    CodeSnippet = "powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File .\\Relais-Outlook-Autonome.ps1"
                }
            }
        });
        categories.Add(install);

        // =====================================================================
        // 3. GUIDE DES ÉCRANS & CONFIGURATION
        // =====================================================================
        DocumentationCategory config = new() { Id = "config", Icon = "3.", Title = "Écrans & Configuration", IsExpanded = true };
        config.Topics.Add(new DocumentationTopic
        {
            Id = "screen-recent-transfers",
            CategoryTitle = config.Title,
            Title = "Transferts récents : historique, filtres et renvoi",
            Badge = "Écran 1",
            Summary = "Suivez tous les emails transférés, consultez leurs détails techniques (dossier, aperçu du corps, état lu) et renvoyez un message en 1 clic.",
            TargetSection = NavigationSection.Transfers,
            TargetSectionLabel = "Ouvrir Transferts récents",
            Steps = new[]
            {
                new DocumentationStep
                {
                    Number = 1,
                    Title = "Rechercher et filtrer par origine (dont les erreurs)",
                    Description = "La zone de recherche filtre instantanément par objet, nom/adresse de l'expéditeur, destinataire ou dossier MAPI. Les 5 onglets isolent :\n• Tous : l'ensemble de l'historique.\n• Réceptions auto : emails transférés automatiquement à l'arrivée (NewMailEx / veille).\n• Archives : emails issus d'un dossier ou magasin d'archives en ligne.\n• Fichiers .pst : emails transférés depuis un ancien fichier .pst monté.\n• Erreurs : tous les transferts échoués (survolez le badge rouge « Erreur » avec la souris pour lire la cause exacte)."
                },
                new DocumentationStep
                {
                    Number = 2,
                    Title = "Déplier les détails d'un transfert (▸)",
                    Description = "Cliquez sur le chevron « ▸ » à gauche d'une ligne pour afficher un extrait du corps (140 premiers caractères), le chemin complet du dossier Outlook, la date exacte de réception, la taille en Ko et si l'original a été marqué comme lu. L'icône « 📎 » indique la présence de pièces jointes."
                },
                new DocumentationStep
                {
                    Number = 3,
                    Title = "Renvoyer un message manuellement (↻ Renvoyer)",
                    Description = "Le bouton « ↻ Renvoyer » relance le transfert de cet email depuis Outlook vers vos destinataires actuellement actifs (utile si vous venez d'ajouter un nouveau destinataire)."
                },
                new DocumentationStep
                {
                    Number = 4,
                    Title = "Conservation de l'historique entre redémarrages",
                    Description = "Les 250 transferts les plus récents sont sauvegardés automatiquement dans %LOCALAPPDATA%\\RelaisOutlook\\config.json afin de rester visibles même après un redémarrage du PC."
                }
            }
        });

        config.Topics.Add(new DocumentationTopic
        {
            Id = "config-source-and-sender",
            CategoryTitle = config.Title,
            Title = "Choisir les boîtes sources & le compte expéditeur",
            Badge = "Nouveau",
            Summary = "Activez le transfert uniquement sur les boîtes mail de votre choix et désignez quel email (compte Outlook ou SMTP externe) extrait et expédie vos messages.",
            TargetSection = NavigationSection.Recipients,
            TargetSectionLabel = "Configurer boîtes & expéditeur",
            Steps = new[]
            {
                new DocumentationStep
                {
                    Number = 1,
                    Title = "Choisir sur quelles boîtes détectées activer le transfert",
                    Description = "Après la détection automatique de vos boîtes Outlook (compte principal, comptes secondaires et boîtes partagées), cochez ou décochez « Activer le transfert » pour chaque boîte dans « Redirections & Règles » ou directement dans « Boîtes Outlook ». Le changement s'applique immédiatement, même si l'écoute est déjà en cours."
                },
                new DocumentationStep
                {
                    Number = 2,
                    Title = "Mode 1 : Automatique (boîte d'origine)",
                    Description = "Par défaut, la boîte qui reçoit l'email le transfère elle-même nativement via Outlook."
                },
                new DocumentationStep
                {
                    Number = 3,
                    Title = "Mode 2 (Recommandé 2FA, permanent) : Compte connecté dans Outlook",
                    Description = "Pour utiliser Gmail, Hotmail, Outlook.com, Yahoo ou un compte Exchange avec double authentification (2FA) sans aucune configuration technique ni expiration : ajoutez le compte une seule fois dans Outlook Classic (Fichier → Ajouter un compte), cliquez sur « Actualiser les comptes » dans Relais Outlook, puis sélectionnez-le. Relais Outlook extrait intégralement chaque email reçu (HTML/texte, images CID et pièces jointes) et l'envoie via ce compte indéfiniment."
                },
                new DocumentationStep
                {
                    Number = 4,
                    Title = "Mode 3 (Permanent, sans ajouter le compte à Outlook) : Connexion directe auto-configurée",
                    Description = "Saisissez simplement votre adresse email et votre mot de passe : Relais Outlook détecte automatiquement le serveur SMTP, le port et TLS pour Gmail, Yahoo, iCloud, OVH, Orange, Free, SFR, La Poste, GMX, Zoho et Fastmail. Pour Gmail/Yahoo/iCloud avec 2FA, un bouton ouvre en 1 clic la page officielle du « Code d'accès (Mot de passe d'application) » de 16 lettres (permanent, ne se déconnecte jamais, zéro console Cloud, espaces nettoyés automatiquement)."
                },
                new DocumentationStep
                {
                    Number = 5,
                    Title = "Mode 4 (Avancé / Entreprise) : Connexion navigateur OAuth 2.0",
                    Description = "Permet à un administrateur ou éditeur de déployer une connexion navigateur 1-clic Microsoft Entra ID (Microsoft Graph API, jeton glissant permanent) en plaçant un fichier oauth-defaults.json à côté de RelaisOutlook.exe."
                }
            },
            Callouts = new[]
            {
                new DocumentationCallout
                {
                    Kind = "Tip",
                    Title = "Pourquoi privilégier le compte Outlook ou le Code d'accès (16 lettres) pour Gmail ?",
                    Body = "Sur Gmail, un compte ajouté dans Outlook Classic ou un Mot de passe d'application (16 lettres sur myaccount.google.com/apppasswords) reste connecté indéfiniment sans jamais se déconnecter et sans toucher à Google Cloud Console."
                },
                new DocumentationCallout
                {
                    Kind = "Info",
                    Title = "Gestion intelligente des pièces jointes volumineuses & conservation de la mise en forme",
                    Body = "• Pièce jointe individuellement trop lourde (ex. 100 Mo sur Gmail 25 Mo) : tout l'email est transféré avec sa mise en forme d'origine (couleurs, gras, italique, tableaux, images) et une note Relais Outlook indique le nom, le type (PDF, Word, PowerPoint…) et la taille du fichier non livré.\n• Plusieurs pièces jointes dont la somme dépasse la limite : envoi automatique fractionné avec compteur ([1/N], [2/N]…) en regroupant le maximum de pièces jointes par email."
                }
            }
        });

        config.Topics.Add(new DocumentationTopic
        {
            Id = "config-recipients",
            CategoryTitle = config.Title,
            Title = "Redirections : gérer les adresses destinataires",
            Badge = "Obligatoire",
            Summary = "Ajoutez une ou plusieurs boîtes cibles, attribuez des libellés et activez ou mettez en pause individuellement chaque redirection.",
            TargetSection = NavigationSection.Recipients,
            TargetSectionLabel = "Gérer mes destinataires",
            Steps = new[]
            {
                new DocumentationStep
                {
                    Number = 1,
                    Title = "Ajout simple ou groupé",
                    Description = "Dans « Redirections & Règles », saisissez une adresse ou plusieurs adresses séparées par une virgule, un point-virgule ou un espace (ex. secours@domaine.fr; archive@domaine.fr), ajoutez un libellé facultatif puis cliquez sur « + Ajouter »."
                },
                new DocumentationStep
                {
                    Number = 2,
                    Title = "Activer, mettre en pause ou retirer",
                    Description = "Décochez « Actif » devant une adresse pour suspendre temporairement ses transferts tout en conservant son compteur d'envois. Cliquez sur « Retirer » pour supprimer définitivement l'entrée."
                },
                new DocumentationStep
                {
                    Number = 3,
                    Title = "Redirection multi-destinataires",
                    Description = "Si plusieurs adresses sont actives simultanément, chaque email éligible est transféré vers toutes ces adresses en une seule opération Outlook."
                }
            }
        });

        config.Topics.Add(new DocumentationTopic
        {
            Id = "config-rules",
            CategoryTitle = config.Title,
            Title = "Règles MAPI, Classe 43, anti-doublon et exclusions",
            Badge = "Filtrage",
            Summary = "Comprenez chaque réglage MAPI et affinez quels emails sont transférés, marqués comme lus ou ignorés.",
            TargetSection = NavigationSection.Recipients,
            TargetSectionLabel = "Configurer les règles MAPI",
            Steps = new[]
            {
                new DocumentationStep
                {
                    Number = 1,
                    Title = "Marquer le message d'origine comme lu (UnRead = false)",
                    Description = "Lorsqu'elle est cochée, chaque email transféré est automatiquement marqué comme lu dans votre boîte Outlook d'origine après l'envoi réussi."
                },
                new DocumentationStep
                {
                    Number = 2,
                    Title = "Traiter uniquement les emails standard (Classe 43 / IPM.Note)",
                    Description = "Dans Outlook MAPI, chaque type d'objet possède un code numérique : 43 correspond à un courriel classique (IPM.Note). Laisser cette case cochée exclut les invitations calendrier, accusés de lecture, rapports d'erreur et tâches."
                },
                new DocumentationStep
                {
                    Number = 3,
                    Title = "Éviter les doublons (catégorie RelaisOutlookTransfere)",
                    Description = "Appose la catégorie Outlook « RelaisOutlookTransfere » sur chaque message transféré (visible dans la colonne Catégories d'Outlook). Lors de scans futurs ou sur des archives/.pst, ces messages sont automatiquement ignorés."
                },
                new DocumentationStep
                {
                    Number = 4,
                    Title = "Proposer la redirection après un scan d'archives ou montage .pst",
                    Description = "Lorsque cette option est active, la fenêtre de confirmation de redirection par lot s'ouvre automatiquement dès qu'un scan d'archives ou le montage d'un .pst découvre des emails en attente."
                },
                new DocumentationStep
                {
                    Number = 5,
                    Title = "Intervalle de veille de sécurité (5 à 600 s) & Domaines exclus",
                    Description = "• Intervalle de veille : délai entre deux vérifications/synchronisations Exchange (60 s recommandées). Plus il est court, plus la réaction est rapide lorsque Outlook est fermé.\n• Domaines exclus : saisissez un domaine (ex. newsletter.exemple.fr) puis cliquez sur « Exclure » pour bloquer automatiquement tout expéditeur *@newsletter.exemple.fr."
                }
            }
        });

        config.Topics.Add(new DocumentationTopic
        {
            Id = "config-startup",
            CategoryTitle = config.Title,
            Title = "Démarrage automatique Windows (3 stratégies sans admin)",
            Badge = "0 admin",
            Summary = "Faites démarrer Relais Outlook automatiquement à l'ouverture de session Windows 10/11, même sur un poste verrouillé par GPO.",
            TargetSection = NavigationSection.Recipients,
            TargetSectionLabel = "Régler le démarrage Windows",
            Steps = new[]
            {
                new DocumentationStep
                {
                    Number = 1,
                    Title = "Activer le lancement à l'ouverture de session",
                    Description = "Dans « Redirections & Règles » (ou « Déploiement Bureau »), cochez « Lancer automatiquement Relais Outlook à l'ouverture de session Windows »."
                },
                new DocumentationStep
                {
                    Number = 2,
                    Title = "Options de comportement au démarrage",
                    Description = "• Démarrer discrètement (--hidden) : s'ouvre directement dans la zone de notification sans afficher de fenêtre.\n• Activer automatiquement l'écoute NewMailEx : démarre les transferts automatiques dès l'ouverture de session."
                },
                new DocumentationStep
                {
                    Number = 3,
                    Title = "Choisir parmi les 3 méthodes sans droits administrateur",
                    Description = "1. Dossier Démarrage + repli HKCU\\Run (Recommandé) : crée un lanceur dans le dossier Startup utilisateur et utilise HKCU\\Run uniquement en secours.\n2. Dossier Démarrage uniquement : n'écrit jamais dans le registre (idéal si HKCU est bloqué par GPO).\n3. Clé registre HKCU\\Run uniquement : inscription directe dans le registre utilisateur sans fichier dans Startup.",
                    CodeSnippet = "%APPDATA%\\Microsoft\\Windows\\Start Menu\\Programs\\Startup\\RelaisOutlook-Startup.cmd"
                }
            }
        });

        config.Topics.Add(new DocumentationTopic
        {
            Id = "screen-mailboxes",
            CategoryTitle = config.Title,
            Title = "Boîtes Outlook : explorateur et transfert unitaire",
            Badge = "Écran 3",
            Summary = "Parcourez vos magasins Exchange et sous-dossiers de messagerie, filtrez vos emails et transférez un message précis à la demande.",
            TargetSection = NavigationSection.Mailboxes,
            TargetSectionLabel = "Ouvrir Boîtes Outlook",
            Steps = new[]
            {
                new DocumentationStep
                {
                    Number = 1,
                    Title = "Comprendre l'arborescence de gauche (Magasins et dossiers)",
                    Description = "Chaque bloc représente un magasin MAPI (boîte principale .ost, archive en ligne ou .pst monté) avec sa taille disque et le nombre total d'éléments. En face de chaque dossier de messagerie, les chiffres indiquent « Non lus / Total ». Cliquez sur un dossier pour filtrer le panneau droit, ou sur « Tout afficher » pour revenir à la vue globale."
                },
                new DocumentationStep
                {
                    Number = 2,
                    Title = "Pourquoi certains dossiers Outlook n'apparaissent pas ?",
                    Description = "Pour garder une liste propre et pertinente, Relais Outlook masque automatiquement les dossiers non-mail (Contacts, Calendrier, Tâches) et les dossiers techniques cachés d'Exchange (Recipient Cache, Yammer, GUID système)."
                },
                new DocumentationStep
                {
                    Number = 3,
                    Title = "Bouton « Scanner Outlook » et limite de performance",
                    Description = "Cliquez sur « Scanner Outlook » pour rafraîchir les dossiers et charger les 80 emails les plus récents par dossier (triés du plus récent au plus ancien), garantissant une analyse rapide même sur de grosses boîtes."
                },
                new DocumentationStep
                {
                    Number = 4,
                    Title = "Statuts et bouton « Transférer »",
                    Description = "Les filtres « Tous / Non lus / Transférés » et la recherche rapide permettent de cibler un message précis. Chaque ligne affiche son statut (« Non lu », « En attente », « Transféré » ou « Erreur ») et un bouton « Transférer » pour l'envoyer immédiatement vers vos destinataires actifs."
                }
            }
        });

        config.Topics.Add(new DocumentationTopic
        {
            Id = "config-pst",
            CategoryTitle = config.Title,
            Title = "Archives en ligne & anciens fichiers .pst",
            Badge = "Écran 4",
            Summary = "Distinguez archives en ligne et fichiers .pst, montez un ancien .pst (AddStore), transférez par lot avec Pause/Annuler et démontez proprement.",
            TargetSection = NavigationSection.Archives,
            TargetSectionLabel = "Ouvrir Archives & PST",
            Steps = new[]
            {
                new DocumentationStep
                {
                    Number = 1,
                    Title = "Différence entre « Archive en ligne » et « Fichier .pst »",
                    Description = "• Archive en ligne : magasin Exchange d'archivage ou dossier dont le nom contient « Archive », « Ancien » ou « Historique ».\n• Fichier .pst : fichier d'archive Outlook stocké localement sur votre disque dur ou une clé de sauvegarde."
                },
                new DocumentationStep
                {
                    Number = 2,
                    Title = "Monter un ancien fichier .pst (AddStore)",
                    Description = "Cliquez sur « Parcourir (.pst) » (ou collez le chemin du fichier), cochez éventuellement « Démonter automatiquement après redirection », puis cliquez sur « Monter et scanner le .pst ». Outlook attache le fichier et scanne récursivement tous ses sous-dossiers."
                },
                new DocumentationStep
                {
                    Number = 3,
                    Title = "Sélectionner et lancer une redirection par lot",
                    Description = "Utilisez la liste déroulante des dossiers, les filtres source (Toutes sources / .pst / En ligne) et statut (Tous / À rediriger / Redirigés), cochez les messages voulus (ou cliquez sur « Tout sélectionner » / « Tout rediriger ») puis validez la fenêtre modale de confirmation (qui récapitule dossiers, destinataires actifs, marquage lu et anti-doublon)."
                },
                new DocumentationStep
                {
                    Number = 4,
                    Title = "Suivi en direct et démontage (RemoveStore)",
                    Description = "Pendant un transfert massif, la barre de progression affiche le sujet en cours et les compteurs (Transférés, Ignorés, Erreurs) avec les boutons « Pause / Reprendre » et « Annuler ». Cliquez sur « Démonter » pour détacher un .pst d'Outlook sans jamais supprimer votre fichier .pst sur disque."
                }
            }
        });
        categories.Add(config);

        // =====================================================================
        // 4. MODULE DÉPLOIEMENT BUREAU (EXPLIQUÉ EN DÉTAIL)
        // =====================================================================
        DocumentationCategory deployModule = new() { Id = "deploy-module", Icon = "4.", Title = "Module Déploiement Bureau", IsExpanded = true };
        deployModule.Topics.Add(new DocumentationTopic
        {
            Id = "deploy-url-and-link",
            CategoryTitle = deployModule.Title,
            Title = "À quoi sert l'URL http://127.0.0.1:47891 et les boutons de liaison ?",
            Badge = "Explication clé",
            Summary = "Comprenez enfin la carte « Liaison directe » : différence entre COM natif (usage normal) et l'URL locale avec le port 47891 (agent pont PowerShell facultatif).",
            TargetSection = NavigationSection.Desktop,
            TargetSectionLabel = "Ouvrir Déploiement Bureau",
            Steps = new[]
            {
                new DocumentationStep
                {
                    Number = 1,
                    Title = "En usage normal : vous n'avez PAS besoin de toucher à l'URL !",
                    Description = "Par défaut, Relais Outlook se connecte directement à Outlook Classic en C# natif (mode « Outlook COM natif »). Aucun serveur HTTP ni port réseau n'est utilisé dans ce mode : tout reste local en mémoire entre RelaisOutlook.exe et Outlook."
                },
                new DocumentationStep
                {
                    Number = 2,
                    Title = "Qu'est-ce que l'URL « http://127.0.0.1:47891 » ?",
                    Description = "• 127.0.0.1 est l'adresse de bouclage locale (localhost) : elle désigne uniquement votre propre ordinateur et n'est jamais accessible depuis Internet ni depuis le réseau d'entreprise.\n• 47891 est le port TCP local (non privilégié, 0 droit admin) sur lequel écoute un « agent pont PowerShell » facultatif (Relais-Outlook-Agent.ps1) si vous choisissez de le lancer manuellement.\n• Utilité : ce pont local sert uniquement dans des cas avancés ou de secours (par exemple pour relier un processus PowerShell séparé ou un outil local sur la même machine qui interroge /api/status).",
                    CodeSnippet = "http://127.0.0.1:47891"
                },
                new DocumentationStep
                {
                    Number = 3,
                    Title = "Bouton bleu « Reconnecter COM natif » vs « Tester l'agent HTTP »",
                    Description = "• Reconnecter COM natif (recommandé) : ignore le champ URL et force immédiatement une détection directe d'Outlook Classic sur votre PC. Cliquez dessus si vous venez d'ouvrir ou de réparer Outlook.\n• Tester l'agent HTTP : interroge l'URL saisie (ex. http://127.0.0.1:47891/api/status) pour vérifier si un script Relais-Outlook-Agent.ps1 tourne sur ce port. Si aucun agent HTTP ne répond, Relais Outlook retente automatiquement COM natif en secours."
                },
                new DocumentationStep
                {
                    Number = 4,
                    Title = "Lire la ligne de diagnostic & la carte Démarrage",
                    Description = "Sous le titre, la ligne de diagnostic affiche en temps réel votre version de Windows (10/11), la version d'Outlook Desktop détectée et le runtime .NET actif. La carte de droite « Démarrage avec Windows » est un raccourci rapide synchronisé avec l'option de démarrage sans admin de « Redirections & Règles »."
                }
            },
            Callouts = new[]
            {
                new DocumentationCallout
                {
                    Kind = "Tip",
                    Title = "En résumé : quand utiliser le bouton « Tester l'agent HTTP » ?",
                    Body = "Seulement si vous avez volontairement démarré le script Relais-Outlook-Agent.ps1 sur votre poste. Dans 99 % des cas en production, le statut « Application Bureau .NET connectée en COM/MAPI natif » est le mode idéal et vous n'avez rien à configurer dans le champ URL."
                }
            }
        });

        deployModule.Topics.Add(new DocumentationTopic
        {
            Id = "deploy-exports",
            CategoryTitle = deployModule.Title,
            Title = "Les 3 packs d'export (.zip et .ps1) : lequel choisir ?",
            Badge = "Exports",
            Summary = "Découvrez le contenu exact de chacun des 3 boutons d'export de l'onglet Déploiement Bureau et dans quel cas les utiliser.",
            TargetSection = NavigationSection.Desktop,
            TargetSectionLabel = "Ouvrir les exports",
            Steps = new[]
            {
                new DocumentationStep
                {
                    Number = 1,
                    Title = "Pack 1 : « Pack Scripts Windows 10/11 (.zip) »",
                    Description = "Génère une archive complète contenant tous les scripts prêts à l'emploi, pré-remplis avec vos destinataires, règles et fichiers .pst actuels :\n• Relais-Outlook-Autonome.ps1 (script de relais complet)\n• Relais-Outlook-Agent.ps1 (agent pont local 127.0.0.1:47891)\n• Lancer-Relais-Outlook.bat (lanceur portable)\n• Activer-Demarrage-Windows.bat et Desactiver-Demarrage-Windows.bat (0 admin)\n• LISEZMOI.txt."
                },
                new DocumentationStep
                {
                    Number = 2,
                    Title = "Pack 2 : « Script PowerShell autonome (.ps1) »",
                    Description = "Exporte uniquement le fichier Relais-Outlook-Autonome.ps1 pré-rempli avec votre configuration actuelle. Idéal si vous voulez lancer la redirection uniquement en PowerShell (sans l'interface graphique WPF) ou la confier à votre équipe IT pour revue."
                },
                new DocumentationStep
                {
                    Number = 3,
                    Title = "Pack 3 : « Pack Portable Sans Admin (.zip) »",
                    Description = "Archive légère dédiée au déploiement de RelaisOutlook.exe dans %LOCALAPPDATA%\\RelaisOutlook : contient Activer-Demarrage-Windows.bat, Desactiver-Demarrage-Windows.bat, le script autonome de secours et le mémo INSTALLATION-SANS-ADMIN.txt."
                }
            }
        });

        deployModule.Topics.Add(new DocumentationTopic
        {
            Id = "deploy-code-inspector",
            CategoryTitle = deployModule.Title,
            Title = "Inspecteur de scripts en direct (les 4 onglets & audit)",
            Badge = "Transparence",
            Summary = "Prévisualisez, vérifiez et copiez en 1 clic le code exact généré par l'application avant de l'exporter ou de l'exécuter.",
            TargetSection = NavigationSection.Desktop,
            TargetSectionLabel = "Ouvrir l'inspecteur de code",
            Steps = new[]
            {
                new DocumentationStep
                {
                    Number = 1,
                    Title = "À quoi servent les 4 onglets de l'inspecteur ?",
                    Description = "• Script autonome (.ps1) : affiche le code PowerShell complet généré dynamiquement avec vos adresses destinataires, vos règles MAPI, vos domaines exclus et vos .pst.\n• Agent pont local (.ps1) : affiche le code du petit serveur HTTP local sur 127.0.0.1:47891.\n• Démarrage sans admin (.bat) : montre exactement comment le lanceur est créé dans %APPDATA%\\...\\Startup (zéro élévation UAC).\n• Lanceur (.bat) : affiche le script de démarrage portable qui lance RelaisOutlook.exe (ou l'agent PowerShell si l'exécutable est absent)."
                },
                new DocumentationStep
                {
                    Number = 2,
                    Title = "Mise à jour en direct et bouton « Copier le code »",
                    Description = "Dès que vous ajoutez un destinataire, un domaine exclu ou un fichier .pst dans les autres onglets, le code affiché dans l'inspecteur se met à jour automatiquement. Cliquez sur « Copier le code » pour le coller dans un éditeur ou le soumettre à validation sécurité."
                }
            }
        });
        categories.Add(deployModule);

        // =====================================================================
        // 5. CACHER, FERMER ET DÉSINSTALLER
        // =====================================================================
        DocumentationCategory lifecycle = new() { Id = "lifecycle", Icon = "5.", Title = "Cacher, fermer et désinstaller", IsExpanded = true };
        lifecycle.Topics.Add(new DocumentationTopic
        {
            Id = "outlook-closed-background",
            CategoryTitle = lifecycle.Title,
            Title = "Rediriger même lorsque Outlook est fermé",
            Badge = "Arrière-plan",
            Summary = "Comment Relais Outlook continue de recevoir et transférer vos emails Exchange même quand aucune fenêtre Outlook n'est ouverte.",
            TargetSection = NavigationSection.Recipients,
            TargetSectionLabel = "Régler le démarrage & la veille",
            Steps = new[]
            {
                new DocumentationStep
                {
                    Number = 1,
                    Title = "Fonctionnement automatique en arrière-plan MAPI",
                    Description = "Relais Outlook ouvre automatiquement la session MAPI d'Outlook en arrière-plan (sans afficher de fenêtre Outlook) via Logon silencieux. Si vous fermez la fenêtre Outlook pendant que l'écoute tourne, Relais Outlook détecte automatiquement la fermeture et relance la session MAPI silencieusement au cycle suivant."
                },
                new DocumentationStep
                {
                    Number = 2,
                    Title = "Synchronisation Exchange silencieuse (Envoi / Réception)",
                    Description = "À chaque intervalle de veille (60 s par défaut, réglable jusqu'à 5 s dans « Redirections & Règles »), Relais Outlook déclenche un Envoi/Réception silencieux (SendAndReceive) pour récupérer vos nouveaux emails Exchange et vider immédiatement la boîte d'envoi après chaque transfert."
                },
                new DocumentationStep
                {
                    Number = 3,
                    Title = "Vérifier que votre profil Outlook par défaut s'ouvre sans boîte de dialogue",
                    Description = "Dans Windows → Panneau de configuration → Mail (Microsoft Outlook) → Afficher les profils, assurez-vous que l'option « Toujours utiliser ce profil » est cochée afin qu'Outlook n'attende jamais un clic manuel en arrière-plan."
                },
                new DocumentationStep
                {
                    Number = 4,
                    Title = "Configuration recommandée pour un PC allumé en continu",
                    Description = "Dans « Redirections & Règles », cochez :\n• Lancer automatiquement Relais Outlook à l'ouverture de session Windows\n• Démarrer discrètement en arrière-plan (--hidden)\n• Activer automatiquement l'écoute NewMailEx au lancement\nVous pouvez verrouiller votre session Windows (Win + L) : les redirections continuent tant que le PC reste allumé et connecté à Internet (désactivez la mise en veille automatique du PC dans Paramètres Windows → Alimentation)."
                }
            },
            Callouts = new[]
            {
                new DocumentationCallout
                {
                    Kind = "Info",
                    Title = "Et si l'ordinateur est complètement éteint ?",
                    Body = "Relais Outlook est une application locale : elle fonctionne dès que le PC est allumé avec votre session ouverte (même écran verrouillé et Outlook fermé). Pour transférer même lorsque le PC est éteint, il faut une règle côté serveur Microsoft Exchange / Power Automate."
                }
            }
        });

        lifecycle.Topics.Add(new DocumentationTopic
        {
            Id = "hide-app",
            CategoryTitle = lifecycle.Title,
            Title = "Comment cacher l'application (Mode discret System Tray)",
            Badge = "Mode discret",
            Summary = "Laissez Relais Outlook travailler silencieusement en arrière-plan près de l'horloge Windows sans encombrer la barre des tâches.",
            Steps = new[]
            {
                new DocumentationStep
                {
                    Number = 1,
                    Title = "Méthode 1 : Bouton « Réduire dans la zone de notification »",
                    Description = "En bas de la barre latérale gauche, cliquez sur « Réduire dans la zone de notification ». La fenêtre disparaît immédiatement de la barre des tâches mais l'application reste active dans le System Tray (icône enveloppe bleue près de l'horloge Windows, parfois dans le chevron « ^ »)."
                },
                new DocumentationStep
                {
                    Number = 2,
                    Title = "Méthode 2 : Fermer la fenêtre (✕) pendant que l'écoute est active",
                    Description = "Lorsque l'écoute NewMailEx est en cours (« Active »), cliquer sur la croix ✕ en haut à droite masque automatiquement la fenêtre dans la zone de notification au lieu d'interrompre vos redirections."
                },
                new DocumentationStep
                {
                    Number = 3,
                    Title = "Méthode 3 : Démarrer directement caché (--hidden)",
                    Description = "Activez l'option « Démarrer discrètement en arrière-plan (--hidden) » dans « Redirections & Règles », ou lancez manuellement l'exécutable avec l'argument --hidden :",
                    CodeSnippet = "RelaisOutlook.exe --hidden"
                },
                new DocumentationStep
                {
                    Number = 4,
                    Title = "Comment réafficher la fenêtre cachée ?",
                    Description = "Cliquez sur l'icône bleue Relais Outlook près de l'horloge Windows (ou cliquez d'abord sur le chevron « ^ » si Windows la regroupe) :\n• Double-clic sur l'icône → réouvre immédiatement la fenêtre.\n• Clic droit → « Ouvrir Relais Outlook » ou « Démarrer / Arrêter l'écoute »."
                }
            },
            Callouts = new[]
            {
                new DocumentationCallout
                {
                    Kind = "Tip",
                    Title = "Épingler l'icône près de l'horloge Windows 11",
                    Body = "Faites glisser l'icône bleue Relais Outlook depuis le menu chevron « ^ » directement sur la barre des tâches à côté de l'horloge pour voir en un coup d'œil son état (en veille ou écoute active)."
                }
            }
        });

        lifecycle.Topics.Add(new DocumentationTopic
        {
            Id = "close-app",
            CategoryTitle = lifecycle.Title,
            Title = "Comment fermer complètement l'application",
            Badge = "Arrêt propre",
            Summary = "Quittez définitivement Relais Outlook afin de stopper l'écoute, libérer proprement les objets COM d'Outlook et fermer l'icône System Tray.",
            Steps = new[]
            {
                new DocumentationStep
                {
                    Number = 1,
                    Title = "Méthode 1 (Toujours disponible) : Menu de l'icône System Tray → Quitter",
                    Description = "Faites un clic droit sur l'icône bleue Relais Outlook près de l'horloge Windows (zone de notification / chevron « ^ »), puis cliquez sur « Quitter ». Cela coupe proprement l'écoute NewMailEx, libère COM et ferme définitivement l'application."
                },
                new DocumentationStep
                {
                    Number = 2,
                    Title = "Méthode 2 : Arrêter l'écoute puis fermer la fenêtre (✕)",
                    Description = "Cliquez sur le bouton rouge « ■ Arrêter l'écoute » en haut à droite de la fenêtre principale, puis cliquez sur la croix ✕. Lorsque l'écoute est en veille, fermer la fenêtre quitte complètement l'application."
                },
                new DocumentationStep
                {
                    Number = 3,
                    Title = "Méthode d'urgence (si la fenêtre ne répond pas)",
                    Description = "Dans le Gestionnaire des tâches (Ctrl + Maj + Échap) ou en ligne de commande utilisateur (sans droits admin), arrêtez uniquement le processus RelaisOutlook.exe :",
                    CodeSnippet = "taskkill /IM RelaisOutlook.exe /F"
                }
            },
            Callouts = new[]
            {
                new DocumentationCallout
                {
                    Kind = "Warning",
                    Title = "Différence entre ✕ (écoute active) et Quitter",
                    Body = "Tant que l'écoute est active, la croix ✕ cache uniquement la fenêtre dans la zone de notification pour éviter d'arrêter par erreur vos transferts automatiques. Utilisez « Quitter » dans le System Tray (ou arrêtez l'écoute d'abord) pour fermer définitivement le programme."
                }
            }
        });

        lifecycle.Topics.Add(new DocumentationTopic
        {
            Id = "uninstall-app",
            CategoryTitle = lifecycle.Title,
            Title = "Comment désinstaller proprement (sans droits admin)",
            Badge = "Désinstallation",
            Summary = "Supprimez complètement Relais Outlook, son démarrage automatique et son raccourci Bureau en choisissant de conserver ou non votre configuration.",
            Steps = new[]
            {
                new DocumentationStep
                {
                    Number = 1,
                    Title = "Méthode automatique (Recommandée) : Desinstaller-Sans-Admin.bat",
                    Description = "Double-cliquez sur Desinstaller-Sans-Admin.bat (situé dans %LOCALAPPDATA%\\RelaisOutlook ou dans le dossier scripts\\). Aucun droit administrateur n'est demandé.",
                    CodeSnippet = "%LOCALAPPDATA%\\RelaisOutlook\\Desinstaller-Sans-Admin.bat"
                },
                new DocumentationStep
                {
                    Number = 2,
                    Title = "Ce que nettoie le script de désinstallation",
                    Description = "• Arrête proprement toute instance active de RelaisOutlook.exe\n• Supprime le lanceur du dossier Démarrage utilisateur\n• Supprime l'entrée registre utilisateur HKCU\\...\\Run\\RelaisOutlook (si présente)\n• Supprime le raccourci Bureau « Relais Outlook.cmd »\n• Vous demande si vous souhaitez conserver config.json (O/N) avant de supprimer %LOCALAPPDATA%\\RelaisOutlook."
                },
                new DocumentationStep
                {
                    Number = 3,
                    Title = "Méthode manuelle (si vous n'avez plus le script)",
                    Description = "1. Quittez Relais Outlook depuis l'icône près de l'horloge.\n2. Désactivez le démarrage Windows dans « Redirections & Règles » (ou supprimez le fichier Startup ci-dessous).\n3. Supprimez le dossier d'installation et le raccourci Bureau :",
                    CodeSnippet = "del /f /q \"%APPDATA%\\Microsoft\\Windows\\Start Menu\\Programs\\Startup\\RelaisOutlook-Startup.cmd\"\nreg delete \"HKCU\\Software\\Microsoft\\Windows\\CurrentVersion\\Run\" /v \"RelaisOutlook\" /f\ndel /f /q \"%USERPROFILE%\\Desktop\\Relais Outlook.cmd\"\nrmdir /s /q \"%LOCALAPPDATA%\\RelaisOutlook\""
                }
            },
            Callouts = new[]
            {
                new DocumentationCallout
                {
                    Kind = "Info",
                    Title = "Vos emails et fichiers .pst restent intacts",
                    Body = "La désinstallation ne supprime jamais vos emails Outlook, ni vos fichiers .pst sur disque, ni la catégorie Outlook RelaisOutlookTransfere."
                }
            }
        });
        categories.Add(lifecycle);

        // =====================================================================
        // 6. DÉPANNAGE & FICHIERS
        // =====================================================================
        DocumentationCategory troubleshooting = new() { Id = "troubleshooting", Icon = "6.", Title = "Dépannage & fichiers", IsExpanded = true };
        troubleshooting.Topics.Add(new DocumentationTopic
        {
            Id = "faq-troubleshooting",
            CategoryTitle = troubleshooting.Title,
            Title = "Résoudre les problèmes fréquents & fichiers locaux",
            Badge = "FAQ",
            Summary = "Solutions rapides aux situations les plus courantes : Outlook non détecté, boutons grisés, GPO, sécurité Outlook et sauvegarde de config.json.",
            TargetSection = NavigationSection.Desktop,
            TargetSectionLabel = "Ouvrir Déploiement Bureau",
            Steps = new[]
            {
                new DocumentationStep
                {
                    Number = 1,
                    Title = "L'application affiche « Outlook non connecté »",
                    Description = "Vérifiez que vous utilisez bien Microsoft Outlook Classic (Bureau) et non le « Nouvel Outlook » (Store/Web). Ouvrez Outlook Classic, vérifiez que votre profil MAPI est chargé, puis cliquez sur « Reconnecter COM natif » dans « Déploiement Bureau »."
                },
                new DocumentationStep
                {
                    Number = 2,
                    Title = "Les boutons « Démarrer l'écoute » ou « Transférer » sont grisés",
                    Description = "En production, aucun destinataire fictif n'est pré-enregistré. Rendez-vous dans « Redirections & Règles » et ajoutez (et cochez Actif sur) au moins une adresse email destinataire."
                },
                new DocumentationStep
                {
                    Number = 3,
                    Title = "Le démarrage automatique via registre HKCU\\Run est bloqué",
                    Description = "Certaines stratégies d'entreprise (GPO) bloquent l'écriture dans le registre. Dans « Redirections & Règles », sélectionnez la stratégie « Dossier Démarrage utilisateur uniquement » : elle n'accède jamais au registre."
                },
                new DocumentationStep
                {
                    Number = 4,
                    Title = "Alerte de sécurité Outlook lors d'un transfert (Object Model Guard)",
                    Description = "Si Outlook affiche une boîte demandant d'autoriser l'accès programmatique, vérifiez dans Outlook → Fichier → Options → Centre de gestion de la confidentialité → Accès programmatique que votre antivirus Windows Defender / entreprise est bien reconnu comme actif et à jour."
                },
                new DocumentationStep
                {
                    Number = 5,
                    Title = "Message « Relais Outlook est déjà en cours d'exécution »",
                    Description = "Une seule instance par session Windows est autorisée pour éviter les transferts en double. L'instance déjà active se trouve dans votre zone de notification (icône bleue près de l'horloge Windows, ou sous le chevron « ^ »)."
                },
                new DocumentationStep
                {
                    Number = 6,
                    Title = "Sauvegarder ou transférer votre configuration vers un autre PC",
                    Description = "Copiez simplement le fichier JSON de configuration vers le même chemin sur le nouveau poste :",
                    CodeSnippet = "%LOCALAPPDATA%\\RelaisOutlook\\config.json"
                }
            }
        });
        categories.Add(troubleshooting);

        return categories;
    }
}
