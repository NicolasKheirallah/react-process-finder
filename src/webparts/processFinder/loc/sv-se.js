define([], function() {
  return {
    // Property Pane
    PropertyPaneDescription: "Konfigurera inställningar för Process Finder webbdel",
    BasicGroupName: "Grundläggande inställningar",
    AdvancedGroupName: "Avancerade inställningar",
    ProcessCatalogListNameFieldLabel: "Processkatalog listnamn",
    ProcessStepsListNameFieldLabel: "Processsteg listnamn",
    FeedbackListNameFieldLabel: "Feedback listnamn",
    DefaultCategoryFieldLabel: "Standardkategori",
    MostUsedThresholdFieldLabel: "Mest använda tröskelvärde",
    ShowUsageMetricsFieldLabel: "Visa användningsstatistik",
    ShowFavoritesFieldLabel: "Aktivera favoriter",
    ShowAdminButtonsFieldLabel: "Visa administrationsknappar",
    ReviewAgeThresholdFieldLabel: "Granskningsålder tröskelvärde (dagar)",
    EnableFeedbackFieldLabel: "Aktivera feedback",
    EnableDeepLinkingFieldLabel: "Aktivera djuplänkning",
    CacheDurationFieldLabel: "Cache-varaktighet (minuter)",
    LanguageFieldLabel: "Språk",

    // UI Labels
    AppName: "Process Finder",
    SearchPlaceholder: "Sök efter en process...",
    CategoryFilterLabel: "Kategori",
    SortByLabel: "Sortera efter",
    ShowMostUsedOnlyLabel: "Endast mest använda",
    ClearFiltersLabel: "Rensa filter",
    RefreshLabel: "Uppdatera",

    // Categories
    CategoryAll: "Alla",
    CategoryHR: "HR",
    CategoryIT: "IT",
    CategoryFinance: "Ekonomi",
    CategoryLegal: "Juridik",
    CategoryOperations: "Verksamhet",

    // Sort Options
    SortMostUsed: "Mest använda",
    SortRecentlyUpdated: "Nyligen uppdaterade",
    SortAlphabetical: "A-Ö",

    // Process List
    NoProcessesFound: "Inga processer hittades",
    NoProcessesFoundMessage: "Försök justera din sökning eller filter",
    SuggestedProcesses: "Föreslagna processer",
    RecentlyViewed: "Nyligen visade",
    Favorites: "Favoriter",
    ProcessesCount: "{0} process(er)",
    UsesPerMonth: "{0} starter/månad",

    // Process Detail
    ProcessDetails: "Processdetaljer",
    Owner: "Ägare",
    BackupOwner: "Ersättare",
    LastReviewed: "Senast granskad",
    Category: "Kategori",
    Status: "Status",
    Keywords: "Nyckelord",
    Steps: "Steg",
    RelatedProcesses: "Relaterade processer",
    Actions: "Åtgärder",
    PrimaryAction: "Primär åtgärd",
    NeedsReview: "Behöver granskning",
    StaleWarning: "Denna process har inte granskats på ett tag. Innehållet kan vara föråldrat.",
    Verified: "Verifierad",
    Popular: "Populär",

    // Actions
    StartProcess: "Starta process",
    CreateTicket: "Skapa ärende",
    FillForm: "Fyll i formulär",
    ViewDetails: "Visa detaljer",
    OpenLink: "Öppna länk",
    AddToFavorites: "Lägg till i favoriter",
    RemoveFromFavorites: "Ta bort från favoriter",
    ReportOutdated: "Rapportera föråldrad",
    RequestUpdate: "Begär uppdatering",
    Close: "Stäng",

    // Feedback
    WasThisHelpful: "Var detta till hjälp?",
    Yes: "Ja",
    No: "Nej",
    FeedbackThankYou: "Tack för din feedback!",
    FeedbackCommentPlaceholder: "Valfritt: Berätta mer",
    Submit: "Skicka",
    FeedbackSubmitted: "Feedback skickad",

    // Status Messages
    Loading: "Laddar...",
    LoadingProcesses: "Laddar processer...",
    ErrorLoadingProcesses: "Fel vid laddning av processer. Försök igen.",
    ErrorSubmittingFeedback: "Fel vid skickande av feedback. Försök igen.",
    TryAgain: "Försök igen",

    // Empty States
    EmptyStateTitle: "Inga processer hittades",
    EmptyStateMessage: "Vi kunde inte hitta några processer som matchar din sökning.",
    EmptyStateSearchMessage: "Försök söka efter:",
    EmptyStateSuggestions: "Här är några populära processer:",

    // Accessibility
    AriaSearchLabel: "Sök efter processer",
    AriaClearSearch: "Rensa sökning",
    AriaProcessCard: "Process: {0}",
    AriaClosePanel: "Stäng panel",
    AriaFavoriteButton: "Växla favorit"
  }
});
