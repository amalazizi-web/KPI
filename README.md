<!DOCTYPE html>
<html lang="fr">
<head>
    <!-- Encodage des caractères (permet d'afficher correctement les accents français) -->
    <meta charset="UTF-8">
    <!-- Adaptation automatique de l'affichage sur ordinateur, tablette et téléphone -->
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <!-- Titre affiché dans l'onglet du navigateur -->
    <title>SAFIA KSIBA — Dashboard Maintenance & KPIs Industriels</title>

    <!-- Importation de la police moderne "Inter" depuis Google Fonts -->
    <link rel="preconnect" href="https://fonts.googleapis.com">
    <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
    <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap" rel="stylesheet">

    <!-- Importation de Bootstrap 5 (mise en page, grille, boutons, modales) et des icônes -->
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/css/bootstrap.min.css" rel="stylesheet">
    <link href="https://cdn.jsdelivr.net/npm/bootstrap-icons@1.11.3/font/bootstrap-icons.min.css" rel="stylesheet">

    <!-- Importation des bibliothèques JavaScript externes :
         1. Chart.js : pour dessiner les graphiques (barres, courbes, camemberts, Pareto)
         2. ChartDataLabels : pour afficher les chiffres directement au-dessus des barres
         3. XLSX (SheetJS) : pour lire et générer de vrais fichiers Excel (.xlsx) -->
    <script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.3/dist/chart.umd.min.js"></script>
    <script src="https://cdn.jsdelivr.net/npm/chartjs-plugin-datalabels@2.2.0/dist/chartjs-plugin-datalabels.min.js"></script>
    <script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>

    <style>
        /* =====================================================================
           1. VARIABLES DE COULEURS (CHARTE GRAPHIQUE SAFIA KSIBA)
           Définir les couleurs ici permet de les réutiliser partout facilement.
           ===================================================================== */
        :root {
            --navy-deep: #061E3A;        /* Bleu marine très foncé (menu gauche et titres) */
            --petrol-blue: #0A2E5A;      /* Bleu pétrole (en-têtes de tableaux et cartes) */
            --royal-mid: #12529C;        /* Bleu royal intermédiaire */
            --industrial-blue: #1366D6;  /* Bleu principal des boutons actifs */
            --industrial-hover: #0F53B2; /* Bleu plus foncé au survol de la souris */
            --electric-blue: #1677FF;    /* Bleu vif pour les pannes machines et MTTR */
            --vivid-purple: #6941C6;     /* Violet pour la disponibilité et micro-arrêts */
            --emerald-green: #16A34A;    /* Vert pour le MTBF et l'import Excel */
            --teal-planned: #10B981;     /* Vert émeraude pour les arrêts planifiés */
            --amber-orange: #F59E0B;     /* Orange pour les arrêts hors tirage et alertes */
            --light-blue: #DCE8F8;       /* Bleu très clair pour les fonds doux */
            --bg-slate: #EEF3F9;         /* Couleur de fond générale de la page */
            --card-border: #DCE5F0;      /* Couleur des bordures fines */
            --white: #FFFFFF;            /* Blanc pur */
            --slate-gray: #5B6B82;       /* Gris bleuté pour les sous-titres */
            --sidebar-width: 280px;      /* Largeur fixe du menu de gauche */
        }

        /* Règle globale pour éviter que les bordures ne déforment la largeur des blocs */
        * {
            box-sizing: border-box;
        }

        /* Style général du corps de la page */
        body {
            font-family: 'Inter', sans-serif;
            background-color: var(--bg-slate);
            color: var(--navy-deep);
            margin: 0;
            overflow-x: hidden;
        }

        /* =====================================================================
           2. MENU LATÉRAL FIXE À GAUCHE (SIDEBAR)
           ===================================================================== */
        .sidebar {
            position: fixed;
            top: 0;
            left: 0;
            bottom: 0;
            width: var(--sidebar-width);
            background: linear-gradient(180deg, #061E3A 0%, #041529 100%);
            color: var(--white);
            display: flex;
            flex-direction: column;
            z-index: 1040;
            transition: transform 0.3s ease;
            box-shadow: 4px 0 24px rgba(6, 30, 58, 0.22);
        }

        .sidebar-header {
            padding: 1.5rem 1.35rem;
            border-bottom: 1px solid rgba(255, 255, 255, 0.08);
            display: flex;
            align-items: center;
            gap: 0.85rem;
        }

        /* Logo carré "SK" en haut à gauche */
        .brand-badge {
            width: 44px;
            height: 44px;
            border-radius: 12px;
            background: linear-gradient(135deg, var(--electric-blue), var(--industrial-blue));
            display: flex;
            align-items: center;
            justify-content: center;
            font-weight: 800;
            font-size: 1.2rem;
            color: var(--white);
            flex-shrink: 0;
            box-shadow: 0 4px 14px rgba(22, 119, 255, 0.45);
        }

        .sidebar-nav {
            padding: 1.25rem 0.9rem;
            flex-grow: 1;
            overflow-y: auto;
        }

        .nav-section-label {
            font-size: 0.7rem;
            text-transform: uppercase;
            letter-spacing: 0.08em;
            color: #8BA3C7;
            padding: 0 0.75rem 0.5rem;
            font-weight: 700;
        }

        /* Boutons de navigation du menu gauche */
        .sidebar-link {
            display: flex;
            align-items: center;
            gap: 0.8rem;
            padding: 0.85rem 1rem;
            margin-bottom: 0.4rem;
            border-radius: 12px;
            color: #DCE8F8;
            text-decoration: none;
            font-weight: 500;
            font-size: 0.93rem;
            transition: all 0.2s ease;
            cursor: pointer;
            border: none;
            background: transparent;
            width: 100%;
            text-align: left;
        }

        .sidebar-link:hover {
            background-color: rgba(255, 255, 255, 0.09);
            color: var(--white);
        }

        /* Onglet actuellement sélectionné */
        .sidebar-link.active {
            background: linear-gradient(90deg, var(--industrial-blue) 0%, #1E78EA 100%);
            color: var(--white);
            font-weight: 600;
            box-shadow: 0 4px 14px rgba(19, 102, 214, 0.45);
        }

        .sidebar-link i {
            font-size: 1.15rem;
        }

        /* Bas du menu gauche (Boutons Saisie KPI & Import Excel) */
        .sidebar-footer {
            padding: 1.1rem;
            background-color: rgba(0, 0, 0, 0.24);
            border-top: 1px solid rgba(255, 255, 255, 0.08);
            display: flex;
            flex-direction: column;
            gap: 0.65rem;
        }

        .btn-kpi-action {
            background-color: var(--industrial-blue);
            color: var(--white);
            border: none;
            border-radius: 12px;
            padding: 0.75rem 1rem;
            font-weight: 600;
            font-size: 0.88rem;
            display: flex;
            align-items: center;
            justify-content: center;
            gap: 0.55rem;
            transition: all 0.2s ease;
            box-shadow: 0 4px 12px rgba(19, 102, 214, 0.38);
        }

        .btn-kpi-action:hover {
            background-color: var(--industrial-hover);
            color: var(--white);
            transform: translateY(-1px);
        }

        .btn-excel-action {
            background-color: var(--emerald-green);
            color: var(--white);
            border: none;
            border-radius: 12px;
            padding: 0.75rem 1rem;
            font-weight: 600;
            font-size: 0.88rem;
            display: flex;
            align-items: center;
            justify-content: center;
            gap: 0.55rem;
            transition: all 0.2s ease;
            box-shadow: 0 4px 12px rgba(22, 163, 74, 0.3);
        }

        .btn-excel-action:hover {
            background-color: #138A3E;
            color: var(--white);
            transform: translateY(-1px);
        }

        .btn-template-link {
            color: #B6CAE8;
            font-size: 0.78rem;
            text-align: center;
            text-decoration: none;
            cursor: pointer;
            transition: color 0.2s;
        }

        .btn-template-link:hover {
            color: var(--white);
            text-decoration: underline;
        }

        /* =====================================================================
           3. ZONE PRINCIPALE À DROITE & BANNIÈRE D'EN-TÊTE (HERO)
           ===================================================================== */
        .main-wrapper {
            margin-left: var(--sidebar-width); /* Laisse la place au menu gauche */
            min-height: 100vh;
            padding: 1.5rem 1.75rem 3rem;
            transition: margin-left 0.3s ease;
        }

        .hero-banner {
            background: linear-gradient(125deg, #072242 0%, #0E417B 65%, #1558A8 100%);
            color: var(--white);
            border-radius: 16px;
            padding: 1.65rem 2rem;
            margin-bottom: 1.25rem;
            box-shadow: 0 8px 24px rgba(7, 34, 66, 0.18);
            position: relative;
            overflow: hidden;
        }

        /* Effet lumineux décoratif dans le coin droit de la bannière */
        .hero-banner::after {
            content: "";
            position: absolute;
            right: -35px;
            top: -35px;
            width: 230px;
            height: 230px;
            border-radius: 50%;
            background: radial-gradient(circle, rgba(30, 136, 229, 0.28) 0%, rgba(255, 255, 255, 0) 70%);
            pointer-events: none;
        }

        .hero-title {
            font-size: 1.6rem;
            font-weight: 800;
            letter-spacing: -0.02em;
            margin-bottom: 0.3rem;
        }

        .hero-subtitle {
            color: #D2E4FA;
            font-size: 0.92rem;
            margin-bottom: 0;
        }

        .hero-status-pill {
            background-color: rgba(255, 255, 255, 0.14);
            border: 1px solid rgba(255, 255, 255, 0.24);
            border-radius: 999px;
            padding: 0.45rem 1rem;
            font-size: 0.82rem;
            color: var(--white);
            display: inline-flex;
            align-items: center;
            gap: 0.5rem;
            backdrop-filter: blur(4px);
        }

        /* =====================================================================
           4. BARRE DE FILTRES (LIGNE, MOIS, CALENDRIER, UNITÉ DE TEMPS)
           ===================================================================== */
        .filter-bar {
            background-color: var(--white);
            border-radius: 16px;
            padding: 1rem 1.35rem;
            margin-bottom: 1.5rem;
            box-shadow: 0 4px 16px rgba(6, 30, 58, 0.05);
            border: 1px solid var(--card-border);
        }

        .filter-label {
            font-size: 0.74rem;
            font-weight: 700;
            text-transform: uppercase;
            letter-spacing: 0.04em;
            color: var(--slate-gray);
            margin-bottom: 0.3rem;
            display: block;
        }

        .form-select, .form-control {
            border-radius: 10px;
            border: 1px solid #CBD7E6;
            font-size: 0.88rem;
            color: var(--navy-deep);
            font-weight: 500;
            background-color: #FAFBFD;
        }

        .form-select:focus, .form-control:focus {
            border-color: var(--industrial-blue);
            background-color: var(--white);
            box-shadow: 0 0 0 3px rgba(19, 102, 214, 0.16);
        }

        .btn-outline-primary {
            color: var(--industrial-blue);
            border-color: var(--industrial-blue);
        }

        .btn-check:checked + .btn-outline-primary, .btn-outline-primary:hover {
            background-color: var(--industrial-blue);
            border-color: var(--industrial-blue);
            color: var(--white);
        }

        /* =====================================================================
           5. CARTES KPI & CONTENEURS DE GRAPHIQUES
           ===================================================================== */
        .dashboard-card {
            background-color: var(--white);
            border-radius: 16px;
            padding: 1.35rem;
            box-shadow: 0 4px 18px rgba(6, 30, 58, 0.05);
            border: 1px solid var(--card-border);
            height: 100%;
        }

        /* Bandeau bleu royal en haut des cartes de graphiques */
        .card-royal-banner {
            background: linear-gradient(90deg, #0A2E5A 0%, #12529C 100%);
            color: var(--white);
            margin: -1.35rem -1.35rem 1.15rem -1.35rem;
            padding: 0.9rem 1.35rem;
            border-radius: 15px 15px 0 0;
            display: flex;
            justify-content: space-between;
            align-items: center;
            flex-wrap: wrap;
            gap: 0.5rem;
        }

        .card-royal-banner .section-heading {
            color: var(--white);
            margin-bottom: 0;
            font-size: 0.98rem;
        }

        .card-royal-banner .section-sub {
            color: #CFE2FA;
            margin-bottom: 0;
            font-size: 0.78rem;
        }

        /* Cartes individuelles des 5 indicateurs KPI */
        .kpi-card {
            background: linear-gradient(180deg, #FFFFFF 0%, #F9FBFF 100%);
            border-radius: 16px;
            padding: 1.25rem 1.35rem;
            box-shadow: 0 4px 16px rgba(6, 30, 58, 0.05);
            border: 1px solid var(--card-border);
            border-top: 4px solid var(--electric-blue);
            height: 100%;
            transition: transform 0.2s ease, box-shadow 0.2s ease;
        }

        .kpi-card:hover {
            transform: translateY(-2px);
            box-shadow: 0 8px 24px rgba(6, 30, 58, 0.09);
        }

        .kpi-card.kpi-positive { border-top-color: var(--emerald-green); }
        .kpi-card.kpi-purple { border-top-color: var(--vivid-purple); }
        .kpi-card.kpi-warning { border-top-color: var(--amber-orange); }
        .kpi-card.kpi-slate { border-top-color: var(--electric-blue); }

        /* Classe appliquée automatiquement si la maintenance corrective dépasse 25% */
        .kpi-card.kpi-alert-red {
            background: linear-gradient(180deg, #FFF5F5 0%, #FFE4E6 100%) !important;
            border-color: #FCA5A5 !important;
            border-top: 4px solid #DC2626 !important;
        }

        .kpi-title {
            font-size: 0.78rem;
            font-weight: 700;
            text-transform: uppercase;
            letter-spacing: 0.04em;
            color: var(--slate-gray);
        }

        .kpi-value {
            font-size: 1.85rem;
            font-weight: 800;
            color: var(--navy-deep);
            line-height: 1.15;
            margin: 0.45rem 0;
        }

        .kpi-formula {
            font-size: 0.75rem;
            color: var(--slate-gray);
            background-color: var(--bg-slate);
            padding: 0.25rem 0.55rem;
            border-radius: 8px;
            display: inline-block;
            margin-bottom: 0.55rem;
        }

        .kpi-sub-split {
            display: flex;
            justify-content: space-between;
            font-size: 0.8rem;
            padding-top: 0.55rem;
            border-top: 1px dashed #DCE5F0;
            color: var(--navy-deep);
        }

        .section-heading {
            font-size: 1.05rem;
            font-weight: 700;
            color: var(--navy-deep);
            margin-bottom: 0.2rem;
        }

        .section-sub {
            font-size: 0.82rem;
            color: var(--slate-gray);
            margin-bottom: 1rem;
        }

        /* Badges colorés selon le type d'arrêt et la ligne */
        .badge-interne { background-color: rgba(22, 119, 255, 0.14); color: var(--electric-blue); font-weight: 600; }
        .badge-externe { background-color: rgba(245, 158, 11, 0.16); color: #B45309; font-weight: 600; }
        .badge-micro   { background-color: rgba(105, 65, 198, 0.14); color: var(--vivid-purple); font-weight: 600; }
        .badge-panne   { background-color: rgba(220, 38, 38, 0.14); color: #B91C1C; font-weight: 600; }
        .badge-planifie{ background-color: rgba(16, 185, 129, 0.15); color: #047857; font-weight: 600; }
        .badge-sidel   { background-color: #DCE8F8; color: #0B3566; font-weight: 700; }
        .badge-khs     { background-color: #DCFCE7; color: #15803D; font-weight: 700; }

        /* =====================================================================
           6. TABLEAUX DE DONNÉES
           ===================================================================== */
        .table-custom {
            margin-bottom: 0;
            font-size: 0.86rem;
        }

        .table-custom thead th {
            background: linear-gradient(90deg, #0A2E5A 0%, #12529C 100%);
            color: var(--white);
            font-weight: 600;
            border: none;
            padding: 0.85rem 0.9rem;
            white-space: nowrap;
        }

        .table-custom thead th:first-child { border-top-left-radius: 12px; }
        .table-custom thead th:last-child  { border-top-right-radius: 12px; }

        .table-custom tbody td {
            padding: 0.8rem 0.9rem;
            vertical-align: middle;
            border-bottom: 1px solid #E6EEF8;
            color: var(--navy-deep);
        }

        .table-custom tbody tr:hover {
            background-color: rgba(220, 232, 248, 0.45);
        }

        /* Hauteurs des conteneurs de graphiques */
        .chart-container    { position: relative; height: 330px; width: 100%; }
        .chart-container-lg { position: relative; height: 380px; width: 100%; }

        /* =====================================================================
           7. FENÊTRE MODALE DE SAISIE DES KPIS
           ===================================================================== */
        .modal-content {
            border-radius: 16px;
            border: none;
            overflow: hidden;
        }

        .modal-header-navy {
            background: linear-gradient(90deg, #061E3A 0%, #0E417B 100%);
            color: var(--white);
            padding: 1.2rem 1.5rem;
        }

        .line-box-sidel {
            background-color: var(--bg-slate);
            border: 1px solid var(--light-blue);
            border-top: 4px solid var(--electric-blue);
            border-radius: 14px;
            padding: 1.15rem;
        }

        .line-box-khs {
            background-color: var(--bg-slate);
            border: 1px solid #BBF7D0;
            border-top: 4px solid var(--emerald-green);
            border-radius: 14px;
            padding: 1.15rem;
        }

        .calc-preview-grid {
            display: grid;
            grid-template-columns: repeat(2, 1fr);
            gap: 0.5rem;
            margin-top: 0.85rem;
            background-color: var(--white);
            padding: 0.75rem;
            border-radius: 10px;
            border: 1px solid var(--card-border);
        }

        .calc-preview-item span {
            display: block;
            font-size: 0.72rem;
            color: var(--slate-gray);
        }

        .calc-preview-item strong {
            font-size: 0.95rem;
            color: var(--navy-deep);
        }

        /* Adaptation pour écrans mobiles (< 992px) */
        .mobile-topbar {
            display: none;
            background-color: var(--navy-deep);
            color: var(--white);
            padding: 0.85rem 1rem;
            align-items: center;
            justify-content: space-between;
            position: sticky;
            top: 0;
            z-index: 1030;
        }

        .sidebar-overlay {
            display: none;
            position: fixed;
            inset: 0;
            background: rgba(6, 30, 58, 0.55);
            z-index: 1035;
        }

        @media (max-width: 991.98px) {
            .sidebar { transform: translateX(-100%); }
            .sidebar.open { transform: translateX(0); }
            .sidebar-overlay.show { display: block; }
            .main-wrapper { margin-left: 0; padding: 1rem; }
            .mobile-topbar { display: flex; }
        }
    </style>
</head>
<body>

    <!-- Barre supérieure affichée uniquement sur téléphone/tablette -->
    <div class="mobile-topbar">
        <div class="d-flex align-items-center gap-2">
            <div class="brand-badge" style="width: 36px; height: 36px; font-size: 1rem;">SK</div>
            <div>
                <div class="fw-bold" style="font-size: 0.95rem;">SAFIA KSIBA</div>
                <div style="font-size: 0.72rem; color: #BCCCDC;">Maintenance Industrielle</div>
            </div>
        </div>
        <button class="btn btn-outline-light btn-sm rounded-3" id="mobileMenuBtn">
            <i class="bi bi-list fs-4"></i>
        </button>
    </div>

    <!-- Fond sombre derrière le menu mobile -->
    <div class="sidebar-overlay" id="sidebarOverlay"></div>

    <!-- =====================================================================
         MENU LATÉRAL GAUCHE (NAVIGATION ENTRE LES 4 ONGLETS)
         ===================================================================== -->
    <aside class="sidebar" id="sidebar">
        <div class="sidebar-header">
            <div class="brand-badge">SK</div>
            <div>
                <div class="fw-bold fs-6 tracking-tight">SAFIA KSIBA</div>
                <div style="font-size: 0.76rem; color: #9FB3C8;">Maintenance & Fiabilité</div>
            </div>
        </div>

        <nav class="sidebar-nav">
            <div class="nav-section-label">Navigation & Analyses</div>

            <!-- Chaque bouton possède un attribut data-view qui indique quelle page afficher -->
            <button class="sidebar-link active" data-view="synthese">
                <i class="bi bi-grid-1x2-fill"></i>
                <span>Synthèse & KPI</span>
            </button>

            <button class="sidebar-link" data-view="internes">
                <i class="bi bi-bar-chart-line-fill"></i>
                <span>Arrêts Internes (Pareto)</span>
            </button>

            <button class="sidebar-link" data-view="hors-tirage">
                <i class="bi bi-graph-up-arrow"></i>
                <span>Arrêts Hors Tirage</span>
            </button>

            <button class="sidebar-link" data-view="planifies">
                <i class="bi bi-calendar2-check-fill"></i>
                <span>Arrêts Planifiés</span>
            </button>

            <!-- Encadré affichant le statut de la source de données active -->
            <div class="mt-4 px-3 py-3 rounded-4" style="background: rgba(255,255,255,0.06); border: 1px solid rgba(255,255,255,0.1);">
                <div class="d-flex align-items-center gap-2 mb-1">
                    <i class="bi bi-database-check" style="color: var(--emerald-green);"></i>
                    <span class="fw-semibold" style="font-size: 0.8rem;">Source Active</span>
                </div>
                <div id="sidebarDataSourceInfo" style="font-size: 0.75rem; color: #B6CAE8;">
                    Aucune donnée chargée (0 enregistrement)
                </div>
            </div>
        </nav>

        <!-- Boutons d'action en bas du menu gauche -->
        <div class="sidebar-footer">
            <!-- Ouvre la fenêtre modale de calcul et saisie des KPIs -->
            <button type="button" class="btn-kpi-action" data-bs-toggle="modal" data-bs-target="#kpiModal" id="openKpiModalBtn">
                <i class="bi bi-calculator-fill"></i>
                <span>Calculer les KPIs et saisir</span>
            </button>

            <!-- Champ fichier caché déclenché par le bouton vert ci-dessous -->
            <input type="file" id="excelFileInput" accept=".xlsx,.xls,.csv" class="d-none">
            <button type="button" class="btn-excel-action" id="triggerExcelBtn">
                <i class="bi bi-file-earmark-excel-fill"></i>
                <span>Injecter fichier Excel</span>
            </button>

            <!-- Liens pour télécharger un exemple Excel ou réinitialiser la sauvegarde -->
            <div class="d-flex justify-content-between px-1 pt-1">
                <a class="btn-template-link" id="downloadTemplateBtn">
                    <i class="bi bi-download me-1"></i>Modèle Excel
                </a>
                <a class="btn-template-link" id="clearAllDataBtn" style="color: #FCA5A5;">
                    <i class="bi bi-trash3 me-1"></i>Vider données
                </a>
            </div>
        </div>
    </aside>

    <!-- =====================================================================
         ZONE PRINCIPALE DE CONTENU
         ===================================================================== -->
    <main class="main-wrapper">

        <!-- Bannière d'en-tête bleu marine -->
        <section class="hero-banner">
            <div class="row align-items-center g-3">
                <div class="col-lg-8">
                    <div class="d-inline-flex align-items-center gap-2 px-3 py-1 rounded-pill mb-2" style="background: rgba(255,255,255,0.12); font-size: 0.76rem; font-weight: 600;">
                        <i class="bi bi-building-gear"></i>
                        <span>USINE D'EMBOUTEILLAGE SAFIA — SITE KSIBA</span>
                    </div>
                    <h1 class="hero-title">Suivi des KPIs maintenance pour le site Ksiba</h1>
                    <p class="hero-subtitle">Pilotage de la disponibilité opérationnelle, analyse Pareto des pannes machines et suivi des arrêts planifiés.</p>
                </div>
                <div class="col-lg-4 text-lg-end">
                    <div class="hero-status-pill mb-2">
                        <span class="rounded-circle d-inline-block" style="width: 9px; height: 9px; background-color: var(--emerald-green);"></span>
                        <span id="activePeriodBadge">Période : Décembre 2026</span>
                    </div>
                    <div style="font-size: 0.78rem; color: #D2E4FA;">
                        <span id="recordCountBadge">0 enregistrements analysés</span>
                    </div>
                </div>
            </div>
        </section>

        <!-- Barre de filtres commune à toutes les vues -->
        <section class="filter-bar">
            <div class="row g-3 align-items-end">
                <!-- Filtre 1 : Choix de la ligne de production -->
                <div class="col-md-6 col-lg-3">
                    <label for="filterLine" class="filter-label"><i class="bi bi-diagram-3 me-1"></i>Ligne de production</label>
                    <select id="filterLine" class="form-select">
                        <option value="ALL">Toutes les lignes</option>
                        <option value="Sidel">Ligne Sidel</option>
                        <option value="KHS">Ligne KHS</option>
                    </select>
                </div>

                <!-- Filtre 2 : Choix du mois -->
                <div class="col-md-6 col-lg-2">
                    <label for="filterMonth" class="filter-label"><i class="bi bi-calendar-month me-1"></i>Mois</label>
                    <select id="filterMonth" class="form-select">
                        <option value="ALL">Tous les mois</option>
                        <option value="2026-01">Janvier 2026</option>
                        <option value="2026-02">Février 2026</option>
                        <option value="2026-03">Mars 2026</option>
                        <option value="2026-04">Avril 2026</option>
                        <option value="2026-05">Mai 2026</option>
                        <option value="2026-06">Juin 2026</option>
                        <option value="2026-07">Juillet 2026</option>
                        <option value="2026-08">Août 2026</option>
                        <option value="2026-09">Septembre 2026</option>
                        <option value="2026-10">Octobre 2026</option>
                        <option value="2026-11">Novembre 2026</option>
                        <option value="2026-12" selected>Décembre 2026</option>
                    </select>
                </div>

                <!-- Filtre 3 : Date de début -->
                <div class="col-md-4 col-lg-2">
                    <label for="filterDateFrom" class="filter-label"><i class="bi bi-calendar-range me-1"></i>Calendrier : Du</label>
                    <input type="date" id="filterDateFrom" class="form-control">
                </div>

                <!-- Filtre 4 : Date de fin -->
                <div class="col-md-4 col-lg-2">
                    <label for="filterDateTo" class="filter-label">Au</label>
                    <input type="date" id="filterDateTo" class="form-control">
                </div>

                <!-- Filtre 5 : Bascule Minutes / Heures + bouton reset -->
                <div class="col-md-4 col-lg-3">
                    <label class="filter-label"><i class="bi bi-clock me-1"></i>Unité de temps & Actions</label>
                    <div class="d-flex gap-2">
                        <div class="btn-group w-100" role="group" aria-label="Unité de temps">
                            <input type="radio" class="btn-check" name="timeUnit" id="unitMin" value="min" checked>
                            <label class="btn btn-outline-primary btn-sm fw-semibold" for="unitMin" style="border-radius: 10px 0 0 10px;">Minutes (min)</label>

                            <input type="radio" class="btn-check" name="timeUnit" id="unitHour" value="hour">
                            <label class="btn btn-outline-primary btn-sm fw-semibold" for="unitHour" style="border-radius: 0 10px 10px 0;">Heures (h)</label>
                        </div>
                        <button type="button" id="resetFiltersBtn" class="btn btn-light border btn-sm px-2" title="Réinitialiser les dates" style="border-radius: 10px;">
                            <i class="bi bi-arrow-clockwise"></i>
                        </button>
                    </div>
                </div>
            </div>
        </section>

        <!-- =================================================================
             VUE 1 : SYNTHÈSE & KPI
             ================================================================= -->
        <div id="view-synthese" class="dashboard-view">
            <!-- Rangée des 5 cartes KPI -->
            <div class="row g-3 mb-4" id="kpiCardsRow">
                <!-- KPI 1 : MTTR -->
                <div class="col-sm-6 col-xl">
                    <div class="kpi-card" id="cardMttr">
                        <div class="d-flex justify-content-between align-items-start">
                            <span class="kpi-title">MTTR</span>
                            <span class="badge rounded-pill" style="background: rgba(22,119,255,0.14); color: var(--electric-blue);">Réparation</span>
                        </div>
                        <div class="kpi-value" id="kpiMttrVal">0</div>
                        <div class="kpi-formula">T. réparation / Nb pannes</div>
                        <div class="kpi-sub-split">
                            <span><strong>L1 :</strong> <span id="kpiMttrL1">0</span></span>
                            <span><strong>L2 :</strong> <span id="kpiMttrL2">0</span></span>
                        </div>
                    </div>
                </div>

                <!-- KPI 2 : MTBF -->
                <div class="col-sm-6 col-xl">
                    <div class="kpi-card kpi-positive" id="cardMtbf">
                        <div class="d-flex justify-content-between align-items-start">
                            <span class="kpi-title">MTBF</span>
                            <span class="badge rounded-pill" style="background: rgba(22,163,74,0.14); color: var(--emerald-green);">Fiabilité</span>
                        </div>
                        <div class="kpi-value" id="kpiMtbfVal">0</div>
                        <div class="kpi-formula">T. fonct. / Nb pannes</div>
                        <div class="kpi-sub-split">
                            <span><strong>L1 :</strong> <span id="kpiMtbfL1">0</span></span>
                            <span><strong>L2 :</strong> <span id="kpiMtbfL2">0</span></span>
                        </div>
                    </div>
                </div>

                <!-- KPI 3 : Taux de panne -->
                <div class="col-sm-6 col-xl">
                    <div class="kpi-card kpi-slate" id="cardFailureRate">
                        <div class="d-flex justify-content-between align-items-start">
                            <span class="kpi-title">Taux de panne</span>
                            <span class="badge rounded-pill" style="background: rgba(22,119,255,0.14); color: var(--electric-blue);">Fréquence</span>
                        </div>
                        <div class="kpi-value" id="kpiFailureRateVal">0</div>
                        <div class="kpi-formula">Nb pannes / T. fonct.</div>
                        <div class="kpi-sub-split">
                            <span><strong>L1 :</strong> <span id="kpiFailureRateL1">0</span></span>
                            <span><strong>L2 :</strong> <span id="kpiFailureRateL2">0</span></span>
                        </div>
                    </div>
                </div>

                <!-- KPI 4 : Disponibilité machine -->
                <div class="col-sm-6 col-xl">
                    <div class="kpi-card kpi-purple" id="cardAvailability">
                        <div class="d-flex justify-content-between align-items-start">
                            <span class="kpi-title">Disponibilité</span>
                            <span class="badge rounded-pill" id="availNormBadge" style="background: rgba(105,65,198,0.14); color: var(--vivid-purple);">Norme &gt; 80%</span>
                        </div>
                        <div class="kpi-value" id="kpiAvailVal" style="color: var(--vivid-purple);">0%</div>
                        <div class="kpi-formula" id="availNormNote">MTBF / (MTTR + MTBF) · Norme &gt; 80%</div>
                        <div class="kpi-sub-split">
                            <span><strong>L1 :</strong> <span id="kpiAvailL1">0%</span></span>
                            <span><strong>L2 :</strong> <span id="kpiAvailL2">0%</span></span>
                        </div>
                    </div>
                </div>

                <!-- KPI 5 : Taux de maintenance corrective -->
                <div class="col-sm-12 col-xl">
                    <div class="kpi-card kpi-warning" id="cardCorrective">
                        <div class="d-flex justify-content-between align-items-start">
                            <span class="kpi-title">Maint. Corrective</span>
                            <span class="badge rounded-pill" id="corrNormBadge" style="background: rgba(245,158,11,0.16); color: #B45309;">Norme &lt; 25%</span>
                        </div>
                        <div class="kpi-value" id="kpiCorrVal">0%</div>
                        <div class="kpi-formula" id="corrNormNote">T. corr. / (T. corr. + T. prév.) · Norme &lt; 25%</div>
                        <div class="kpi-sub-split">
                            <span><strong>L1 :</strong> <span id="kpiCorrL1">0%</span></span>
                            <span><strong>L2 :</strong> <span id="kpiCorrL2">0%</span></span>
                        </div>
                    </div>
                </div>
            </div>

            <!-- Graphiques de synthèse -->
            <div class="row g-3 mb-4">
                <div class="col-lg-7">
                    <div class="dashboard-card">
                        <div class="card-royal-banner">
                            <div>
                                <h2 class="section-heading">Vision Globale des Arrêts par Typologie</h2>
                                <p class="section-sub">Pannes machines, autres arrêts internes, micro-arrêts, hors tirage et arrêts planifiés</p>
                            </div>
                            <span class="badge rounded-pill px-3 py-2" style="background: rgba(255,255,255,0.18); color: var(--white);" id="syntheseUnitBadge">Unité : Minutes</span>
                        </div>
                        <div class="chart-container">
                            <canvas id="syntheseBarChart"></canvas>
                        </div>
                    </div>
                </div>

                <div class="col-lg-5">
                    <div class="dashboard-card">
                        <div class="card-royal-banner">
                            <div>
                                <h2 class="section-heading">Répartition Globale du Temps d'Arrêt</h2>
                                <p class="section-sub">Part relative de chaque catégorie d'arrêt</p>
                            </div>
                        </div>
                        <div class="chart-container">
                            <canvas id="syntheseDoughnutChart"></canvas>
                        </div>
                    </div>
                </div>
            </div>

            <!-- Tableau récapitulatif par typologie -->
            <div class="dashboard-card">
                <div class="d-flex justify-content-between align-items-center mb-3 flex-wrap gap-2">
                    <div>
                        <h2 class="section-heading">Tableau Synthétique par Typologie d'Arrêt (dont Arrêts Planifiés)</h2>
                        <p class="section-sub mb-0">Consolidation des durées et occurrences pour la période sélectionnée</p>
                    </div>
                </div>
                <div class="table-responsive">
                    <table class="table table-custom">
                        <thead>
                            <tr>
                                <th>Typologie d'arrêt</th>
                                <th class="text-center">Nb Arrêts</th>
                                <th class="text-end">Durée Totale (<span class="unit-label">min</span>)</th>
                                <th class="text-end">Part (%)</th>
                            </tr>
                        </thead>
                        <tbody id="syntheseSummaryTableBody"></tbody>
                    </table>
                </div>
            </div>
        </div>

        <!-- =================================================================
             VUE 2 : ARRÊTS INTERNES (PARETO PANNES MACHINES UNIQUEMENT)
             ================================================================= -->
        <div id="view-internes" class="dashboard-view d-none">
            <div class="dashboard-card mb-4" style="border-left: 5px solid var(--industrial-blue);">
                <div class="row align-items-center g-3">
                    <div class="col-lg-5">
                        <div class="d-flex align-items-center gap-2 mb-1">
                            <span class="badge px-3 py-2 rounded-pill" style="background: var(--industrial-blue); color: white;" id="paretoScopeBadge">PANNES MACHINES</span>
                            <span class="text-muted small fw-semibold">Arrêts Internes</span>
                        </div>
                        <h2 class="section-heading mb-1" id="paretoLineTitle">Diagramme de Pareto des Pannes Machines</h2>
                        <p class="section-sub mb-0">Regroupe les mêmes machines (majuscules/minuscules unifiées) et exclut les micro-arrêts.</p>
                    </div>
                    <div class="col-lg-7">
                        <div class="row g-2 text-center">
                            <div class="col-6 col-md-4">
                                <div class="p-2 rounded-3" style="background: var(--bg-slate);">
                                    <div class="small text-muted fw-semibold">Machines en Panne</div>
                                    <div class="fw-bold fs-6" id="paretoMachineCount">0</div>
                                </div>
                            </div>
                            <div class="col-6 col-md-4">
                                <div class="p-2 rounded-3" style="background: var(--bg-slate);">
                                    <div class="small text-muted fw-semibold">Nb Pannes Machines</div>
                                    <div class="fw-bold fs-6" id="paretoEventCount">0</div>
                                </div>
                            </div>
                            <div class="col-12 col-md-4">
                                <div class="p-2 rounded-3" style="background: var(--light-blue);">
                                    <div class="small fw-semibold" style="color: var(--navy-deep);">Total Temps de Panne</div>
                                    <div class="fw-bold fs-6" style="color: var(--electric-blue);" id="paretoTotalDuration">0 min</div>
                                </div>
                            </div>
                        </div>
                    </div>
                </div>
            </div>

            <!-- Graphique Pareto -->
            <div class="dashboard-card mb-4">
                <div class="card-royal-banner">
                    <div>
                        <h2 class="section-heading">Pareto des Pannes Machines (Arrêts Internes)</h2>
                        <p class="section-sub">
                            <i class="bi bi-info-circle-fill me-1"></i>
                            Passez la souris sur chaque barre machine pour afficher le détail des pannes (hors micro-arrêts).
                        </p>
                    </div>
                </div>
                <div class="chart-container-lg">
                    <canvas id="paretoChart"></canvas>
                </div>
            </div>

            <!-- Tableau détaillé des pannes machines -->
            <div class="dashboard-card">
                <div class="d-flex justify-content-between align-items-center flex-wrap gap-2 mb-3">
                    <div>
                        <h2 class="section-heading">Détail des Pannes Machines (Arrêts Internes)</h2>
                        <p class="section-sub mb-0">Liste filtrée uniquement sur les pannes machines (micro-arrêts et autres arrêts exclus)</p>
                    </div>
                    <div style="min-width: 240px;">
                        <input type="text" id="searchInternesInput" class="form-control form-control-sm" placeholder="Filtrer par machine, ligne ou cause...">
                    </div>
                </div>
                <div class="table-responsive">
                    <table class="table table-custom">
                        <thead>
                            <tr>
                                <th>DATE</th>
                                <th>LIGNE</th>
                                <th>MACHINE</th>
                                <th>TYPE_ARRET</th>
                                <th>CAUSE_ARRET</th>
                                <th class="text-end">DUREE_MIN (<span class="unit-label">min</span>)</th>
                            </tr>
                        </thead>
                        <tbody id="internesTableBody"></tbody>
                    </table>
                </div>
            </div>
        </div>

        <!-- =================================================================
             VUE 3 : ARRÊTS HORS TIRAGE
             ================================================================= -->
        <div id="view-hors-tirage" class="dashboard-view d-none">
            <div class="row g-3 mb-4">
                <div class="col-md-4">
                    <div class="kpi-card kpi-warning">
                        <span class="kpi-title">Cumul Arrêts Hors Tirage</span>
                        <div class="kpi-value" id="htTotalDuration">0 min</div>
                        <div class="small text-muted">Durée totale des arrêts hors tirage</div>
                    </div>
                </div>
                <div class="col-md-4">
                    <div class="kpi-card">
                        <span class="kpi-title">Nombre d'Événements</span>
                        <div class="kpi-value" id="htEventCount">0</div>
                        <div class="small text-muted">Occurrences sur la période</div>
                    </div>
                </div>
                <div class="col-md-4">
                    <div class="kpi-card kpi-slate">
                        <span class="kpi-title">Cause Principale</span>
                        <div class="kpi-value fs-4" id="htTopCause">Aucune</div>
                        <div class="small text-muted" id="htTopCauseSub">0 min</div>
                    </div>
                </div>
            </div>

            <div class="row g-3 mb-4">
                <div class="col-lg-8">
                    <div class="dashboard-card">
                        <div class="card-royal-banner">
                            <div>
                                <h2 class="section-heading">Évolution des Arrêts Hors Tirage</h2>
                                <p class="section-sub">Suivi chronologique par date</p>
                            </div>
                        </div>
                        <div class="chart-container">
                            <canvas id="horsTirageTrendChart"></canvas>
                        </div>
                    </div>
                </div>
                <div class="col-lg-4">
                    <div class="dashboard-card">
                        <div class="card-royal-banner">
                            <div>
                                <h2 class="section-heading">Répartition par Cause</h2>
                                <p class="section-sub">Origine des arrêts hors tirage</p>
                            </div>
                        </div>
                        <div class="chart-container">
                            <canvas id="horsTirageCauseChart"></canvas>
                        </div>
                    </div>
                </div>
            </div>

            <div class="dashboard-card">
                <h2 class="section-heading mb-3">Détail des Arrêts Hors Tirage</h2>
                <div class="table-responsive">
                    <table class="table table-custom">
                        <thead>
                            <tr>
                                <th>DATE</th>
                                <th>LIGNE</th>
                                <th>MACHINE</th>
                                <th>TYPE_ARRET</th>
                                <th>CAUSE_ARRET</th>
                                <th class="text-end">DUREE_MIN (<span class="unit-label">min</span>)</th>
                            </tr>
                        </thead>
                        <tbody id="horsTirageTableBody"></tbody>
                    </table>
                </div>
            </div>
        </div>

        <!-- =================================================================
             VUE 4 : ARRÊTS PLANIFIÉS
             ================================================================= -->
        <div id="view-planifies" class="dashboard-view d-none">
            <div class="row g-3 mb-4">
                <div class="col-md-4">
                    <div class="kpi-card kpi-positive">
                        <span class="kpi-title">Volume Arrêts Planifiés</span>
                        <div class="kpi-value" id="planTotalDuration" style="color: var(--teal-planned);">0 min</div>
                        <div class="small text-muted">Durée totale des arrêts planifiés</div>
                    </div>
                </div>
                <div class="col-md-4">
                    <div class="kpi-card">
                        <span class="kpi-title">Interventions Planifiées</span>
                        <div class="kpi-value" id="planEventCount">0</div>
                        <div class="small text-muted">Arrêts planifiés enregistrés</div>
                    </div>
                </div>
                <div class="col-md-4">
                    <div class="kpi-card kpi-purple">
                        <span class="kpi-title">Part des Arrêts Planifiés</span>
                        <div class="kpi-value" id="planSharePct" style="color: var(--vivid-purple);">0.0%</div>
                        <div class="small text-muted">Ratio Planifié / Total arrêts</div>
                    </div>
                </div>
            </div>

            <div class="row g-3 mb-4">
                <div class="col-lg-7">
                    <div class="dashboard-card">
                        <div class="card-royal-banner">
                            <div>
                                <h2 class="section-heading">Répartition des Arrêts Planifiés par Cause</h2>
                                <p class="section-sub">Durée par CAUSE_ARRET planifiée</p>
                            </div>
                        </div>
                        <div class="chart-container">
                            <canvas id="planifiesBarChart"></canvas>
                        </div>
                    </div>
                </div>
                <div class="col-lg-5">
                    <div class="dashboard-card">
                        <div class="card-royal-banner">
                            <div>
                                <h2 class="section-heading">Arrêts Planifiés par Machine</h2>
                                <p class="section-sub">Répartition par MACHINE</p>
                            </div>
                        </div>
                        <div class="chart-container">
                            <canvas id="planifiesDoughnutChart"></canvas>
                        </div>
                    </div>
                </div>
            </div>

            <div class="dashboard-card">
                <h2 class="section-heading mb-3">Liste des Arrêts Planifiés</h2>
                <div class="table-responsive">
                    <table class="table table-custom">
                        <thead>
                            <tr>
                                <th>DATE</th>
                                <th>LIGNE</th>
                                <th>MACHINE</th>
                                <th>TYPE_ARRET</th>
                                <th>CAUSE_ARRET</th>
                                <th class="text-end">DUREE_MIN (<span class="unit-label">min</span>)</th>
                            </tr>
                        </thead>
                        <tbody id="planifiesTableBody"></tbody>
                    </table>
                </div>
            </div>
        </div>

    </main>

    <!-- =====================================================================
         FENÊTRE MODALE : CALCULER LES KPIs ET SAISIR (AVEC SAUVEGARDE AUTO)
         ===================================================================== -->
    <div class="modal fade" id="kpiModal" tabindex="-1" aria-labelledby="kpiModalLabel" aria-hidden="true">
        <div class="modal-dialog modal-xl modal-dialog-centered modal-dialog-scrollable">
            <div class="modal-content shadow-lg">
                <div class="modal-header modal-header-navy">
                    <div>
                        <h5 class="modal-title fw-bold" id="kpiModalLabel">
                            <i class="bi bi-calculator-fill me-2"></i>Calcul et Saisie Mensuelle des KPIs Maintenance
                        </h5>
                        <div class="small" style="color: var(--light-blue);">
                            Vos saisies sont conservées automatiquement dans le navigateur après avoir cliqué sur Enregistrer
                        </div>
                    </div>
                    <button type="button" class="btn-close btn-close-white" data-bs-dismiss="modal" aria-label="Fermer"></button>
                </div>

                <div class="modal-body p-4">
                    <!-- Sélection du mois et de l'unité dans la fenêtre de saisie -->
                    <div class="row g-3 align-items-end mb-4 p-3 rounded-4" style="background-color: var(--light-blue);">
                        <div class="col-md-6">
                            <label for="modalMonthSelect" class="form-label fw-bold mb-1" style="color: var(--navy-deep);">
                                <i class="bi bi-calendar-check me-1"></i>1. Mois sélectionné :
                            </label>
                            <select id="modalMonthSelect" class="form-select fw-semibold">
                                <option value="2026-01">Janvier 2026</option>
                                <option value="2026-02">Février 2026</option>
                                <option value="2026-03">Mars 2026</option>
                                <option value="2026-04">Avril 2026</option>
                                <option value="2026-05">Mai 2026</option>
                                <option value="2026-06">Juin 2026</option>
                                <option value="2026-07">Juillet 2026</option>
                                <option value="2026-08">Août 2026</option>
                                <option value="2026-09">Septembre 2026</option>
                                <option value="2026-10">Octobre 2026</option>
                                <option value="2026-11">Novembre 2026</option>
                                <option value="2026-12">Décembre 2026</option>
                            </select>
                        </div>
                        <div class="col-md-6">
                            <label for="modalInputUnit" class="form-label fw-bold mb-1" style="color: var(--navy-deep);">
                                <i class="bi bi-stopwatch me-1"></i>2. Unité des temps saisis :
                            </label>
                            <select id="modalInputUnit" class="form-select fw-semibold">
                                <option value="min" selected>Minutes (min)</option>
                                <option value="hour">Heures (h)</option>
                            </select>
                        </div>
                    </div>

                    <div class="row g-4">
                        <!-- BLOC 1 : Ligne 1 (Sidel) -->
                        <div class="col-lg-6">
                            <div class="line-box-sidel">
                                <div class="d-flex justify-content-between align-items-center mb-3">
                                    <h6 class="fw-bold mb-0 fs-5" style="color: var(--navy-deep);">
                                        <i class="bi bi-gear-wide-connected me-2" style="color: var(--electric-blue);"></i>Ligne 1 (Sidel)
                                    </h6>
                                    <span class="badge rounded-pill" style="background: var(--electric-blue); color: white;">Paramètres</span>
                                </div>

                                <div class="row g-2">
                                    <div class="col-sm-6">
                                        <label class="form-label small fw-semibold mb-1">Temps total de réparation (<span class="modal-unit-text">min</span>)</label>
                                        <input type="number" step="any" min="0" class="form-control kpi-input" id="l1RepairTime" placeholder="0">
                                    </div>
                                    <div class="col-sm-6">
                                        <label class="form-label small fw-semibold mb-1">Nombre de panne</label>
                                        <input type="number" step="1" min="0" class="form-control kpi-input" id="l1Breakdowns" placeholder="0">
                                    </div>
                                    <div class="col-sm-12">
                                        <label class="form-label small fw-semibold mb-1">Temps de fonctionnement (<span class="modal-unit-text">min</span>)</label>
                                        <input type="number" step="any" min="0" class="form-control kpi-input" id="l1RunTime" placeholder="0">
                                    </div>
                                    <div class="col-sm-6">
                                        <label class="form-label small fw-semibold mb-1">Temps correctif (<span class="modal-unit-text">min</span>)</label>
                                        <input type="number" step="any" min="0" class="form-control kpi-input" id="l1Corrective" placeholder="0">
                                    </div>
                                    <div class="col-sm-6">
                                        <label class="form-label small fw-semibold mb-1">Temps préventifs (<span class="modal-unit-text">min</span>)</label>
                                        <input type="number" step="any" min="0" class="form-control kpi-input" id="l1Preventive" placeholder="0">
                                    </div>
                                </div>

                                <!-- Aperçu des calculs en direct pour Ligne 1 -->
                                <div class="calc-preview-grid">
                                    <div class="calc-preview-item"><span>MTTR</span><strong id="prevL1Mttr">0.00 min</strong></div>
                                    <div class="calc-preview-item"><span>MTBF</span><strong id="prevL1Mtbf">0.00 min</strong></div>
                                    <div class="calc-preview-item"><span>Taux de panne</span><strong id="prevL1FailRate">0.0000</strong></div>
                                    <div class="calc-preview-item"><span>Disponibilité machine</span><strong id="prevL1Avail" style="color: var(--vivid-purple);">0.00 %</strong></div>
                                    <div class="calc-preview-item" style="grid-column: span 2;"><span>Taux de maintenance corrective</span><strong id="prevL1Corr">0.0 %</strong></div>
                                </div>
                            </div>
                        </div>

                        <!-- BLOC 2 : Ligne 2 (KHS) -->
                        <div class="col-lg-6">
                            <div class="line-box-khs">
                                <div class="d-flex justify-content-between align-items-center mb-3">
                                    <h6 class="fw-bold mb-0 fs-5" style="color: var(--navy-deep);">
                                        <i class="bi bi-gear-wide-connected me-2" style="color: var(--emerald-green);"></i>Ligne 2 (KHS)
                                    </h6>
                                    <span class="badge rounded-pill" style="background: var(--emerald-green); color: white;">Paramètres</span>
                                </div>

                                <div class="row g-2">
                                    <div class="col-sm-6">
                                        <label class="form-label small fw-semibold mb-1">Temps total de réparation (<span class="modal-unit-text">min</span>)</label>
                                        <input type="number" step="any" min="0" class="form-control kpi-input" id="l2RepairTime" placeholder="0">
                                    </div>
                                    <div class="col-sm-6">
                                        <label class="form-label small fw-semibold mb-1">Nombre de panne</label>
                                        <input type="number" step="1" min="0" class="form-control kpi-input" id="l2Breakdowns" placeholder="0">
                                    </div>
                                    <div class="col-sm-12">
                                        <label class="form-label small fw-semibold mb-1">Temps de fonctionnement (<span class="modal-unit-text">min</span>)</label>
                                        <input type="number" step="any" min="0" class="form-control kpi-input" id="l2RunTime" placeholder="0">
                                    </div>
                                    <div class="col-sm-6">
                                        <label class="form-label small fw-semibold mb-1">Temps correctif (<span class="modal-unit-text">min</span>)</label>
                                        <input type="number" step="any" min="0" class="form-control kpi-input" id="l2Corrective" placeholder="0">
                                    </div>
                                    <div class="col-sm-6">
                                        <label class="form-label small fw-semibold mb-1">Temps préventifs (<span class="modal-unit-text">min</span>)</label>
                                        <input type="number" step="any" min="0" class="form-control kpi-input" id="l2Preventive" placeholder="0">
                                    </div>
                                </div>

                                <!-- Aperçu des calculs en direct pour Ligne 2 -->
                                <div class="calc-preview-grid">
                                    <div class="calc-preview-item"><span>MTTR</span><strong id="prevL2Mttr">0.00 min</strong></div>
                                    <div class="calc-preview-item"><span>MTBF</span><strong id="prevL2Mtbf">0.00 min</strong></div>
                                    <div class="calc-preview-item"><span>Taux de panne</span><strong id="prevL2FailRate">0.0000</strong></div>
                                    <div class="calc-preview-item"><span>Disponibilité machine</span><strong id="prevL2Avail" style="color: var(--vivid-purple);">0.00 %</strong></div>
                                    <div class="calc-preview-item" style="grid-column: span 2;"><span>Taux de maintenance corrective</span><strong id="prevL2Corr">0.0 %</strong></div>
                                </div>
                            </div>
                        </div>
                    </div>
                </div>

                <div class="modal-footer bg-light px-4 py-3">
                    <button type="button" class="btn btn-outline-secondary fw-semibold px-4" data-bs-dismiss="modal" style="border-radius: 10px;">
                        Annuler
                    </button>
                    <button type="button" id="saveKpisBtn" class="btn fw-semibold px-4 text-white" style="background-color: var(--industrial-blue); border-radius: 10px;">
                        <i class="bi bi-check2-circle me-1"></i>Enregistrer
                    </button>
                </div>
            </div>
        </div>
    </div>

    <!-- Petite bulle de notification en bas à droite -->
    <div class="toast-container position-fixed bottom-0 end-0 p-3" style="z-index: 1080;">
        <div id="appToast" class="toast align-items-center text-white border-0 rounded-4 shadow" role="alert" aria-live="assertive" aria-atomic="true" style="background-color: var(--navy-deep);">
            <div class="d-flex">
                <div class="toast-body fw-medium" id="appToastBody">Action effectuée.</div>
                <button type="button" class="btn-close btn-close-white me-2 m-auto" data-bs-dismiss="toast" aria-label="Fermer"></button>
            </div>
        </div>
    </div>

    <!-- Script Bootstrap (nécessaire pour ouvrir/fermer la fenêtre modale et les notifications) -->
    <script src="https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/js/bootstrap.bundle.min.js"></script>

    <script>
        /* =====================================================================
           CODE JAVASCRIPT : CERVEAU DU DASHBOARD SAFIA KSIBA
           ===================================================================== */

        // 1. Activation du plugin d'affichage des valeurs numériques sur les graphiques
        if (window.Chart && window.ChartDataLabels) {
            Chart.register(ChartDataLabels);
        }

        // 2. Clés utilisées pour sauvegarder les données dans la mémoire du navigateur (localStorage)
        // Grâce à localStorage, les données restent enregistrées même si on ferme et rouvre le fichier HTML.
        const STORAGE_KEYS = {
            MONTHLY_KPIS: 'safia_ksiba_monthly_kpis_v1',
            STOPPAGES: 'safia_ksiba_stoppages_v1',
            SOURCE_LABEL: 'safia_ksiba_source_label_v1'
        };

        // 3. Objet "state" : contient l'état actuel de l'application (filtres actifs + données)
        let state = {
            currentView: 'synthese', // Onglet affiché ('synthese', 'internes', 'hors-tirage', 'planifies')
            lineFilter: 'ALL',       // Ligne choisie ('ALL', 'Sidel', 'KHS')
            monthFilter: '2026-12',  // Mois choisi
            dateFrom: '',            // Date début du calendrier
            dateTo: '',              // Date fin du calendrier
            unit: 'min',             // Unité d'affichage ('min' ou 'hour')
            stoppages: [],           // Liste des arrêts importés depuis Excel
            monthlyKpis: {}          // KPIs saisis par mois (ex: { "2026-12": { L1: {...}, L2: {...} } })
        };

        // 4. Objet "charts" : garde en mémoire chaque graphique pour pouvoir le détruire avant de le redessiner
        let charts = {
            syntheseBar: null,
            syntheseDoughnut: null,
            pareto: null,
            htTrend: null,
            htCause: null,
            planBar: null,
            planDoughnut: null
        };

        // =====================================================================
        // NORMALISATION INTELLIGENTE DES NOMS DE MACHINES
        // Objectif : Ne pas séparer les majuscules, minuscules, accents ou fautes de frappe,
        // et unifier "Souffleuse" avec "SB014".
        // =====================================================================
        function normalizeMachineName(rawMachine) {
            const original = String(rawMachine || '').trim();
            if (!original) return 'Machine non précisée';

            // Étape A : On met tout en minuscules, on retire les accents (é -> e)
            // et on supprime les espaces/tirets multiples pour comparer les lettres entre elles
            const simplified = original
                .toLowerCase()
                .normalize('NFD')
                .replace(/[\u0300-\u036f]/g, '') // Enlève les accents
                .replace(/[^a-z0-9]/g, '');      // Garde uniquement les lettres et chiffres

            // Étape B : Cas particulier demandé -> Souffleuse et SB014 sont la même machine
            if (simplified.includes('souffleuse') || simplified.includes('soufleuse') || simplified.includes('sb014')) {
                return 'Souffleuse (SB014)';
            }

            // Étape C : Cas particulier demandé -> Étiqueteuse (etiquiteuse, ETIQUITEUSE, etiquteuse, etiqueteuse...)
            if (simplified.includes('etiqu') || simplified.includes('etiq')) {
                return 'Étiqueteuse';
            }

            // Étape D : Autres machines courantes d'embouteillage (insensible à la casse et aux variantes)
            if (simplified.includes('soutireuse') || simplified.includes('soutir')) return 'Soutireuse';
            if (simplified.includes('boucheuse') || simplified.includes('bouchon')) return 'Boucheuse';
            if (simplified.includes('fardeleuse') || simplified.includes('fardel')) return 'Fardeleuse';
            if (simplified.includes('palettiseur') || simplified.includes('palet')) return 'Palettiseur';
            if (simplified.includes('banderoleuse') || simplified.includes('bander')) return 'Banderoleuse';
            if (simplified.includes('convoyeur')) return 'Convoyeur';
            if (simplified.includes('dateuse') || simplified.includes('codeuse')) return 'Dateuse / Codeuse';
            if (simplified.includes('mirage') || simplified.includes('inspect')) return 'Inspectrice';

            // Étape E : Pour toute autre machine non listée ci-dessus, on met simplement
            // la 1ère lettre en Majuscule et le reste en minuscules (ex: "POMPE" et "pompe" -> "Pompe")
            const cleanSpaces = original.replace(/\s+/g, ' ').toLowerCase();
            return cleanSpaces.charAt(0).toUpperCase() + cleanSpaces.slice(1);
        }

        // =====================================================================
        // FONCTIONS DE SAUVEGARDE PERMANENTE (LOCALSTORAGE)
        // =====================================================================

        // Enregistre les KPIs saisis et les arrêts Excel dans le navigateur
        function saveDataToStorage(sourceLabelText) {
            try {
                localStorage.setItem(STORAGE_KEYS.MONTHLY_KPIS, JSON.stringify(state.monthlyKpis));
                localStorage.setItem(STORAGE_KEYS.STOPPAGES, JSON.stringify(state.stoppages));
                if (sourceLabelText) {
                    localStorage.setItem(STORAGE_KEYS.SOURCE_LABEL, sourceLabelText);
                }
            } catch (error) {
                console.error('Impossible de sauvegarder dans localStorage :', error);
            }
        }

        // Charge automatiquement les données précédemment enregistrées à l'ouverture de la page
        function loadDataFromStorage() {
            try {
                const savedKpis = localStorage.getItem(STORAGE_KEYS.MONTHLY_KPIS);
                const savedStoppages = localStorage.getItem(STORAGE_KEYS.STOPPAGES);
                const savedLabel = localStorage.getItem(STORAGE_KEYS.SOURCE_LABEL);

                if (savedKpis) {
                    state.monthlyKpis = JSON.parse(savedKpis);
                }
                if (savedStoppages) {
                    // On ré-applique la normalisation des noms de machines même sur d'anciennes données sauvegardées
                    const parsedStoppages = JSON.parse(savedStoppages);
                    state.stoppages = parsedStoppages.map(item => ({
                        ...item,
                        machine: normalizeMachineName(item.machine)
                    }));
                }
                if (savedLabel) {
                    document.getElementById('sidebarDataSourceInfo').textContent = savedLabel;
                } else if (Object.keys(state.monthlyKpis).length > 0) {
                    document.getElementById('sidebarDataSourceInfo').textContent = 'KPIs enregistrés chargés depuis la mémoire';
                }
            } catch (error) {
                console.error('Erreur lors du chargement depuis localStorage :', error);
            }
        }

        // =====================================================================
        // CALCULS DES INDICATEURS DE MAINTENANCE (KPIs)
        // =====================================================================
        function computeKpis(params) {
            const repairTime = Number(params.repairTimeMin) || 0;
            const breakdowns = Number(params.breakdowns) || 0;
            const runTime = Number(params.runTimeMin) || 0;
            const corrective = Number(params.correctiveMin) || 0;
            const preventive = Number(params.preventiveMin) || 0;

            // Formules officielles :
            const mttrMin = breakdowns > 0 ? repairTime / breakdowns : 0;
            const mtbfMin = breakdowns > 0 ? runTime / breakdowns : 0;
            const failureRate = runTime > 0 ? breakdowns / runTime : 0;
            const availability = (mttrMin + mtbfMin) > 0 ? (mtbfMin / (mttrMin + mtbfMin)) * 100 : 0;
            const correctiveRate = (corrective + preventive) > 0 ? (corrective / (corrective + preventive)) * 100 : 0;

            return {
                mttrMin,
                mtbfMin,
                failureRate,
                availability,
                correctiveRate,
                hasSavedEntry: Boolean(params._saved)
            };
        }

        // Formate une durée en minutes ou en heures selon le bouton choisi
        function formatDuration(minutesValue, includeUnit = true) {
            const val = Number(minutesValue) || 0;
            if (state.unit === 'hour') {
                const h = val / 60;
                return includeUnit ? `${h.toFixed(2)} h` : h.toFixed(2);
            }
            return includeUnit ? `${Math.round(val).toLocaleString('fr-FR')} min` : Math.round(val).toLocaleString('fr-FR');
        }

        // Formate une durée décimale (utile pour MTTR et MTBF)
        function formatFloatDuration(minutesValue) {
            const val = Number(minutesValue) || 0;
            if (state.unit === 'hour') {
                return `${(val / 60).toFixed(2)} h`;
            }
            return `${val.toFixed(1)} min`;
        }

        // Affiche une petite notification en bas à droite de l'écran
        function showToast(message) {
            const toastEl = document.getElementById('appToast');
            document.getElementById('appToastBody').textContent = message;
            const toast = new bootstrap.Toast(toastEl, { delay: 3500 });
            toast.show();
        }

        // =====================================================================
        // CLASSIFICATION DES TYPES D'ARRÊTS & RÈGLE DU PARETO
        // =====================================================================

        // Uniformise le texte de la colonne TYPE_ARRET du fichier Excel
        function normalizeStopType(rawType) {
            const t = String(rawType || '').toLowerCase().trim();
            if (t.includes('planif')) return 'Arrêt planifié';
            if (t.includes('hors') || t.includes('extern')) return 'Arrêt hors tirage';
            if (t.includes('micro')) return 'Micro-arrêt';
            // Si le fichier indique "Panne" ou "Panne machine", on le classe en "Panne machine"
            if (t.includes('panne')) return 'Panne machine';
            return 'Autre arrêt interne';
        }

        // RÈGLE DEMANDÉE :
        // Dans le diagramme de Pareto, on prend UNIQUEMENT les pannes machines (arrêts internes de type panne),
        // et on EXCLUT les micro-arrêts et tous les autres types d'arrêts.
        function isParetoMachineBreakdown(type) {
            return type === 'Panne machine';
        }

        // Associe une couleur de badge à chaque typologie d'arrêt
        function getTypeBadgeClass(type) {
            switch (type) {
                case 'Panne machine':       return 'badge-panne';
                case 'Autre arrêt interne': return 'badge-interne';
                case 'Arrêt hors tirage':   return 'badge-externe';
                case 'Micro-arrêt':         return 'badge-micro';
                case 'Arrêt planifié':      return 'badge-planifie';
                default:                    return 'badge-interne';
            }
        }

        // Filtre les lignes Excel selon la ligne, le mois et le calendrier choisis
        function getFilteredStoppages() {
            return state.stoppages.filter(item => {
                if (state.lineFilter !== 'ALL' && item.line.toLowerCase() !== state.lineFilter.toLowerCase()) {
                    return false;
                }
                if (state.monthFilter !== 'ALL' && !item.date.startsWith(state.monthFilter)) {
                    return false;
                }
                if (state.dateFrom && item.date < state.dateFrom) {
                    return false;
                }
                if (state.dateTo && item.date > state.dateTo) {
                    return false;
                }
                return true;
            });
        }

        // =====================================================================
        // GESTION DE LA NAVIGATION ENTRE LES ONGLETS
        // =====================================================================
        function switchView(viewName) {
            state.currentView = viewName;

            // Met en surbrillance le bouton cliqué dans le menu gauche
            document.querySelectorAll('.sidebar-link').forEach(btn => {
                btn.classList.toggle('active', btn.dataset.view === viewName);
            });

            // Cache toutes les vues puis affiche uniquement celle demandée
            document.querySelectorAll('.dashboard-view').forEach(section => {
                section.classList.add('d-none');
            });
            document.getElementById(`view-${viewName}`).classList.remove('d-none');

            // Ferme le menu mobile si ouvert
            document.getElementById('sidebar').classList.remove('open');
            document.getElementById('sidebarOverlay').classList.remove('show');

            refreshAllViews();
        }

        // =====================================================================
        // VUE 1 : SYNTHÈSE & KPIs
        // =====================================================================
        function getSelectedMonthForKpis() {
            if (state.monthFilter !== 'ALL') return state.monthFilter;
            if (state.dateFrom && state.dateFrom.length >= 7) return state.dateFrom.slice(0, 7);
            return document.getElementById('modalMonthSelect').value || '2026-12';
        }

        // Additionne ou récupère les KPIs enregistrés selon le mois et la ligne sélectionnés
        function getAggregatedKpisForSelection() {
            const monthsToInclude = state.monthFilter === 'ALL'
                ? Object.keys(state.monthlyKpis)
                : (state.monthlyKpis[state.monthFilter] ? [state.monthFilter] : []);

            const sumBloc = (blocKey) => {
                return monthsToInclude.reduce((acc, m) => {
                    const entry = state.monthlyKpis[m]?.[blocKey];
                    if (entry) {
                        acc.repairTimeMin += Number(entry.repairTimeMin) || 0;
                        acc.breakdowns += Number(entry.breakdowns) || 0;
                        acc.runTimeMin += Number(entry.runTimeMin) || 0;
                        acc.correctiveMin += Number(entry.correctiveMin) || 0;
                        acc.preventiveMin += Number(entry.preventiveMin) || 0;
                        acc._saved = true;
                    }
                    return acc;
                }, { repairTimeMin: 0, breakdowns: 0, runTimeMin: 0, correctiveMin: 0, preventiveMin: 0, _saved: false });
            };

            const l1Params = sumBloc('L1');
            const l2Params = sumBloc('L2');

            let globalParams;
            if (state.lineFilter === 'Sidel') {
                globalParams = l1Params;
            } else if (state.lineFilter === 'KHS') {
                globalParams = l2Params;
            } else {
                globalParams = {
                    repairTimeMin: l1Params.repairTimeMin + l2Params.repairTimeMin,
                    breakdowns: l1Params.breakdowns + l2Params.breakdowns,
                    runTimeMin: l1Params.runTimeMin + l2Params.runTimeMin,
                    correctiveMin: l1Params.correctiveMin + l2Params.correctiveMin,
                    preventiveMin: l1Params.preventiveMin + l2Params.preventiveMin,
                    _saved: l1Params._saved || l2Params._saved
                };
            }

            return {
                global: computeKpis(globalParams),
                l1: computeKpis(l1Params),
                l2: computeKpis(l2Params)
            };
        }

        function formatFailureRate(ratePerMin) {
            const val = Number(ratePerMin) || 0;
            if (!val) return '0';
            if (state.unit === 'hour') {
                return `${(val * 60).toFixed(4)} /h`;
            }
            return `${val.toFixed(4)} /min`;
        }

        function renderSyntheseView() {
            const kpis = getAggregatedKpisForSelection();

            // Mise à jour des valeurs dans les 5 cartes KPI
            document.getElementById('kpiMttrVal').textContent = kpis.global.hasSavedEntry ? formatFloatDuration(kpis.global.mttrMin) : '0';
            document.getElementById('kpiMttrL1').textContent = kpis.l1.hasSavedEntry ? formatFloatDuration(kpis.l1.mttrMin) : '0';
            document.getElementById('kpiMttrL2').textContent = kpis.l2.hasSavedEntry ? formatFloatDuration(kpis.l2.mttrMin) : '0';

            document.getElementById('kpiMtbfVal').textContent = kpis.global.hasSavedEntry ? formatFloatDuration(kpis.global.mtbfMin) : '0';
            document.getElementById('kpiMtbfL1').textContent = kpis.l1.hasSavedEntry ? formatFloatDuration(kpis.l1.mtbfMin) : '0';
            document.getElementById('kpiMtbfL2').textContent = kpis.l2.hasSavedEntry ? formatFloatDuration(kpis.l2.mtbfMin) : '0';

            document.getElementById('kpiFailureRateVal').textContent = kpis.global.hasSavedEntry ? formatFailureRate(kpis.global.failureRate) : '0';
            document.getElementById('kpiFailureRateL1').textContent = kpis.l1.hasSavedEntry ? formatFailureRate(kpis.l1.failureRate) : '0';
            document.getElementById('kpiFailureRateL2').textContent = kpis.l2.hasSavedEntry ? formatFailureRate(kpis.l2.failureRate) : '0';

            // Vérification de la norme Disponibilité (> 80%)
            const availVal = kpis.global.hasSavedEntry ? kpis.global.availability : 0;
            document.getElementById('kpiAvailVal').textContent = `${availVal.toFixed(1)}%`;
            document.getElementById('kpiAvailL1').textContent = `${(kpis.l1.hasSavedEntry ? kpis.l1.availability : 0).toFixed(1)}%`;
            document.getElementById('kpiAvailL2').textContent = `${(kpis.l2.hasSavedEntry ? kpis.l2.availability : 0).toFixed(1)}%`;

            const availCard = document.getElementById('cardAvailability');
            const availBadge = document.getElementById('availNormBadge');
            const availNote = document.getElementById('availNormNote');
            availCard.classList.remove('kpi-alert-red');

            if (kpis.global.hasSavedEntry) {
                if (availVal > 80) {
                    availBadge.textContent = 'Conforme (> 80%)';
                    availBadge.style.background = 'rgba(22,163,74,0.15)';
                    availBadge.style.color = '#15803D';
                    availNote.textContent = 'MTBF / (MTTR + MTBF) · Norme > 80% OK';
                } else {
                    availBadge.textContent = 'Disponibilité ≤ 80%';
                    availBadge.style.background = 'rgba(220,38,38,0.15)';
                    availBadge.style.color = '#B91C1C';
                    availNote.textContent = 'MTBF / (MTTR + MTBF) · Norme > 80% non atteinte';
                }
            } else {
                availBadge.textContent = 'Norme > 80%';
                availBadge.style.background = 'rgba(105,65,198,0.14)';
                availBadge.style.color = 'var(--vivid-purple)';
                availNote.textContent = 'MTBF / (MTTR + MTBF) · Norme > 80%';
            }

            // Vérification de la norme Maintenance Corrective (< 25%)
            const corrVal = kpis.global.hasSavedEntry ? kpis.global.correctiveRate : 0;
            document.getElementById('kpiCorrVal').textContent = `${corrVal.toFixed(1)}%`;
            document.getElementById('kpiCorrL1').textContent = `${(kpis.l1.hasSavedEntry ? kpis.l1.correctiveRate : 0).toFixed(1)}%`;
            document.getElementById('kpiCorrL2').textContent = `${(kpis.l2.hasSavedEntry ? kpis.l2.correctiveRate : 0).toFixed(1)}%`;

            const corrCard = document.getElementById('cardCorrective');
            const corrBadge = document.getElementById('corrNormBadge');
            const corrNote = document.getElementById('corrNormNote');
            const corrValueEl = document.getElementById('kpiCorrVal');

            if (kpis.global.hasSavedEntry && corrVal > 25) {
                corrCard.classList.add('kpi-alert-red');
                corrValueEl.style.color = '#DC2626';
                corrBadge.textContent = 'taux > 25%';
                corrBadge.style.background = 'rgba(220,38,38,0.18)';
                corrBadge.style.color = '#B91C1C';
                corrNote.textContent = 'taux > 25% (hors norme < 25%)';
                corrNote.style.color = '#B91C1C';
                corrNote.style.fontWeight = '700';
            } else {
                corrCard.classList.remove('kpi-alert-red');
                corrValueEl.style.color = 'var(--navy-deep)';
                corrBadge.textContent = 'Norme < 25%';
                corrBadge.style.background = 'rgba(245,158,11,0.16)';
                corrBadge.style.color = '#B45309';
                corrNote.textContent = 'T. corr. / (T. corr. + T. prév.) · Norme < 25%';
                corrNote.style.color = 'var(--slate-gray)';
                corrNote.style.fontWeight = '400';
            }

            document.getElementById('syntheseUnitBadge').textContent = state.unit === 'hour' ? 'Unité : Heures (h)' : 'Unité : Minutes (min)';

            // Graphiques de synthèse par typologie
            const filtered = getFilteredStoppages();
            const categories = ['Panne machine', 'Autre arrêt interne', 'Micro-arrêt', 'Arrêt hors tirage', 'Arrêt planifié'];
            const factor = state.unit === 'hour' ? (1 / 60) : 1;

            const catValues = categories.map(cat =>
                Number((filtered.filter(d => d.type === cat).reduce((s, d) => s + d.durationMin, 0) * factor).toFixed(2))
            );

            if (charts.syntheseBar) charts.syntheseBar.destroy();
            charts.syntheseBar = new Chart(document.getElementById('syntheseBarChart').getContext('2d'), {
                type: 'bar',
                data: {
                    labels: categories,
                    datasets: [{
                        label: `Durée (${state.unit === 'hour' ? 'h' : 'min'})`,
                        data: catValues,
                        backgroundColor: ['#EF4444', '#1677FF', '#6941C6', '#F59E0B', '#10B981'],
                        borderRadius: 8
                    }]
                },
                options: {
                    responsive: true,
                    maintainAspectRatio: false,
                    plugins: {
                        legend: { display: false },
                        datalabels: {
                            anchor: 'end',
                            align: 'top',
                            color: '#061E3A',
                            font: { weight: 'bold', size: 11 },
                            formatter: (v) => v > 0 ? v : ''
                        }
                    },
                    scales: {
                        y: {
                            beginAtZero: true,
                            grace: '15%',
                            title: { display: true, text: state.unit === 'hour' ? 'Durée (Heures)' : 'Durée (Minutes)' }
                        }
                    }
                }
            });

            if (charts.syntheseDoughnut) charts.syntheseDoughnut.destroy();
            charts.syntheseDoughnut = new Chart(document.getElementById('syntheseDoughnutChart').getContext('2d'), {
                type: 'doughnut',
                data: {
                    labels: categories,
                    datasets: [{
                        data: catValues,
                        backgroundColor: ['#EF4444', '#1677FF', '#6941C6', '#F59E0B', '#10B981'],
                        borderWidth: 2,
                        borderColor: '#FFFFFF'
                    }]
                },
                options: {
                    responsive: true,
                    maintainAspectRatio: false,
                    cutout: '58%',
                    plugins: {
                        legend: { position: 'bottom', labels: { font: { family: 'Inter', size: 12 } } },
                        datalabels: {
                            color: '#FFFFFF',
                            font: { weight: 'bold', size: 11 },
                            formatter: (value, ctx) => {
                                const sum = ctx.dataset.data.reduce((a, b) => a + b, 0);
                                if (!sum || !value) return '';
                                const pct = (value / sum) * 100;
                                return pct >= 5 ? `${pct.toFixed(1)}%` : '';
                            }
                        }
                    }
                }
            });

            // Remplissage du tableau récapitulatif
            const grandTotalMin = filtered.reduce((s, d) => s + d.durationMin, 0);
            const tbody = document.getElementById('syntheseSummaryTableBody');
            tbody.innerHTML = categories.map(cat => {
                const items = filtered.filter(d => d.type === cat);
                const totMin = items.reduce((s, d) => s + d.durationMin, 0);
                const pct = grandTotalMin > 0 ? ((totMin / grandTotalMin) * 100).toFixed(1) : '0.0';
                return `
                    <tr>
                        <td><span class="badge ${getTypeBadgeClass(cat)} px-3 py-2 rounded-pill">${cat}</span></td>
                        <td class="text-center">${items.length}</td>
                        <td class="text-end fw-bold">${formatDuration(totMin, false)}</td>
                        <td class="text-end fw-semibold" style="color: var(--industrial-blue);">${pct} %</td>
                    </tr>
                `;
            }).join('');
        }

        // =====================================================================
        // VUE 2 : PARETO DES ARRÊTS INTERNES (UNIQUEMENT PANNES MACHINES)
        // =====================================================================
        function renderInternesView() {
            // Filtrage strict : on garde uniquement les lignes dont le type est "Panne machine"
            // Les micro-arrêts et autres arrêts sont volontairement exclus ici.
            const pannesMachinesData = getFilteredStoppages().filter(d => isParetoMachineBreakdown(d.type));
            const totalPanneMin = pannesMachinesData.reduce((s, d) => s + d.durationMin, 0);

            // Regroupement des pannes par machine normalisée (majuscules/minuscules fusionnées + Souffleuse = SB014)
            const machineMap = {};
            pannesMachinesData.forEach(item => {
                const mName = normalizeMachineName(item.machine);
                if (!machineMap[mName]) {
                    machineMap[mName] = {
                        machine: mName,
                        totalMin: 0,
                        details: []
                    };
                }
                machineMap[mName].totalMin += item.durationMin;
                machineMap[mName].details.push(item);
            });

            // Tri décroissant obligatoire pour un diagramme de Pareto (de la plus grande panne à la plus petite)
            const sortedMachines = Object.values(machineMap).sort((a, b) => b.totalMin - a.totalMin);

            // Mise à jour des 3 compteurs au-dessus du graphique
            document.getElementById('paretoMachineCount').textContent = sortedMachines.length;
            document.getElementById('paretoEventCount').textContent = pannesMachinesData.length;
            document.getElementById('paretoTotalDuration').textContent = formatDuration(totalPanneMin, true);

            const factor = state.unit === 'hour' ? (1 / 60) : 1;
            let cumMin = 0;
            const labels = [];
            const barValues = [];
            const cumPercentages = [];

            // Calcul des barres (durée) et de la courbe de pourcentage cumulé (80/20)
            sortedMachines.forEach(m => {
                labels.push(m.machine);
                barValues.push(Number((m.totalMin * factor).toFixed(2)));
                cumMin += m.totalMin;
                const pct = totalPanneMin > 0 ? (cumMin / totalPanneMin) * 100 : 0;
                cumPercentages.push(Number(pct.toFixed(1)));
            });

            if (charts.pareto) charts.pareto.destroy();
            charts.pareto = new Chart(document.getElementById('paretoChart').getContext('2d'), {
                type: 'bar',
                data: {
                    labels: labels,
                    datasets: [
                        {
                            type: 'line',
                            label: 'Cumul (%)',
                            data: cumPercentages,
                            borderColor: '#F59E0B',
                            backgroundColor: '#F59E0B',
                            borderWidth: 3,
                            pointRadius: 5,
                            yAxisID: 'y1',
                            tension: 0.2,
                            datalabels: {
                                align: 'top',
                                anchor: 'end',
                                color: '#B45309',
                                font: { weight: 'bold', size: 10 },
                                formatter: (v) => `${v}%`
                            }
                        },
                        {
                            type: 'bar',
                            label: `Durée Pannes Machines (${state.unit === 'hour' ? 'h' : 'min'})`,
                            data: barValues,
                            backgroundColor: '#1677FF',
                            borderRadius: 8,
                            yAxisID: 'y',
                            datalabels: {
                                anchor: 'end',
                                align: 'top',
                                color: '#061E3A',
                                font: { weight: 'bold', size: 11 },
                                formatter: (v) => v > 0 ? v : ''
                            }
                        }
                    ]
                },
                options: {
                    responsive: true,
                    maintainAspectRatio: false,
                    interaction: {
                        mode: 'index',
                        intersect: false
                    },
                    plugins: {
                        legend: { position: 'top' },
                        // Infobulle au survol affichant la liste précise des pannes de la machine
                        tooltip: {
                            backgroundColor: '#061E3A',
                            titleFont: { family: 'Inter', size: 13, weight: 'bold' },
                            bodyFont: { family: 'Inter', size: 12 },
                            padding: 14,
                            cornerRadius: 12,
                            callbacks: {
                                title: function(context) {
                                    const idx = context[0].dataIndex;
                                    const mObj = sortedMachines[idx];
                                    return mObj ? `${mObj.machine} — Total Pannes : ${formatDuration(mObj.totalMin, true)}` : '';
                                },
                                afterBody: function(context) {
                                    const idx = context[0].dataIndex;
                                    const mObj = sortedMachines[idx];
                                    if (!mObj || !mObj.details.length) return [];
                                    const lines = ['', 'Détail des pannes machines :'];
                                    mObj.details.forEach(d => {
                                        lines.push(`• [${d.date}] ${d.cause} (${formatDuration(d.durationMin, true)})`);
                                    });
                                    return lines;
                                }
                            }
                        }
                    },
                    scales: {
                        y: {
                            beginAtZero: true,
                            grace: '15%',
                            position: 'left',
                            title: { display: true, text: state.unit === 'hour' ? 'Durée (Heures)' : 'Durée (Minutes)' }
                        },
                        y1: {
                            beginAtZero: true,
                            max: 110,
                            position: 'right',
                            grid: { drawOnChartArea: false },
                            title: { display: true, text: 'Cumul (%)' },
                            ticks: { callback: v => v <= 100 ? v + '%' : '' }
                        }
                    }
                }
            });

            renderInternesTable(pannesMachinesData);
        }

        // Affiche le tableau détaillé sous le graphique Pareto
        function renderInternesTable(dataList) {
            const query = (document.getElementById('searchInternesInput').value || '').toLowerCase().trim();
            const filtered = dataList.filter(item =>
                !query ||
                item.machine.toLowerCase().includes(query) ||
                item.line.toLowerCase().includes(query) ||
                item.cause.toLowerCase().includes(query) ||
                item.type.toLowerCase().includes(query)
            );

            const tbody = document.getElementById('internesTableBody');
            if (filtered.length === 0) {
                tbody.innerHTML = `<tr><td colspan="6" class="text-center text-muted py-4">Aucune panne machine enregistrée (micro-arrêts et autres arrêts exclus).</td></tr>`;
                return;
            }

            tbody.innerHTML = filtered
                .sort((a, b) => b.date.localeCompare(a.date))
                .map(item => `
                    <tr>
                        <td class="fw-medium">${item.date}</td>
                        <td><span class="badge ${item.line.toLowerCase().includes('khs') ? 'badge-khs' : 'badge-sidel'} px-2 py-1 rounded-pill">${item.line}</span></td>
                        <td class="fw-bold">${item.machine}</td>
                        <td><span class="badge ${getTypeBadgeClass(item.type)} px-2 py-1 rounded-pill">${item.type}</span></td>
                        <td>${item.cause}</td>
                        <td class="text-end fw-bold" style="color: var(--electric-blue);">${formatDuration(item.durationMin, false)}</td>
                    </tr>
                `).join('');
        }

        // =====================================================================
        // VUE 3 : ARRÊTS HORS TIRAGE
        // =====================================================================
        function renderHorsTirageView() {
            const htData = getFilteredStoppages().filter(d => d.type === 'Arrêt hors tirage');
            const totalMin = htData.reduce((s, d) => s + d.durationMin, 0);

            document.getElementById('htTotalDuration').textContent = formatDuration(totalMin, true);
            document.getElementById('htEventCount').textContent = htData.length;

            const causeMap = {};
            htData.forEach(d => { causeMap[d.cause] = (causeMap[d.cause] || 0) + d.durationMin; });
            const sortedCauses = Object.entries(causeMap).sort((a, b) => b[1] - a[1]);

            if (sortedCauses.length > 0) {
                document.getElementById('htTopCause').textContent = sortedCauses[0][0];
                document.getElementById('htTopCauseSub').textContent = `Cumul : ${formatDuration(sortedCauses[0][1], true)}`;
            } else {
                document.getElementById('htTopCause').textContent = 'Aucun';
                document.getElementById('htTopCauseSub').textContent = '0 min';
            }

            const dateMap = {};
            htData.forEach(d => { dateMap[d.date] = (dateMap[d.date] || 0) + d.durationMin; });
            const sortedDates = Object.keys(dateMap).sort();
            const factor = state.unit === 'hour' ? (1 / 60) : 1;

            if (charts.htTrend) charts.htTrend.destroy();
            charts.htTrend = new Chart(document.getElementById('horsTirageTrendChart').getContext('2d'), {
                type: 'line',
                data: {
                    labels: sortedDates,
                    datasets: [{
                        label: `Arrêts Hors Tirage (${state.unit === 'hour' ? 'h' : 'min'})`,
                        data: sortedDates.map(dt => Number((dateMap[dt] * factor).toFixed(2))),
                        borderColor: '#F59E0B',
                        backgroundColor: 'rgba(245, 158, 11, 0.18)',
                        fill: true,
                        tension: 0.3,
                        borderWidth: 3,
                        pointRadius: 5,
                        datalabels: {
                            align: 'top',
                            anchor: 'end',
                            color: '#061E3A',
                            font: { weight: 'bold', size: 10 },
                            formatter: (v) => v > 0 ? v : ''
                        }
                    }]
                },
                options: {
                    responsive: true,
                    maintainAspectRatio: false,
                    scales: { y: { beginAtZero: true, grace: '15%' } }
                }
            });

            if (charts.htCause) charts.htCause.destroy();
            charts.htCause = new Chart(document.getElementById('horsTirageCauseChart').getContext('2d'), {
                type: 'doughnut',
                data: {
                    labels: sortedCauses.map(c => c[0]),
                    datasets: [{
                        data: sortedCauses.map(c => Number((c[1] * factor).toFixed(2))),
                        backgroundColor: ['#F59E0B', '#1677FF', '#6941C6', '#10B981', '#0A2E5A']
                    }]
                },
                options: {
                    responsive: true,
                    maintainAspectRatio: false,
                    plugins: {
                        legend: { position: 'bottom' },
                        datalabels: {
                            color: '#FFFFFF',
                            font: { weight: 'bold', size: 11 },
                            formatter: (v, ctx) => {
                                const sum = ctx.dataset.data.reduce((a, b) => a + b, 0);
                                return sum && v ? `${((v / sum) * 100).toFixed(1)}%` : '';
                            }
                        }
                    }
                }
            });

            const tbody = document.getElementById('horsTirageTableBody');
            tbody.innerHTML = htData.length === 0
                ? `<tr><td colspan="6" class="text-center text-muted py-4">Aucun arrêt hors tirage enregistré.</td></tr>`
                : htData.sort((a, b) => b.date.localeCompare(a.date)).map(item => `
                    <tr>
                        <td>${item.date}</td>
                        <td><span class="badge ${item.line.toLowerCase().includes('khs') ? 'badge-khs' : 'badge-sidel'} px-2 py-1 rounded-pill">${item.line}</span></td>
                        <td class="fw-semibold">${item.machine}</td>
                        <td><span class="badge badge-externe px-2 py-1 rounded-pill">${item.type}</span></td>
                        <td>${item.cause}</td>
                        <td class="text-end fw-bold" style="color: #B45309;">${formatDuration(item.durationMin, false)}</td>
                    </tr>
                `).join('');
        }

        // =====================================================================
        // VUE 4 : ARRÊTS PLANIFIÉS
        // =====================================================================
        function renderPlanifiesView() {
            const allFiltered = getFilteredStoppages();
            const planData = allFiltered.filter(d => d.type === 'Arrêt planifié');
            const totalPlanMin = planData.reduce((s, d) => s + d.durationMin, 0);
            const totalAllMin = allFiltered.reduce((s, d) => s + d.durationMin, 0);
            const sharePct = totalAllMin > 0 ? ((totalPlanMin / totalAllMin) * 100).toFixed(1) : '0.0';

            document.getElementById('planTotalDuration').textContent = formatDuration(totalPlanMin, true);
            document.getElementById('planEventCount').textContent = planData.length;
            document.getElementById('planSharePct').textContent = `${sharePct}%`;

            const factor = state.unit === 'hour' ? (1 / 60) : 1;

            const opMap = {};
            planData.forEach(d => { opMap[d.cause] = (opMap[d.cause] || 0) + d.durationMin; });
            const opEntries = Object.entries(opMap).sort((a, b) => b[1] - a[1]);

            if (charts.planBar) charts.planBar.destroy();
            charts.planBar = new Chart(document.getElementById('planifiesBarChart').getContext('2d'), {
                type: 'bar',
                data: {
                    labels: opEntries.map(e => e[0]),
                    datasets: [{
                        label: `Arrêts Planifiés (${state.unit === 'hour' ? 'h' : 'min'})`,
                        data: opEntries.map(e => Number((e[1] * factor).toFixed(2))),
                        backgroundColor: '#10B981',
                        borderRadius: 8,
                        datalabels: {
                            anchor: 'end',
                            align: 'top',
                            color: '#061E3A',
                            font: { weight: 'bold', size: 11 },
                            formatter: (v) => v > 0 ? v : ''
                        }
                    }]
                },
                options: {
                    responsive: true,
                    maintainAspectRatio: false,
                    scales: { y: { beginAtZero: true, grace: '15%' } }
                }
            });

            const machMap = {};
            planData.forEach(d => {
                const mName = normalizeMachineName(d.machine);
                machMap[mName] = (machMap[mName] || 0) + d.durationMin;
            });
            const machEntries = Object.entries(machMap).sort((a, b) => b[1] - a[1]);

            if (charts.planDoughnut) charts.planDoughnut.destroy();
            charts.planDoughnut = new Chart(document.getElementById('planifiesDoughnutChart').getContext('2d'), {
                type: 'doughnut',
                data: {
                    labels: machEntries.map(e => e[0]),
                    datasets: [{
                        data: machEntries.map(e => Number((e[1] * factor).toFixed(2))),
                        backgroundColor: ['#10B981', '#1677FF', '#6941C6', '#F59E0B', '#0A2E5A']
                    }]
                },
                options: {
                    responsive: true,
                    maintainAspectRatio: false,
                    plugins: {
                        legend: { position: 'bottom' },
                        datalabels: {
                            color: '#FFFFFF',
                            font: { weight: 'bold', size: 11 },
                            formatter: (v, ctx) => {
                                const sum = ctx.dataset.data.reduce((a, b) => a + b, 0);
                                return sum && v ? `${((v / sum) * 100).toFixed(1)}%` : '';
                            }
                        }
                    }
                }
            });

            const tbody = document.getElementById('planifiesTableBody');
            tbody.innerHTML = planData.length === 0
                ? `<tr><td colspan="6" class="text-center text-muted py-4">Aucun arrêt planifié enregistré.</td></tr>`
                : planData.sort((a, b) => b.date.localeCompare(a.date)).map(item => `
                    <tr>
                        <td>${item.date}</td>
                        <td><span class="badge ${item.line.toLowerCase().includes('khs') ? 'badge-khs' : 'badge-sidel'} px-2 py-1 rounded-pill">${item.line}</span></td>
                        <td class="fw-semibold">${item.machine}</td>
                        <td><span class="badge badge-planifie px-2 py-1 rounded-pill">${item.type}</span></td>
                        <td class="fw-bold">${item.cause}</td>
                        <td class="text-end fw-bold" style="color: var(--teal-planned);">${formatDuration(item.durationMin, false)}</td>
                    </tr>
                `).join('');
        }

        // =====================================================================
        // MISE À JOUR GLOBALE DE L'INTERFACE
        // =====================================================================
        function refreshAllViews() {
            document.querySelectorAll('.unit-label').forEach(el => {
                el.textContent = state.unit === 'hour' ? 'h' : 'min';
            });

            const monthSelect = document.getElementById('filterMonth');
            const monthText = monthSelect.options[monthSelect.selectedIndex]?.text || 'Toutes périodes';
            const rangeText = (state.dateFrom || state.dateTo)
                ? ` (${state.dateFrom || '...'} → ${state.dateTo || '...'})`
                : '';
            document.getElementById('activePeriodBadge').textContent = `Période : ${monthText}${rangeText}`;

            const filteredCount = getFilteredStoppages().length;
            document.getElementById('recordCountBadge').textContent = `${filteredCount} enregistrement(s) analysé(s)`;

            if (state.currentView === 'synthese') renderSyntheseView();
            if (state.currentView === 'internes') renderInternesView();
            if (state.currentView === 'hors-tirage') renderHorsTirageView();
            if (state.currentView === 'planifies') renderPlanifiesView();
        }

        // =====================================================================
        // FENÊTRE MODALE KPI : CHARGEMENT & CALCUL EN DIRECT
        // =====================================================================
        function loadModalValuesForMonth(monthKey) {
            const unit = document.getElementById('modalInputUnit').value;
            const factor = unit === 'hour' ? (1 / 60) : 1;
            const data = state.monthlyKpis[monthKey] || {
                L1: { repairTimeMin: 0, breakdowns: 0, runTimeMin: 0, correctiveMin: 0, preventiveMin: 0 },
                L2: { repairTimeMin: 0, breakdowns: 0, runTimeMin: 0, correctiveMin: 0, preventiveMin: 0 }
            };

            const fmt = (val) => unit === 'hour' ? Number(((Number(val) || 0) * factor).toFixed(2)) : (Number(val) || 0);

            document.getElementById('l1RepairTime').value = fmt(data.L1.repairTimeMin);
            document.getElementById('l1Breakdowns').value = Number(data.L1.breakdowns) || 0;
            document.getElementById('l1RunTime').value = fmt(data.L1.runTimeMin);
            document.getElementById('l1Corrective').value = fmt(data.L1.correctiveMin);
            document.getElementById('l1Preventive').value = fmt(data.L1.preventiveMin);

            document.getElementById('l2RepairTime').value = fmt(data.L2.repairTimeMin);
            document.getElementById('l2Breakdowns').value = Number(data.L2.breakdowns) || 0;
            document.getElementById('l2RunTime').value = fmt(data.L2.runTimeMin);
            document.getElementById('l2Corrective').value = fmt(data.L2.correctiveMin);
            document.getElementById('l2Preventive').value = fmt(data.L2.preventiveMin);

            document.querySelectorAll('.modal-unit-text').forEach(el => {
                el.textContent = unit === 'hour' ? 'h' : 'min';
            });

            updateModalLiveCalculations();
        }

        function updateModalLiveCalculations() {
            const unit = document.getElementById('modalInputUnit').value;
            const suffix = unit === 'hour' ? 'h' : 'min';

            const calcOne = (prefix, cap) => {
                const repair = Number(document.getElementById(`${prefix}RepairTime`).value) || 0;
                const breakdowns = Number(document.getElementById(`${prefix}Breakdowns`).value) || 0;
                const runTime = Number(document.getElementById(`${prefix}RunTime`).value) || 0;
                const corrective = Number(document.getElementById(`${prefix}Corrective`).value) || 0;
                const preventive = Number(document.getElementById(`${prefix}Preventive`).value) || 0;

                const mttr = breakdowns > 0 ? repair / breakdowns : 0;
                const mtbf = breakdowns > 0 ? runTime / breakdowns : 0;
                const failRate = runTime > 0 ? breakdowns / runTime : 0;
                const avail = (mttr + mtbf) > 0 ? (mtbf / (mttr + mtbf)) * 100 : 0;
                const corrRate = (corrective + preventive) > 0 ? (corrective / (corrective + preventive)) * 100 : 0;

                document.getElementById(`prev${cap}Mttr`).textContent = `${mttr.toFixed(2)} ${suffix}`;
                document.getElementById(`prev${cap}Mtbf`).textContent = `${mtbf.toFixed(2)} ${suffix}`;
                document.getElementById(`prev${cap}FailRate`).textContent = `${failRate.toFixed(4)} /${suffix}`;
                document.getElementById(`prev${cap}Avail`).textContent = `${avail.toFixed(1)} %`;

                const corrEl = document.getElementById(`prev${cap}Corr`);
                corrEl.textContent = corrRate > 25 ? `${corrRate.toFixed(1)} % (taux > 25%)` : `${corrRate.toFixed(1)} %`;
                corrEl.style.color = corrRate > 25 ? '#DC2626' : 'var(--navy-deep)';
            };

            calcOne('l1', 'L1');
            calcOne('l2', 'L2');
        }

        // =====================================================================
        // LECTURE ET IMPORT DU FICHIER EXCEL (.xlsx, .xls, .csv)
        // =====================================================================
        function handleExcelImport(file) {
            const reader = new FileReader();
            reader.onload = function(e) {
                try {
                    const data = new Uint8Array(e.target.result);
                    const workbook = XLSX.read(data, { type: 'array' });
                    const firstSheetName = workbook.SheetNames[0];
                    const worksheet = workbook.Sheets[firstSheetName];
                    const rows = XLSX.utils.sheet_to_json(worksheet, { defval: '' });

                    if (!rows || rows.length === 0) {
                        showToast('Le fichier Excel est vide.');
                        return;
                    }

                    const parsed = [];
                    const detectedMonths = new Set();

                    rows.forEach(row => {
                        const keys = Object.keys(row);
                        const getCol = (exactOrPartial) => {
                            const found = keys.find(k => k.toUpperCase().trim() === exactOrPartial.toUpperCase())
                                || keys.find(k => k.toUpperCase().trim().includes(exactOrPartial.toUpperCase()));
                            return found ? row[found] : '';
                        };

                        let rawDate = getCol('DATE');
                        let formattedDate = '2026-12-01';
                        if (typeof rawDate === 'number') {
                            const d = XLSX.SSF.parse_date_code(rawDate);
                            if (d) {
                                formattedDate = `${d.y}-${String(d.m).padStart(2, '0')}-${String(d.d).padStart(2, '0')}`;
                            }
                        } else if (rawDate) {
                            const str = String(rawDate).trim();
                            if (str.includes('/')) {
                                const parts = str.split('/');
                                if (parts.length === 3) {
                                    formattedDate = parts[2].length === 4
                                        ? `${parts[2]}-${parts[1].padStart(2, '0')}-${parts[0].padStart(2, '0')}`
                                        : str;
                                }
                            } else {
                                formattedDate = str.slice(0, 10);
                            }
                        }

                        const line = String(getCol('LIGNE') || 'Sidel').trim();
                        // Normalisation automatique de la machine :
                        // - "etiquiteuse", "ETIQUITEUSE", "etiquteuse" -> "Étiqueteuse"
                        // - "souffleuse", "SOUFFLEUSE", "SB014" ,-> "Souffleuse (SB014)"
                        const machine = normalizeMachineName(getCol('MACHINE'));
                        const durationMin = parseFloat(String(getCol('DUREE_MIN') || 0).replace(',', '.')) || 0;
                        const type = normalizeStopType(getCol('TYPE_ARRET'));
                        const cause = String(getCol('CAUSE_ARRET') || 'Non spécifiée').trim();

                        if (durationMin > 0) {
                            parsed.push({ date: formattedDate, line, machine, durationMin, type, cause });
                            if (formattedDate.length >= 7) {
                                detectedMonths.add(formattedDate.slice(0, 7));
                            }
                        }
                    });

                    if (parsed.length === 0) {
                        showToast('Aucune donnée valide trouvée. Vérifiez les colonnes : DATE, LIGNE, MACHINE, DUREE_MIN, TYPE_ARRET, CAUSE_ARRET.');
                        return;
                    }

                    state.stoppages = parsed;
                    if (detectedMonths.size > 0) {
                        const latest = Array.from(detectedMonths).sort().reverse()[0];
                        state.monthFilter = latest;
                        document.getElementById('filterMonth').value = latest;
                    }

                    const sourceInfo = `Fichier : ${file.name} (${parsed.length} lignes)`;
                    document.getElementById('sidebarDataSourceInfo').textContent = sourceInfo;

                    // Sauvegarde automatique des données importées dans localStorage
                    saveDataToStorage(sourceInfo);

                    refreshAllViews();
                    showToast(`Import réussi et enregistré : ${parsed.length} ligne(s) chargée(s).`);
                } catch (err) {
                    console.error(err);
                    showToast('Erreur lors de la lecture du fichier Excel.');
                }
            };
            reader.readAsArrayBuffer(file);
        }

        // Génère et télécharge un fichier modèle Excel avec des exemples de types d'arrêts
        function downloadExcelTemplate() {
            const templateRows = [
                {
                    'DATE': '2026-12-02',
                    'LIGNE': 'Sidel',
                    'MACHINE': 'Souffleuse',
                    'DUREE_MIN': 45,
                    'TYPE_ARRET': 'Panne machine',
                    'CAUSE_ARRET': 'Défaut vérin four'
                },
                {
                    'DATE': '2026-12-02',
                    'LIGNE': 'Sidel',
                    'MACHINE': 'SB014',
                    'DUREE_MIN': 30,
                    'TYPE_ARRET': 'Panne machine',
                    'CAUSE_ARRET': 'Capteur moule'
                },
                {
                    'DATE': '2026-12-02',
                    'LIGNE': 'Sidel',
                    'MACHINE': 'ETIQUITEUSE',
                    'DUREE_MIN': 20,
                    'TYPE_ARRET': 'Panne machine',
                    'CAUSE_ARRET': 'Défaut rouleau colle'
                },
                {
                    'DATE': '2026-12-03',
                    'LIGNE': 'KHS',
                    'MACHINE': 'Soutireuse',
                    'DUREE_MIN': 90,
                    'TYPE_ARRET': 'Arrêt planifié',
                    'CAUSE_ARRET': 'Nettoyage CIP'
                }
            ];

            const ws = XLSX.utils.json_to_sheet(templateRows);
            const wb = XLSX.utils.book_new();
            XLSX.utils.book_append_sheet(wb, ws, 'Donnees');
            XLSX.writeFile(wb, 'Modele_Safia_Ksiba.xlsx');
            showToast('Modèle Excel téléchargé.');
        }

        // Vide toutes les données en mémoire et supprime la sauvegarde localStorage
        function clearAllData() {
            state.stoppages = [];
            state.monthlyKpis = {};
            state.dateFrom = '';
            state.dateTo = '';
            document.getElementById('filterDateFrom').value = '';
            document.getElementById('filterDateTo').value = '';
            document.getElementById('sidebarDataSourceInfo').textContent = 'Aucune donnée chargée (0 enregistrement)';

            localStorage.removeItem(STORAGE_KEYS.MONTHLY_KPIS);
            localStorage.removeItem(STORAGE_KEYS.STOPPAGES);
            localStorage.removeItem(STORAGE_KEYS.SOURCE_LABEL);

            refreshAllViews();
            showToast('Toutes les données et sauvegardes ont été vidées.');
        }

        // =====================================================================
        // DÉMARRAGE DE L'APPLICATION AU CHARGEMENT DE LA PAGE
        // =====================================================================
        document.addEventListener('DOMContentLoaded', () => {
            // 1. Charger les données déjà enregistrées lors d'une visite précédente
            loadDataFromStorage();

            // 2. Brancher les clics sur les boutons du menu latéral gauche
            document.querySelectorAll('.sidebar-link').forEach(btn => {
                btn.addEventListener('click', () => switchView(btn.dataset.view));
            });

            // 3. Gestion du menu sur écran mobile
            document.getElementById('mobileMenuBtn').addEventListener('click', () => {
                document.getElementById('sidebar').classList.add('open');
                document.getElementById('sidebarOverlay').classList.add('show');
            });
            document.getElementById('sidebarOverlay').addEventListener('click', () => {
                document.getElementById('sidebar').classList.remove('open');
                document.getElementById('sidebarOverlay').classList.remove('show');
            });

            // 4. Écouteurs d'événements sur la barre de filtres
            document.getElementById('filterLine').addEventListener('change', (e) => {
                state.lineFilter = e.target.value;
                refreshAllViews();
            });

            document.getElementById('filterMonth').addEventListener('change', (e) => {
                state.monthFilter = e.target.value;
                state.dateFrom = '';
                state.dateTo = '';
                document.getElementById('filterDateFrom').value = '';
                document.getElementById('filterDateTo').value = '';
                refreshAllViews();
            });

            document.getElementById('filterDateFrom').addEventListener('change', (e) => {
                state.dateFrom = e.target.value;
                refreshAllViews();
            });

            document.getElementById('filterDateTo').addEventListener('change', (e) => {
                state.dateTo = e.target.value;
                refreshAllViews();
            });

            document.querySelectorAll('input[name="timeUnit"]').forEach(radio => {
                radio.addEventListener('change', (e) => {
                    state.unit = e.target.value;
                    refreshAllViews();
                });
            });

            document.getElementById('resetFiltersBtn').addEventListener('click', () => {
                state.dateFrom = '';
                state.dateTo = '';
                document.getElementById('filterDateFrom').value = '';
                document.getElementById('filterDateTo').value = '';
                refreshAllViews();
            });

            // 5. Recherche en direct dans le tableau des pannes machines
            document.getElementById('searchInternesInput').addEventListener('input', () => {
                const pannesData = getFilteredStoppages().filter(d => isParetoMachineBreakdown(d.type));
                renderInternesTable(pannesData);
            });

            // 6. Ouverture et gestion de la fenêtre de saisie des KPIs
            document.getElementById('openKpiModalBtn').addEventListener('click', () => {
                const targetMonth = getSelectedMonthForKpis();
                const modalSelect = document.getElementById('modalMonthSelect');
                if ([...modalSelect.options].some(o => o.value === targetMonth)) {
                    modalSelect.value = targetMonth;
                }
                document.getElementById('modalInputUnit').value = state.unit;
                loadModalValuesForMonth(modalSelect.value);
            });

            document.getElementById('modalMonthSelect').addEventListener('change', (e) => {
                loadModalValuesForMonth(e.target.value);
            });

            document.getElementById('modalInputUnit').addEventListener('change', () => {
                loadModalValuesForMonth(document.getElementById('modalMonthSelect').value);
            });

            document.querySelectorAll('.kpi-input').forEach(input => {
                input.addEventListener('input', updateModalLiveCalculations);
            });

            // 7. Bouton "Enregistrer" de la fenêtre KPI : sauvegarde définitive dans localStorage
            document.getElementById('saveKpisBtn').addEventListener('click', () => {
                const selectedMonth = document.getElementById('modalMonthSelect').value;
                const unit = document.getElementById('modalInputUnit').value;
                const toMin = (val) => unit === 'hour' ? (Number(val) || 0) * 60 : (Number(val) || 0);

                state.monthlyKpis[selectedMonth] = {
                    L1: {
                        repairTimeMin: toMin(document.getElementById('l1RepairTime').value),
                        breakdowns: Number(document.getElementById('l1Breakdowns').value) || 0,
                        runTimeMin: toMin(document.getElementById('l1RunTime').value),
                        correctiveMin: toMin(document.getElementById('l1Corrective').value),
                        preventiveMin: toMin(document.getElementById('l1Preventive').value),
                        _saved: true
                    },
                    L2: {
                        repairTimeMin: toMin(document.getElementById('l2RepairTime').value),
                        breakdowns: Number(document.getElementById('l2Breakdowns').value) || 0,
                        runTimeMin: toMin(document.getElementById('l2RunTime').value),
                        correctiveMin: toMin(document.getElementById('l2Corrective').value),
                        preventiveMin: toMin(document.getElementById('l2Preventive').value),
                        _saved: true
                    }
                };

                // Enregistre dans la mémoire persistante du navigateur
                saveDataToStorage();

                state.monthFilter = selectedMonth;
                document.getElementById('filterMonth').value = selectedMonth;

                const modalInstance = bootstrap.Modal.getInstance(document.getElementById('kpiModal'));
                if (modalInstance) modalInstance.hide();

                refreshAllViews();
                showToast(`KPIs enregistrés et sauvegardés pour ${selectedMonth}.`);
            });

            // 8. Boutons Import Excel, Modèle et Réinitialisation
            document.getElementById('triggerExcelBtn').addEventListener('click', () => {
                document.getElementById('excelFileInput').click();
            });
            document.getElementById('excelFileInput').addEventListener('change', (e) => {
                if (e.target.files && e.target.files[0]) {
                    handleExcelImport(e.target.files[0]);
                    e.target.value = '';
                }
            });
            document.getElementById('downloadTemplateBtn').addEventListener('click', downloadExcelTemplate);
            document.getElementById('clearAllDataBtn').addEventListener('click', clearAllData);

            // 9. Affichage initial du tableau de bord
            refreshAllViews();
        });
    </script>
</body>
</html>
