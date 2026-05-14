# Uniklinik Köln, Neurologie, Arbeitsgruppe Altern und Demenz unter der Leitung von Prof. Dr. Özgür Onur
# R-Skript zur automatisierten Auswertung der neuropsychologischen Testung (türkische Version, TRAKULA)
# Erzeugt: (1) Excel-Befundtabelle im ORBIS-Format  (2) Befundtext (.txt)
#
# Pakete: openxlsx, eq5d
# Aufruf: TRAKULA(id = "LM10011955_13052026")
#         TRAKULA()            # verarbeitet letzten Eintrag in der CSV

library(openxlsx)
library(eq5d)
#ÄNDERN bei wd: V:/Neurologie/Spezialsprechstunden/Gedächtnisssprechstunde/ZfG_NPT_Datenauswertung/NPT

TRAKULA <- function(
    id       = "last",
    wd       = "~/AG Altern und Demenz/Türkische Sprechstunde",
    filename = "ZFGNEURO_CERAD_FCSRT_VLMT_ausgewertet.csv",
    template = "ZFGNEURO_TRAKULA_ORBIS_template.xlsx") {
  
  setwd(wd)
  
  # ── 1. DATEN LADEN ──────────────────────────────────────────────────────────
  
  data <- read.csv(filename, sep = ";", dec = ".")
  data[data == "*"] <- NA
  data[data == ""] <- NA
  
  if (id == "last") {
    id <- as.character(data$Idnr[nrow(data)])
    cat(paste("Kein ID angegeben – letzter Datensatz wird verarbeitet, ID:", id, "\n"))
  } else {
    cat(paste("Verarbeite ID:", id, "\n"))
  }
  
  # Numerische Konvertierung aller relevanten Spalten
  num_cols <- c("Alter", "Ausbildung", "Geschlecht",
                "TRAK_konFig", "TRAK_absFig", "TRAK_Laby", "TRAK_PAss",
                "TRAK_FigLeg", "TRAK_Gesi",   "TRAK_KonErk", "TRAK_ObjSym",
                "MMS", "GDS", "FAQ", "ADCS_MCI_ADL", "ZBI", "QDRS",
                "EQ5D5L_Proxy_VAS",      "EQ5D5L_Proxy_Mobilitaet",
                "EQ5D5L_Proxy_Hygiene",  "EQ5D5L_Proxy_Alltag",
                "EQ5D5L_Proxy_Schmerzen","EQ5D5L_Proxy_Angst")
  for (col in num_cols) {
    if (col %in% colnames(data))
      data[[col]] <- suppressWarnings(as.numeric(as.character(data[[col]])))
  }
  
  pat <- data[data$Idnr == id, ]
  if (nrow(pat) == 0) stop(paste("Keine Daten fuer ID:", id))
  
  alter      <- pat$Alter
  ausbildung <- pat$Ausbildung
  geschlecht <- pat$Geschlecht            # 0 = maennlich, 1 = weiblich
  version_kol <- toupper(trimws(as.character(pat$TRAK_KoL)))  # "L" oder "K"
  lv          <- !is.na(ausbildung) && ausbildung >= 5        # TRUE = LV-Normtabelle
  
  # ── 2. TP-UMRECHNUNG ────────────────────────────────────────────────────────
  # Auffaelligkeitskriterium: TP <= maxTP - 2
  
  if (lv) {
    # ===== Langversion-Normtabelle: Ausbildung >= 5 Jahre =====
    
    # TRAK_konFig: 0-1→0, 2-3→1, 4-5→2, 6-10→3  | maxTP=3
    rw <- pat$TRAK_konFig
    konFig_TP <- if (is.na(rw)) NA else if (rw <= 1) 0 else if (rw <= 3) 1 else if (rw <= 5) 2 else 3
    konFig_maxTP <- 3
    
    # TRAK_absFig: 0→0, 1→2, 2→3, 3-5→4  | maxTP=4
    rw <- pat$TRAK_absFig
    absFig_TP <- if (is.na(rw)) NA else if (rw == 0) 0 else if (rw == 1) 2 else if (rw == 2) 3 else 4
    absFig_maxTP <- 4
    
    # TRAK_Laby (Sekunden, kleiner=besser): >=69→0, 51-68→1, 33-50→2, 0-32→3  | maxTP=3
    rw <- pat$TRAK_Laby
    laby_TP <- if (is.na(rw)) NA else if (rw >= 69) 0 else if (rw >= 51) 1 else if (rw >= 33) 2 else 3
    laby_maxTP <- 3
    
    # TRAK_PAss: 0→0, 1→1, 2-3→2, 4→3, 5→4  | maxTP=4
    rw <- pat$TRAK_PAss
    PAss_TP <- if (is.na(rw)) NA else if (rw == 0) 0 else if (rw == 1) 1 else if (rw <= 3) 2 else if (rw == 4) 3 else 4
    PAss_maxTP <- 4
    
    # TRAK_FigLeg (Sekunden, kleiner=besser): >=157→0, 139-156→1, 122-138→2, 104-121→3, 86-103→4, 0-85→5  | maxTP=5
    rw <- pat$TRAK_FigLeg
    FigLeg_TP <- if (is.na(rw)) NA else if (rw >= 157) 0 else if (rw >= 139) 1 else if (rw >= 122) 2 else if (rw >= 104) 3 else if (rw >= 86) 4 else 5
    FigLeg_maxTP <- 5
    
    # TRAK_Gesi: 0→0, 1→2, 2→3  | maxTP=3
    rw <- pat$TRAK_Gesi
    Gesi_TP <- if (is.na(rw)) NA else if (rw == 0) 0 else if (rw == 1) 2 else 3
    Gesi_maxTP <- 3
    
    # TRAK_KonErk: 0-3→0, 4→2, 5→3  | maxTP=3
    rw <- pat$TRAK_KonErk
    KonErk_TP <- if (is.na(rw)) NA else if (rw <= 3) 0 else if (rw == 4) 2 else 3
    KonErk_maxTP <- 3
    
    # TRAK_ObjSym: 0-6→0, 7-9→1, 10-11→2, 12-14→3, 15-16→4, 17-35→5  | maxTP=5
    rw <- pat$TRAK_ObjSym
    ObjSym_TP <- if (is.na(rw)) NA else if (rw <= 6) 0 else if (rw <= 9) 1 else if (rw <= 11) 2 else if (rw <= 14) 3 else if (rw <= 16) 4 else 5
    ObjSym_maxTP <- 5
    
  } else {
    # ===== Kurzversion-Normtabelle: Ausbildung < 5 Jahre =====
    
    # TRAK_konFig: 0-2→0, 3→1, 4-5→2, 6-10→3  | maxTP=3
    rw <- pat$TRAK_konFig
    konFig_TP <- if (is.na(rw)) NA else if (rw <= 2) 0 else if (rw == 3) 1 else if (rw <= 5) 2 else 3
    konFig_maxTP <- 3
    
    # TRAK_absFig: 0→0, 1→2, 2→4, 3-5→5  | maxTP=5
    rw <- pat$TRAK_absFig
    absFig_TP <- if (is.na(rw)) NA else if (rw == 0) 0 else if (rw == 1) 2 else if (rw == 2) 4 else 5
    absFig_maxTP <- 5
    
    # Labyrinth nicht in Kurzversion
    laby_TP <- NA; laby_maxTP <- NA
    
    # TRAK_PAss: 0-1→0, 2→2, 3→4, 4-5→5  | maxTP=5
    rw <- pat$TRAK_PAss
    PAss_TP <- if (is.na(rw)) NA else if (rw <= 1) 0 else if (rw == 2) 2 else if (rw == 3) 4 else 5
    PAss_maxTP <- 5
    
    # TRAK_FigLeg: >=187→0, 166-186→1, 145-165→2, 125-144→3, 104-124→4, 83-103→5, 63-82→6, 0-62→7  | maxTP=7
    rw <- pat$TRAK_FigLeg
    FigLeg_TP <- if (is.na(rw)) NA else if (rw >= 187) 0 else if (rw >= 166) 1 else if (rw >= 145) 2 else if (rw >= 125) 3 else if (rw >= 104) 4 else if (rw >= 83) 5 else if (rw >= 63) 6 else 7
    FigLeg_maxTP <- 7
    
    # TRAK_Gesi: 0→0, 1→3, 2→6  | maxTP=6
    rw <- pat$TRAK_Gesi
    Gesi_TP <- if (is.na(rw)) NA else if (rw == 0) 0 else if (rw == 1) 3 else 6
    Gesi_maxTP <- 6
    
    # TRAK_KonErk: 0-3→0, 4→2, 5→4  | maxTP=4
    rw <- pat$TRAK_KonErk
    KonErk_TP <- if (is.na(rw)) NA else if (rw <= 3) 0 else if (rw == 4) 2 else 4
    KonErk_maxTP <- 4
    
    # Objekt-Symbol-Test nicht in Kurzversion
    ObjSym_TP <- NA; ObjSym_maxTP <- NA
  }
  
  # TPs in Datentabelle speichern
  data[data$Idnr == id, "TRAK_konFig_TP"] <- konFig_TP
  data[data$Idnr == id, "TRAK_absFig_TP"] <- absFig_TP
  data[data$Idnr == id, "TRAK_Laby_TP"]   <- laby_TP
  data[data$Idnr == id, "TRAK_PAss_TP"]   <- PAss_TP
  data[data$Idnr == id, "TRAK_FigLeg_TP"] <- FigLeg_TP
  data[data$Idnr == id, "TRAK_Gesi_TP"]   <- Gesi_TP
  data[data$Idnr == id, "TRAK_KonErk_TP"] <- KonErk_TP
  data[data$Idnr == id, "TRAK_ObjSym_TP"] <- ObjSym_TP
  
  # ── 3. GESAMTWERT & INTERPRETATIONEN ────────────────────────────────────────
  
  tp_alle     <- c(konFig_TP, absFig_TP, laby_TP, PAss_TP,
                   FigLeg_TP, Gesi_TP,   KonErk_TP, ObjSym_TP)
  TRAK_Gesamt <- if (all(is.na(tp_alle))) NA else sum(tp_alle, na.rm = TRUE)
  data[data$Idnr == id, "TRAK_Gesamt"] <- TRAK_Gesamt
  
  # Auffaelligkeit einzelner Aufgaben: TP <= maxTP - 2
  auff_flag <- function(tp, mx) {
    if (is.na(tp) || is.na(mx)) NA else tp <= (mx - 2)
  }
  konFig_auff <- auff_flag(konFig_TP, konFig_maxTP)
  absFig_auff <- auff_flag(absFig_TP, absFig_maxTP)
  laby_auff   <- auff_flag(laby_TP,   laby_maxTP)
  PAss_auff   <- auff_flag(PAss_TP,   PAss_maxTP)
  FigLeg_auff <- auff_flag(FigLeg_TP, FigLeg_maxTP)
  Gesi_auff   <- auff_flag(Gesi_TP,   Gesi_maxTP)
  KonErk_auff <- auff_flag(KonErk_TP, KonErk_maxTP)
  ObjSym_auff <- auff_flag(ObjSym_TP, ObjSym_maxTP)
  
  tp_interp <- function(a) if (is.na(a)) NA_character_ else if (a) "auffällig" else "unauffällig"
  konFig_interp <- tp_interp(konFig_auff)
  absFig_interp <- tp_interp(absFig_auff)
  laby_interp   <- tp_interp(laby_auff)
  PAss_interp   <- tp_interp(PAss_auff)
  FigLeg_interp <- tp_interp(FigLeg_auff)
  Gesi_interp   <- tp_interp(Gesi_auff)
  KonErk_interp <- tp_interp(KonErk_auff)
  ObjSym_interp <- tp_interp(ObjSym_auff)
  
  # Gesamtinterpretation TRAKULA
  if (is.na(TRAK_Gesamt)) {
    TRAK_Gesamt_orbis <- "keine Cutoffwerte"
    TRAK_Gesamt_text  <- "keine Cutoffwerte"
  } else if (lv) {
    # LV-Cutoffs: <65 Jahre: 27-30 unauffaellig | >=65 Jahre: 19-30 unauffaellig
    cutoff <- if (!is.na(alter) && alter < 65) 27 else 19
    if (TRAK_Gesamt >= cutoff) {
      TRAK_Gesamt_orbis <- "unauffällig"
      TRAK_Gesamt_text  <- "unauffällig"
    } else {
      TRAK_Gesamt_orbis <- "Verdacht auf kognitive Dysfunktion"
      TRAK_Gesamt_text  <- "auffällig"
    }
  } else {
    # KV-Cutoffs: <65 keine Cutoffwerte | >=65: 22-30 unauffaellig
    if (!is.na(alter) && alter < 65) {
      TRAK_Gesamt_orbis <- "keine Cutoffwerte"
      TRAK_Gesamt_text  <- "keine Cutoffwerte"
    } else if (TRAK_Gesamt >= 22) {
      TRAK_Gesamt_orbis <- "unauffällig"
      TRAK_Gesamt_text  <- "unauffällig"
    } else {
      TRAK_Gesamt_orbis <- "Verdacht auf kognitive Dysfunktion"
      TRAK_Gesamt_text  <- "auffällig"
    }
  }
  
  # MMST
  MMS <- pat$MMS
  if (!is.na(MMS)) {
    if      (MMS >= 28) { MMST_orbis <- "unauffällig"
    MMST_text  <- "unauffällig" }
    else if (MMS > 24)  { MMST_orbis <- "Hinweise auf leichte kognitive Beeinträchtigung"
    MMST_text  <- "vereinbar mit einer leichten kognitiven Beeinträchtigung" }
    else if (MMS > 17)  { MMST_orbis <- "Hinweise auf leichte Demenz"
    MMST_text  <- "vereinbar mit einer leichten Demenz" }
    else if (MMS > 9)   { MMST_orbis <- "Hinweise auf mittelgradige Demenz"
    MMST_text  <- "vereinbar mit einer mittelgradigen Demenz" }
    else                { MMST_orbis <- "Hinweise auf schwere Demenz"
    MMST_text  <- "vereinbar mit einer schweren Demenz" }
  } else { MMST_orbis <- ""; MMST_text <- "NICHT DURCHGEFUEHRT" }
  
  # GDS
  GDS <- pat$GDS
  if (!is.na(GDS)) {
    if      (GDS < 5)  { GDS_orbis <- "unauffällig"
    GDS_satz_neg <- "keine"; GDS_satz_grad <- "depressive" }
    else if (GDS <= 10){ GDS_orbis <- "leicht bis mäßig"
    GDS_satz_neg <- "";      GDS_satz_grad <- "leichte bis mäßige depressive" }
    else               { GDS_orbis <- "schwer"
    GDS_satz_neg <- "";      GDS_satz_grad <- "starke depressive" }
  } else { GDS_orbis <- ""; GDS_satz_neg <- "keine"; GDS_satz_grad <- "depressive" }
  
  # FAQ
  FAQ <- pat$FAQ
  if (!is.na(FAQ)) {
    FAQ_orbis    <- if (FAQ >= 9) "nicht selbstständig" else "selbstständig"
    FAQ_text_neg <- if (FAQ >= 9) "" else "kein"
  } else { FAQ_orbis <- ""; FAQ_text_neg <- "kein" }
  
  # ZBI
  ZBI <- pat$ZBI
  ZBI_orbis <- if (!is.na(ZBI)) {
    if      (ZBI <= 21) "unauffällig"
    else if (ZBI <= 40) "leicht bis mittel"
    else if (ZBI <= 60) "mittel bis schwer"
    else                "schwer"
  } else ""
  
  # QDRS
  QDRS <- pat$QDRS
  QDRS_orbis <- if (!is.na(QDRS)) {
    if      (QDRS <= 1.5)  "normal"
    else if (QDRS <= 6)    "MCI"
    else if (QDRS <= 12.5) "leichte Demenz"
    else if (QDRS <= 17.5) "mittlere Demenz"
    else                   "schwere Demenz"
  } else ""
  
  # EQ5D-5L-Proxy Index
  EQ5D_Proxy_Index <- if (!is.na(pat$EQ5D5L_Proxy_Mobilitaet)) {
    round(eq5d(
      scores  = c(MO = pat$EQ5D5L_Proxy_Mobilitaet,
                  SC = pat$EQ5D5L_Proxy_Hygiene,
                  UA = pat$EQ5D5L_Proxy_Alltag,
                  PD = pat$EQ5D5L_Proxy_Schmerzen,
                  AD = pat$EQ5D5L_Proxy_Angst),
      version = "5L", type = "VT", country = "Germany"), 2)
  } else NA
  
  # ── 4. ORBIS EXCEL BEFUELLEN ─────────────────────────────────────────────────
  # Spaltenreferenz im Template (openpyxl-Index 0 → openxlsx-Spalte 1):
  #   A=1, B=2, C=3, D=4, E=5, F=6, G=7, H=8, I=9
  #
  # Zeile 2  TRAKULA Screening:  E=Gesamtwert,  G=Interpretation
  # Zeile 3  MMST Screening:     E=RW/30,       G=Interpretation
  # Zeile 7  Konkrete Figuren:   E=RW, G=Interp, I=TP
  # Zeile 8  Abstrakte Figuren:  E=RW, G=Interp, I=TP
  # Zeile 9  Gesichter:          E=RW, G=Interp, I=TP
  # Zeile 11 Paar-Assoz.:        E=RW, G=Interp, I=TP
  # Zeile 13 Figuren Legen:      E=RW, G=Interp, I=TP
  # Zeile 14 Labyrinth:          E=RW, G=Interp, I=TP  (nur LV)
  # Zeile 15 Konzept-Erkennen:   E=RW, G=Interp, I=TP
  # Zeile 18 Objekt-Symbol:      E=RW, G=Interp, I=TP  (nur LV)
  # Zeile 20 GDS:                E=RW, H=Interpretation
  # Zeile 22 FAQ:                D=RW, H=Interpretation
  # Zeile 23 ADCS-MCI-ADL:       C=RW
  # Zeile 24 ZBI:                D=RW, H=Interpretation
  # Zeile 27 QDRS:               C=RW, H=Interpretation
  # Zeile 33 EQ5D Proxy VAS:     D=RW
  # Zeile 34 EQ5D Proxy Index:   D=Index-Wert
  
  wb <- loadWorkbook(template)
  sn <- getSheetNames(template)[1]
  
  wc <- function(r, c, v) {
    if (!is.na(v)) writeData(wb, sheet = sn, x = v, startRow = r, startCol = c)
  }
  
  wc(2, 5, if (!is.na(TRAK_Gesamt)) paste0(TRAK_Gesamt, "/30") else NA)
  wc(2, 7, TRAK_Gesamt_orbis)
  
  wc(3, 5, if (!is.na(MMS)) paste0(MMS, "/30") else NA)
  wc(3, 7, if (nchar(MMST_orbis) > 0) MMST_orbis else NA)
  
  wc(8,  5, pat$TRAK_konFig); wc(8,  7, konFig_TP); wc(8,  9, konFig_interp)
  wc(9,  5, pat$TRAK_absFig); wc(9,  7, absFig_TP); wc(9,  9, absFig_interp)
  wc(10,  5, pat$TRAK_Gesi);   wc(10,  7, Gesi_TP);   wc(10,  9, Gesi_interp)
  wc(12, 5, pat$TRAK_PAss);   wc(12, 7, PAss_TP);   wc(12, 9, PAss_interp)
  wc(15, 5, pat$TRAK_FigLeg); wc(15, 7, FigLeg_TP); wc(15, 9, FigLeg_interp)
  wc(16, 5, pat$TRAK_Laby);   wc(16, 7, laby_TP);   wc(16, 9, laby_interp)
  wc(17, 5, pat$TRAK_KonErk); wc(17, 7, KonErk_TP); wc(17, 9, KonErk_interp)
  wc(18, 5, pat$TRAK_ObjSym); wc(18, 7, ObjSym_TP); wc(18, 9, ObjSym_interp)
  
  wc(23, 5, GDS);  wc(23, 8, if (nchar(GDS_orbis) > 0) GDS_orbis else NA)
  wc(25, 4, FAQ);  wc(25, 8, if (nchar(FAQ_orbis) > 0) FAQ_orbis else NA)
  wc(26, 3, if (!is.na(pat$ADCS_MCI_ADL)) paste0(pat$ADCS_MCI_ADL, "/53") else NA)
  wc(27, 4, ZBI);  wc(27, 8, if (nchar(ZBI_orbis) > 0) ZBI_orbis else NA)
  wc(30, 3, QDRS); wc(30, 8, if (nchar(QDRS_orbis) > 0) QDRS_orbis else NA)
  wc(36, 4, pat$EQ5D5L_Proxy_VAS)
  wc(37, 4, EQ5D_Proxy_Index)
  
  outfile_xlsx <- paste0(id, "_TRAKULA_ORBIS_table.xlsx")
  saveWorkbook(wb, outfile_xlsx, overwrite = TRUE)
  cat(paste("ORBIS-Tabelle gespeichert:", file.path(wd, outfile_xlsx), "\n"))
  
  # ── 5. BEFUNDTEXT ERSTELLEN ──────────────────────────────────────────────────
  
  # Pronomen / Anrede
  if (!is.na(geschlecht) && geschlecht == 1) {
    anrede    <- "die Patientin"
    anrede_SA <- "Die Patientin"
    dem_art   <- "der Patientin"
    gesch_str <- "weiblich"
  } else {
    anrede    <- "der Patient"
    anrede_SA <- "Der Patient"
    dem_art   <- "dem Patienten"
    gesch_str <- "männlich"
  }
  
  version_lang <- if (version_kol == "K") "Kurzversion" else "Langversion"
  
  # Angewandte Testverfahren (dynamisch: nur Variablen != NA)
  tv <- c()
  if (!is.na(MMS))               tv <- c(tv, "\tMini-Mental Status-Test (MMST türk.)")
  tv <- c(tv, paste0("\tTranskulturelles Assessment kognitiver Funktionen (TRAKULA, ", version_lang, ")"))
  if (!is.na(GDS))               tv <- c(tv, "\tGeriatrische Depressionsskala (GDS türk.)")
  if (!is.na(FAQ))               tv <- c(tv, "\tFunctional Activities Questionnaire (FAQ türk.)")
  if (!is.na(QDRS))              tv <- c(tv, "\tQuick Dementia Rating Scale (QDRS)")
  if (!is.na(pat$ADCS_MCI_ADL)) tv <- c(tv, "\tAlzheimer's Disease Cooperative Study-Activities of Daily Living Scale for Mild Cognitive Impairment (ADCS-MCI-ADL)")
  if (!is.na(ZBI))               tv <- c(tv, "\tZarit Burden Interview (ZBI)")
  if (!is.na(pat$EQ5D5L_Proxy_Mobilitaet)) tv <- c(tv, "\tEuroQol 5 Dimensions 5 Levels Proxy (EQ5D-5L-Proxy)")
  tv_text <- paste(tv, collapse = "\n")
  
  # MMST-Satz
  mmst_satz <- if (!is.na(MMS)) {
    paste0("Die Ergebnisse des Screeningtests MMST waren ", MMST_text, " (", MMS, "/30 Punkte).")
  } else {
    "Die Ergebnisse des Screeningtests MMST wurden nicht erhoben."
  }
  
  # TRAKULA-Gesamtsatz (entfaellt bei KV & Alter < 65)
  kein_cutoff <- (!lv && !is.na(alter) && alter < 65)
  trak_gesamt_satz <- if (kein_cutoff) "" else {
    paste0("Das Gesamtergebnis des TRAKULA war ", TRAK_Gesamt_text,
           " (", TRAK_Gesamt, "/30 Punkte).")
  }
  
  # Auffaellige / unauffaellige Leistungen dynamisch zusammenstellen
  #
  # Sonderbehandlung figurales Kurzzeitgedaechtnis (fKZG):
  #   Alle fKZG auffaellig  → als Gruppe in die Auffaellig-Liste
  #   Alle fKZG unauffaellig → als Gruppe in die Unauffaellig-Liste
  #   Gemischt              → separater Satz zwischen Auffaellig- und Unauffaellig-Satz
  
  # fKZG-Subtests
  fkzg_def <- list(
    list(var="TRAK_konFig", auff=konFig_auff, name="Objektwiedererkennen konkrete Figuren"),
    list(var="TRAK_absFig", auff=absFig_auff, name="Objektwiedererkennen abstrakte Figuren"),
    list(var="TRAK_Gesi",   auff=Gesi_auff,   name="Gesichter-Wiedererkennen")
  )
  fkzg_erhoben    <- Filter(function(t) !is.na(pat[[t$var]]), fkzg_def)
  fkzg_auff_namen  <- sapply(Filter(function(t) isTRUE(t$auff),  fkzg_erhoben), function(t) t$name)
  fkzg_unauf_namen <- sapply(Filter(function(t) isFALSE(t$auff), fkzg_erhoben), function(t) t$name)
  fkzg_alle_namen  <- sapply(fkzg_erhoben, function(t) t$name)
  
  fkzg_alle_auff  <- length(fkzg_erhoben) > 0 && length(fkzg_auff_namen)  == length(fkzg_erhoben)
  fkzg_alle_unauf <- length(fkzg_erhoben) > 0 && length(fkzg_unauf_namen) == length(fkzg_erhoben)
  fkzg_gemischt   <- length(fkzg_erhoben) > 0 && !fkzg_alle_auff && !fkzg_alle_unauf
  
  fkzg_gruppe <- if (length(fkzg_alle_namen) > 0)
    paste0("figurales Kurzzeitgedächtnis (", paste(fkzg_alle_namen, collapse=", "), ")")
  else ""
  
  # Nicht-fKZG-Tests (Reihenfolge wie im Befundtext)
  nonfkzg_def <- list(
    list(var="TRAK_PAss",   auff=PAss_auff,
         label="verzögerter Abruf (Paar-Assoziationslernen)"),
    list(var="TRAK_FigLeg", auff=FigLeg_auff,
         label="visuo-perzeptive Leistungen (Figuren-Legen)"),
    list(var="TRAK_Laby",   auff=laby_auff,
         label="exekutive Funktionen (Labyrinth)"),              # nur LV (sonst NA)
    list(var="TRAK_KonErk", auff=KonErk_auff,
         label="Objektwissen (Konzept-Erkennen)"),
    list(var="TRAK_ObjSym", auff=ObjSym_auff,
         label="Verarbeitungsgeschwindigkeit und Aufmerksamkeit (Objekt-Symbol-Test)")  # nur LV
  )
  nonfkzg_auff_liste  <- c()
  nonfkzg_unauf_liste <- c()
  for (t in nonfkzg_def) {
    if (is.na(pat[[t$var]])) next
    if (isTRUE(t$auff))  nonfkzg_auff_liste  <- c(nonfkzg_auff_liste,  t$label)
    if (isFALSE(t$auff)) nonfkzg_unauf_liste <- c(nonfkzg_unauf_liste, t$label)
  }
  
  # Gesamtlisten und optionalen Gemischt-Satz aufbauen
  if (fkzg_alle_auff) {
    # Option 1: alle fKZG auffaellig → Gruppe in Auffaellig-Liste
    auffaellig_liste   <- c(fkzg_gruppe, nonfkzg_auff_liste)
    unauffaellig_liste <- nonfkzg_unauf_liste
    fkzg_gemischt_satz <- ""
  } else if (fkzg_alle_unauf) {
    # Option 2: alle fKZG unauffaellig → Gruppe in Unauffaellig-Liste
    auffaellig_liste   <- nonfkzg_auff_liste
    unauffaellig_liste <- c(fkzg_gruppe, nonfkzg_unauf_liste)
    fkzg_gemischt_satz <- ""
  } else if (fkzg_gemischt) {
    # Option 3: gemischte fKZG-Leistungen → separater Zwischensatz
    auffaellig_liste   <- nonfkzg_auff_liste
    unauffaellig_liste <- nonfkzg_unauf_liste
    fkzg_gemischt_satz <- paste0(
      "Im figuralen Kurzzeitgedächtnis zeigten sich abhängig vom Untertest sowohl auffällige (",
      paste(fkzg_auff_namen,  collapse=", "),
      ") als auch unauffällige Leistungen (",
      paste(fkzg_unauf_namen, collapse=", "), ").")
  } else {
    # Keine fKZG-Tests erhoben
    auffaellig_liste   <- nonfkzg_auff_liste
    unauffaellig_liste <- nonfkzg_unauf_liste
    fkzg_gemischt_satz <- ""
  }
  
  auff_str  <- if (length(auffaellig_liste) > 0)  paste(auffaellig_liste,  collapse=", ") else "keine"
  unauf_str <- if (length(unauffaellig_liste) > 0) paste(unauffaellig_liste, collapse=", ") else "keine"
  
  # TRAKULA-Satzblock (wird identisch in LV und KV verwendet)
  trak_satz <- paste0(
    "Im TRAKULA zeigten sich auffällige Leistungen in ", auff_str, ".",
    if (nchar(fkzg_gemischt_satz) > 0) paste0(" ", fkzg_gemischt_satz) else "",
    " Alle weiteren Leistungen (", unauf_str, ") zeigten sich unauffällig.",
    if (nchar(trak_gesamt_satz) > 0) paste0(" ", trak_gesamt_satz) else ""
  )
  
  # ADL-/Fragbogenwerte fuer den Befundtext
  adl_teile <- c()
  if (!is.na(FAQ))              adl_teile <- c(adl_teile, paste0("FAQ: ", FAQ))
  if (!is.na(pat$ADCS_MCI_ADL))adl_teile <- c(adl_teile, paste0("ADCS-MCI-ADL: ", pat$ADCS_MCI_ADL, "/53"))
  if (!is.na(EQ5D_Proxy_Index)) adl_teile <- c(adl_teile, paste0("EQ5D-5L-Proxy-Index: ", EQ5D_Proxy_Index, "/1"))
  adl_scores_str <- paste(adl_teile, collapse = ", ")
  
  # GDS-Satz
  gds_satz <- if (!is.na(GDS)) {
    if (GDS < 5) {
      paste0("Anhand des GDS-Fragebogens ergaben sich keine Hinweise auf eine depressive Symptomatik (GDS: ", GDS, ").")
    } else if (GDS <= 10) {
      paste0("Anhand des GDS-Fragebogens ergaben sich Hinweise auf eine leichte bis mäßige depressive Symptomatik (GDS: ", GDS, ").")
    } else {
      paste0("Anhand des GDS-Fragebogens ergaben sich Hinweise auf eine starke depressive Symptomatik (GDS: ", GDS, ").")
    }
  } else ""
  
  # ── Langversion-Befundtext ─────────────────────────────────────────────────
  if (version_kol == "L") {
    
    befundtext <- paste0(
      "Befund:
Untersuchungsdatum: ", pat$U_Datum, "
Muttersprache: Türkisch
Schulbildung: ", ausbildung, " Jahre (Abschluss)
Beruf: .... 
Gehör: keine Beeinträchtigungen (mit Hörgeräten) 
Sicht: keine Beeinträchtigungen (mit Brille)

Angewandte Testverfahren: 
", tv_text, "

Beurteilung:
Aufgrund unzureichender Deutschkenntnisse wurde die neuropsychologische Testung in der Muttersprache (Türkisch) ", dem_art, " durchgeführt. 
Während der Anamnese berichtete ", anrede, " von Gedächtnisverschlechterungen, Aufmerksamkeitsbeeinträchtigungen, Wortfindungsstörungen, exekutiven Problemen, Beeinträchtigungen visuell-räumlicher Funktionen, einer gedrückten Stimmung, Schlafstörungen. Die Beschwerden bestünden seit XXX und seien (nicht) progredient.
Motivation, Aufmerksamkeit und Verständnis waren zur Durchführung der neuropsychologischen Untersuchung ausreichend gegeben. In der Verhaltensbeobachtung fiel auf (...).
", anrede_SA, " zeigte sich zeitlich, örtlich, zur Person und Situation (un)vollständig orientiert. Autobiographische Fragen beantwortete ", anrede, " sicher/unsicher. ", mmst_satz, "
", trak_satz, "
Es bestand laut Fremdeinschätzung durch den/die Ehepartner/in ", FAQ_text_neg, " Hinweis auf Einschränkungen in der selbständigen Verrichtung der Aktivitäten des täglichen Lebens (", adl_scores_str, "). ", gds_satz, "

(HIER BEFUNDTABELLE EINFüGEN)

Beurteilung: Die verwendeten Testverfahren ergeben (keine) Hinweise auf (leichte/mittelgradige/schwergradige) mnestische und (keine) Hinweise auf (leichte/mittelgradige/schwergradige) kognitive Beeinträchtigungen. ",GDS_satz_neg," Hinweis auf depressive Symptomatik. ",FAQ_text_neg," Hinweis auf Einschränkungen in der selbstständigen Verrichtung der Aktivitäten des täglichen Lebens. (Im Vergleich zu einer Vortestung von xx/xx zeigt sich keine klinisch relevante Befundänderung/ eine substantielle Verschlechterung/ Verbesserung der mnestischen und/oder weiteren kognitiven Leistungsfähigkeit.)")
    
  } else {
    # ── Kurzversion-Befundtext ─────────────────────────────────────────────────
    
    befundtext <- paste0(
      "Befund:
Untersuchungsdatum: ", pat$U_Datum, "
Geschlecht: ", gesch_str, "
Muttersprache: Türkisch
Schulbildung: ", ausbildung, " Jahre (Abschluss)
Beruf: .... 
Gehör: keine Beeinträchtigungen (mit Hörgeräten) 
Sicht: keine Beeinträchtigungen (mit Brille)

Angewandte Testverfahren: 
", tv_text, "

Beurteilung:
Aufgrund unzureichender Deutschkenntnisse wurde die neuropsychologische Testung auf Türkisch mit ", dem_art, " durchgeführt. 
Anamnestisch berichtete ", anrede, " von Gedächtnisverschlechterungen, Aufmerksamkeitsbeeinträchtigungen, Wortfindungsstörungen, exekutiven Problemen, Beeinträchtigungen visuell-räumlicher Funktionen, einer gedrückten Stimmung und Schlafstörungen. Die Beschwerden bestünden seit XXX und seien (nicht) progredient.
Motivation, Aufmerksamkeit und Verständnis waren zur Durchführung der neuropsychologischen Untersuchung ausreichend gegeben. In der Verhaltensbeobachtung fiel auf (...).
", anrede_SA, " zeigte sich zeitlich, örtlich, zur Person und Situation (un)vollständig orientiert. Autobiographische Fragen beantwortete ", anrede, " (un)sicher. ", mmst_satz, "
", trak_satz,"
Es bestand laut Fremdeinschätzung durch den/die Ehepartner/in ", FAQ_text_neg, " Hinweis auf Einschränkungen in der selbständigen Verrichtung der Aktivitäten des täglichen Lebens (", adl_scores_str, "). ", gds_satz, "

(HIER BEFUNDTABELLE EINFüGEN)

Beurteilung: Die verwendeten Testverfahren ergeben (keine) Hinweise auf leichte/mittelgradige/schwergradige mnestische und Hinweise auf mittelgradige kognitive Beeinträchtigungen. ", GDS_satz_neg ," Hinweis auf depressive Symptomatik. ",FAQ_text_neg," Hinweis auf Einschränkungen in der selbstständigen Verrichtung der Aktivitäten des täglichen Lebens. (Im Vergleich zu einer Vortestung von xx/xx zeigt sich keine klinisch relevante Befundänderung/ eine substantielle Verschlechterung/ Verbesserung der mnestischen und/oder weiteren kognitiven Leistungsfähigkeit.)")
  }
  
  outfile_txt <- paste0(id, "_TRAKULA_befundtext.txt")
  con <- file(outfile_txt, open = "w", encoding = "UTF-8")
  writeLines(enc2utf8(befundtext), con)
  close(con)
  cat(paste("Befundtext gespeichert:", file.path(wd, outfile_txt), "\n"))
  
  # ── 6. CSV ZURUECKSCHREIBEN (TPs + Gesamtwert ergaenzt) ──────────────────────
  #write.table(data, file = filename, sep = ";", quote = TRUE, row.names = FALSE)
  
  cat("Fertig.\n")
}