Attribute VB_Name = "basEnumsUndTypes"
' Module     : basEnumsUndTypes
' Description:
' Procedures :
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

Public gPGP As gtypParamsGPSuche
Public Const gcstrNull As String = "NULL"
Public gNbp As gtypNBPIdentifikation

'    strSQL = strSQL & "@EinheitMastrNummer = N'" & Me.einh ',                           -- nvarchar(50)
'    @netzbetreiberpruefungId = 0,                        -- int
'    @BemerkungEinheit = N'',                             -- nvarchar(250)
'    @BemerkungMarktakteur = N'',                         -- nvarchar(250)
'    @Inbetriebnahmedatum = N'',                          -- nvarchar(10)
'    @DatumEndgueltigeStilllegung = N'',                  -- nvarchar(10)
'    @Land = N'',                                         -- nvarchar(50)
'    @Postleitzahl = N'',                                 -- nvarchar(10)
'    @Ort = N'',                                          -- nvarchar(50)
'    @Strasse = N'',                                      -- nvarchar(50)
'    @FlurFlurstuecknummern = N'',                        -- nvarchar(50)
'    @Bruttoleistung = NULL,                              -- decimal(12, 3)
'    @zugeordneteWirkleistungWechselrichter = NULL,       -- decimal(12, 3)
'    @FernsteuerbarkeitNb = NULL,                         -- bit
'    @EegInbetriebnahmedatum = N'',                       -- nvarchar(10)
'    @InstallierteLeistung = NULL,                        -- decimal(12, 3)
'    @AnlagenschluesselEeg = NULL,                        -- decimal(12, 3)
'    @Leistungsbegrenzung = 0,                            -- int
'    @AnzahlModule = 0,                                   -- smallint
'    @Lage = N'',                                         -- nvarchar(50)
'    @Hersteller = N'',                                   -- nvarchar(50)
'    @NutzbareSpeicherkapazitaet = NULL,                  -- decimal(12, 3)
'    @Energietraeger = N'',                               -- nvarchar(50)
'    @Biomasseart = N'',                                  -- nvarchar(50)
'    @AdresseAOEinzelfelderGleich = NULL,                 -- bit
'    @AdresseGPEinzelfelderGleich = NULL,                 -- bit
'    @AnlagenschluesselEegGleich = NULL,                  -- bit
'    @AnzahlModuleGleich = NULL,                          -- bit
'    @AußerbetriebnahmedatumGleich = NULL,                -- bit
'    @BruttoleistungGleich = NULL,                        -- bit
'    @EegInbetriebnahmedatumGleich = NULL,                -- bit
'    @FernsteuerbarkeitNbGleich = NULL,                   -- bit
'    @Hoechstbemessungsleistung = NULL,                   -- bit
'    @InbetriebnahmedatumGleich = NULL,                   -- bit
'    @InselbetriebsfaehigkeitKorrektur = NULL,            -- bit
'    @InstallierteLeistungGleich = NULL,                  -- bit
'    @LagePVGleich = NULL,                                -- bit
'    @LeistungsbegrenzungGleich = NULL,                   -- bit
'    @MieterstromZugeordnetKV = NULL,                     -- bit
'    @SchwarzstartfaehigkeitKorrektur = NULL,             -- bit
'    @ZugeordneteWirkleistungWechselrichterGleich = NULL, -- bit
'    @DatumDesBetreiberwechsels = N'',                    -- nvarchar(10)
'    @DatumDesBetreiberwechselsSpecified = NULL,          -- bit
'    @DatumDesBetreiberwechselsZuPruefen = NULL,          -- bit
'    @DatumDesBetreiberwechselsZuPruefenSpecified = NULL  -- bit

Public Type StatusInternNBP
    netzbetreiberpruefungId As Long
    IDStatusInternNBP As Integer
    StatusInternNBP As String
    von As String
    bis As String
    Aktiv As Byte
End Type

Public Type KorrekturVorschlagEinheit
    EinheitMastrNummer As String
    netzbetreiberpruefungId As Long
    netzbetreiberpruefungTicketId As Long
    BemerkungEinheit As String
    Inbetriebnahmedatum As String
    DatumEndgueltigeStilllegung As String
    Land As String
    Bundesland As String
    Postleitzahl As String
    Ort As String
    Strasse As String
    Hausnummer As String
    FlurFlurstuecknummern As String
    Bruttoleistung As String
    zugeordneteWirkleistungWechselrichter As String
    FernsteuerbarkeitNb As Byte
    EegInbetriebnahmedatum As String
    InstallierteLeistung As String
    AnlagenschluesselEeg As String
    Leistungsbegrenzung As String
    AnzahlModule As Long
    Lage As String
    HerstellerId As Integer
    NutzbareSpeicherkapazitaet As String
    Energietraeger As String
    Biomasseart As String
    DatumDesBetreiberwechsels As String
    AdresseAOEinzelfelderGleich As Byte
    AdresseGPEinzelfelderGleich As Byte
    AnlagenschluesselEegGleich As Byte
    AnzahlModuleGleich As Byte
    AußerbetriebnahmedatumGleich As Byte
    BruttoleistungGleich As Byte
    EegInbetriebnahmedatumGleich As Byte
    FernsteuerbarkeitNbGleich As Byte
    Hoechstbemessungsleistung As Byte
    InbetriebnahmedatumGleich As Byte
    InselbetriebsfaehigkeitKorrektur As Byte
    InstallierteLeistungGleich As Byte
    LagePVGleich As Byte
    LeistungsbegrenzungGleich As Byte
    MieterstromZugeordnetKV As Byte
    SchwarzstartfaehigkeitKorrektur As Byte
    ZugeordneteWirkleistungWechselrichterGleich As Byte
    DatumDesBetreiberwechselsGleich As Byte
    HerstellerWindGleich As Byte
    EinspeiseartGleich As Byte
    EinspeisungsartKV As String
End Type

Public Type KorrekturvorschlagAnlagenbetreiber
    netzbetreiberpruefungId As Long
    netzbetreiberpruefungTicketId As Long
    PersonenartGleich As Byte
    RechtsformGleich As Byte
    GPAdresseGleich As Byte
    RechtsformId As Long
    MarktakteurVornameGleich As Byte
    MarktakteurNachnameGleich As Byte
    MarktakteurFirmennameGleich As Byte
    Personenart As String
    Anrede As String
    AnredeZuPruefen As Byte
'    Rechtsform As String
    MarktakteurVorname As String
    MarktakteurNachname As String
    Firmenname As String
    PLZ As String
    OrtGP As String
    StrasseGP As String
    HausNrGP As String
    BemerkungAnlagenbetreiber As String
End Type

Public Type KlaerungErforderlich
    netzbetreiberpruefungTicketId As Long
    netzbetreiberpruefungId As Long
    letzteAenderung As String
    Beschreibung As String
    klaerungsGrund As String
    MastrNummerAndereEinheit As String
    MastrNummerAndererAnlagenbetreiber As String
End Type

Public Type FristVerlängerungAnlegen
    netzbetreiberpruefungTicketId As Long
    netzbetreiberpruefungId As Long
    Beschreibung As String
    FristverlaengerungsGrund As String
End Type

Public Enum klaerungsGrund
    BNetzaMussBeiKlaerungMitAnlagenbetreiberMitwirken = 1
    BNetzaMussBeiKlaerungMitNetzbetreiberMitwirken = 2
    EinheitExistiertNicht = 3
    FalscherBetreiber = 4
    EventuellesDuplikat = 5
End Enum

Public Enum OptionenDatenabruf
    Nachtlauf = 1
    AufrufeDirekt = 2
End Enum

Public Enum MaStRSteuerung
    aktive = 1
    SQLAbfrage = 2
    DirekteStatements = 3
End Enum

Public Enum geSetNetzbetreiberStatusSchalter
    Abgeschlossen = 1
    Klaerung = 2
    Datenkorrektur = 3
    NichtZustaendig = 4
End Enum

Public Type gtypNBPIdentifikation
    KriterienGespeichert As Boolean
    netzbetreiberpruefungId As Long
    EinheitMastrNummer As String
    TrefferAnlagenschluessel As Byte
    TrefferAdresse As Byte
    TrefferIdentNr As Byte
    TrefferIBDatumLeistung As Byte
    FilterNBPStatus As String
    FilterStatusEinheittyp As String
    FilterStatusInternNBP As Integer
    FilterStatusInternLokation As Integer
    AdresseFE As String
    AlleSpeicher As Byte
    FilterIBDatum As Byte
    InbetriebnahmedatumMin As String
    InbetriebnahmedatumMax As String
    FilterPruefungsstart As Byte
    PruefungsstartTerminMin As String
    PruefungsstartTerminMax As String
    FilterBruttoleistung As Byte
    BruttoleistungMin As Double
    BruttoleistungMax As Double
    Ort As String
    Sortierung As Byte
    FilterRegDatum As Byte
    RegistrierungsDatumMin As String
    RegistrierungsDatumMax As String
    FilterFristDatum As Byte
    FristDatumMin As String
    FristDatumMax As String
    klaerungsGrund As String
    Kategorie As String 'Task-263
    
End Type

Public Type gtypEDBSuche
    IDTA As Long
    EinheitMastrNummer As String
    AOStraße As String
    AOOrt As String
    AOPLZ As String
    Anlagenschluessel As String
    Vorname As String
    Nachname As String
    Ort As String 'aus GP
    Adresse As String
    IdentNr As Long 'gültige identifikationsnummer aus NBP enthält die IDTA
End Type

'SteuerungID Steuerung   ArtListe
'1   Einheiten freigegeben   NULL
'2   Katalogkategorien und Katalogwerte  NULL
'3   Lokationen freigegeben  NULL
'4   Marktakteure freigegeben    NULL
'5   Netzbetreiberpruefung Null
'6   Einheiten einzeln   1
'7   Anlagen einzeln 2
'8   Genehmigungen 3
'9   Korrekturvorschläge 4
'10  Marktakteure einzeln    5
'11  Lokationen einzeln  6
'12  Korrektur fehlerhafte Aufrufe Detaildaten   7
'13  Marktakteure aus NBP    8
'14  Hilfe zu GetEinheitenFreigegeben    NULL
'15  Hilfe zu GetEinheitenFreigegebenDatumAb NULL
'16  Hilfe zu GetKatalog NULL

Public Enum geAufrufe
    GetEinheitenFreigegeben = 1
    GetEinheitenFreigegebenDatumAb = 2
    GetKatalog = 3
    GetKorrekturVorschlag = 4
    GetListeNBP = 5
    GetListeNBPDatumAb = 6
    GetLokationenFreigegeben = 7
    GetLokationenFreigegebenDatumAb = 8
    GetMarktakteureFreigegeben = 9
    GetMarktakteureFreigegebenDatumAb = 10
    GetAnlage = 11
    GetEinheitenEinzeln = 12
    GetGenehmigung = 13
    GetLokationEinzeln = 14
    GetMarktakteurEinzeln = 15
    HilfeZuGetEinheitenFreigegeben = 16
    HilfeZuGetEinheitenFreigegebenDatumAb = 17
    HilfeZuGetKatalog = 18
End Enum

Public Enum geMaStRSteuerung
    KatalogkategorienUndKatalogwerte = 2
    Netzbetreiberpruefung = 5
    EinheitenFreigegeben = 1
    EinheitenEinzeln = 6
    AnlagenEinzeln = 7
    Genehmigungen = 8
    MarktakteureFreigegeben = 4
    MarktakteureEinzeln = 10
    LokationenFreigegeben = 3
    LokationenEinzeln = 11
    Korrekturvorschläge = 9
    KorrekturFehlerhafteAufrufeDetaildaten = 12
    MarktakteureNBP = 13
End Enum

Public Type gtypDVPflicht
    DVPflichtAlt As Byte
    DVPflichtTextAlt As String
    DVPflichtNeu As Byte
    DVPflichtTextNeu As String
End Type

Public Enum geStatusA
    Eingang_Neuantrag = 1
    leer_ohne_Funktion = 2
    Anmeldung_DV_liegt_vor = 3
    MaLo_mitgeteilt = 4
    erste_Einspeisung_erfolgt = 5
    leer_ohne_Funktion2 = 6
    In_Betrieb = 7
    Nicht_ausgeführt = 8
    Einspeisung_beendet = 9
    
    'Stati, die früher in Verwendung waren (heute nur noch in Altdaten):
    Eingang_Erweiterungsantrag = 20
    Weitergeleitet_an_Betrieb = 21
    Bearbeitet_vom_Betrieb = 22
    Kunde_benachrichtigt = 23
    Neu_in_Verhandlung = 24
End Enum

Public Type gtypParamsAnlagenAOBetreiberVSQuick
    Name1 As String
    Name2 As String
    Anlagenschluessel As String
    VerknuepfungMSStation As String
    IDAnl As Long
End Type

Public Type gtypRegionalstruktur
    LkrID As Long
    IDLand As Long
    REPLZ As String
    REOrt As String
End Type

Public Type gtypEnBWMailinfos
    IDAnl As Long
    IDVertrag As Long
    IDAuftrag As Long
    IDAuftragsart As Long
    Auftragsart As String 'benötigt bei Rücktransport
    IDRichtung As Long
    DatumAnEnBW As String
    Benutzer As String
    PfadVerzSSIS As String
    PfadVerzSSISArchiv As String
    PfadVerzImportExcel As String
    NameExceldatei As String 'Dateiname ohne Pfad
    NameExceldateiArchiv As String 'Dateiname ohne Pfad für Archiv
    Excelvorlage As String 'Name der Vorlage (xltx) MIT Pfad
    Exceldatei As String 'Vollst. Pfad + Dateianame
    ExceldateiArchiv As String 'Vollst. Pfad + Dateianame Archivdatei
    NameExceldateiFehlerhaft As String
    ExceldateiFehlerhaft As String
    IDEnBWTransfer As Integer 'neu 02/2018
    IDMesskonzept As Long
    Empfaenger As String
    Absender As String
    Subject As String
    Body As String
    MindestensEineImportdateiIstFehlerhaft As Boolean
    UniqueID As String
    Fehlermeldung As String 'bei Rückmeldungen
    AnzahlZaehler As Integer
End Type

Public Type gtypMailinfos
    Absender As String
    Empfaenger As String
    Subject As String
    Body As String
    Signatur As String
    Attachments As String
    Display As Boolean
    Cc As String
    Bcc As String
    HTMLBody As String
End Type

Public Type gtypParamsGPSuche
    modus As gePSuchmodus
    IDGP As Long
    Name1 As String
    GPNummer As String
End Type

Public Enum gePSuchmodus
    IDGP
    Name1_NichtLeer
    Name1_Leer
    GPNummer_NichtLeer
    GPNummer_Leer
End Enum

Public Type gtypAnlagenzusammenfassung
    IDAZ As Long
    IDTAZU As Long
    IDTA As Long
    GueltigAb As String
    GueltigBis As String
    Prio As Integer
    Energieart As String
End Type

Public Type gtypInfosSchnellsuche
    IDAO As Long
    AnlNr As String
    MeLo As String
    EEGAnlagenschluessel As String
    IDAnl As Long
    VerknuepfungMSStation As String
    IDPG As Long
    AnlBetreiber As String
    MaLoID As String
    AbLoID As String
    IDAO_Gefunden As Long
    IDAnl_Gefunden As Long
    IDTA_Gefunden As Long
    IDVS_Gefunden As Long
    IDGP As Long
    QMNUM As String
    EinheitMastrNummer As String
    EegMastrNummer As String
    LokationMaStRNummer As String
    TRID As String
    SRID As String
    ModusSuche As geSuchmodus
End Type

Public Enum geArtSapListen
    Fehlerliste
    AlleDaten
    AlleDatenInaktiv
End Enum

Public Enum geArtDatenuebernahme
    Neues_AO_Anlegen = 1
    Neue_VS_Anlegen = 2
    Neue_Anlage_Anlegen = 3
    Daten_Aktualisieren = 4
End Enum

Public Type gtypSucheSapGP
    IDGP As Long
    Vorname As String
    Nachname As String
    PLZ As String
    Strasse As String
    Ort As String
    VornameTolerant As Boolean
    NachnameTolerant As Boolean
    PLZTolerant As Boolean
    StrasseTolerant As Boolean
    OrtTolerant As Boolean
End Type

Public Type gtypDateiinfos
    Dateiname As String
    Datum As Date
End Type

Public Type gtypInfosMesspreisprodukte
    Netzgebiet As String
    EEEG_KWKG As String
    Messung As String 'heißt in Excel-Sheet Abr.-Klasse
    MessSp As String
    Zaehlerart As String
End Type

Public Type gtypInfosMonatlichesReporting
    NameStoredProc As String
    DatAb As String
    DatBis As String
End Type

Public Type gtypAngabenEinspeiserErweiterung
    Aktionsabfrage As String
    AbfrageExtractRowCnt As String
End Type

Public Enum geSapImportart
    exp_connobj = 1
    exp_premises = 2
    exp_facility = 3
    exp_tech_facility = 4
    exp_partner = 5
    exp_contract = 6
    exp_inverter = 7
    exp_module = 8
End Enum

Public Type gtypErgebnisseSapAuswertung
    
    AnzDsEdbGegenTechnStamm As Integer
    AnzDsEdbGegenEinspeisercube As Integer
    AnzDsTechnStammGegenEdb As Integer
    AnzDsEinspeisercubeGegenEdb As Integer
    AnzNichtGefTechnStammGegenEdb As Integer
    AnzNichtGefEinspeisercubeGegenEdb As Integer
    AnzNichtGefEdbGegenTechnStamm As Integer
    AnzNichtGefEdbGegenEinspeisercube As Integer
    AnzGefEdbGegenTechnStamm As Integer
    AnzGefEdbGegenEinspeisercube As Integer
    AnzGefTechnStammGegenEdb As Integer
    AnzGefEinspeisercubeGegenEdb As Integer
    
    'Diverse Infos
    Stichtag As String
    von As String
    bis As String
    ISUDatei As String
    BWDatei As String
    
End Type

Public Type gtypBriefdaten
    IDAnl As Long
    BeantragteLeistung As Single
    Name1_Betreff As String
    Name2_Betreff As String
    Name1 As String
    Name2 As String
    Briefanrede As String
    Energieart As String
    Straße As String
    HausNr As String
    PLZ As String
    Ort As String
    PLZPostfach As String
    Postfach As String
    AOStraße As String
    AOHausNr As String
    AOPLZ As String
    AOOrt As String
    AOGemarkung As String
    AOFlurFlurstueck As String
    Textbausteine_N As String
    Textbausteine_T As String
    Registriernummer As String
    
    GPArt As geArtGP
    AOArt As geArtAO
    
    BriefArt As geArtBrief
    BriefArt_II As geArtBrief     'f. Version mit 2 Dokumenten
    Vorlagenpfad As String
    Vorlagenpfad_II As String
    
    Bestandsplan As Boolean
    
    'für Stromerzeugungsanlage (April '11)
    Referenznummer As String
    Anlagestandort As String
    Netzzugangsebene As String
    Messspannung As String
    Inbetriebnahme As String
    Leistung As String
    Trafoverluste As String
    Abrechnungsart As String
    AnlagenbetreiberName As String
    AnlagenbetreiberAnschrift_1 As String
    AnlagenbetreiberAnschrift_2 As String
    Kontoverbindung_1 As String
    Kontoverbindung_2 As String
    Kontoverbindung_3 As String
    Umsatzsteuerpflichtig As String
    
    IBAN As String
    BIC As String
    
    UStNummer As String
    AnmeldungBundesnetzagentur As String
    BNetzANummer As String
    
    EEGUmlage As String
    EEGStatus As String
    Batteriespeicher As String
    
    TelNr As String
    eMail As String
    
End Type

Public Enum geArtSapPfad
    Textfiles = 1
    TextfilesArchiv = 2
    TextfilesTestsystem = 3
End Enum

Public Enum geArtGP
    Straße = 1
    Postfach = 2
End Enum

Public Enum geArtAO
    AOStraße = 1
    AOGemarkung = 2
End Enum

Public Enum geArtBrief
    Eingangsbestaetigung = 1
    ZusageBis15KW = 2
    Brief_3 = 3
    Bestandserhebung = 4        'für die Version mit 1 Dokument
    AnschreibenBestandserhebung = 5 'f. Version mit 2 Dokumenten
    DatenblattBestandserhebung = 6 'f. Version mit 2 Dokumenten
End Enum

Public Enum geSuchmodus
    AOStrasse
    Standort
    BetreiberCombo
    BetreiberTB
    Anlagennummer
    IDAnlage
    QMNUM
    VerknuepfungMSStation
    EinheitMastrNummer
    EegMastrNummer
    LokationMaStRNummer
    EEGAnlagenschluessel
    MaLoID
    AbLoID
    MeLo
    'woanders als in Schnellsuche in Verwendung
    ISUNr
    AOGemarkung
    TRID
    SRID
End Enum

Public Enum geObjToDelete
    Anschlussobjekt
    Verbrauchsstelle
    Anlage
    Vertrag
    Vorgang
    Geschaeftspartner
    TechnAnlage
    Komponente
    Zertifikat
    Zaehler
    Direktvermarktung
    Anlagenzusammenfassung
    TechnAnlageAnlagenzusammenfassung
    MesspreisprodukteZuVertraegen
    ZusatzWind 'Task-342
End Enum

Public Type gtypDirektvermarktung
    IDDir As Long
    IDVertrag As Long
    IDMarktmodell As Integer
    IDFernsteuerbarkeit As Integer
    Lieferant As String
    Bilanzkreis As String
    Zusatzleistung As Double
    IdentLieferant As String
    Anteil As Integer
End Type

Public Enum geModusVerguetungskategorie
    NeuAnlegen = 1
    Bearbeiten = 2
End Enum

Public Enum geModusMesspreisprodukt
    NeuAnlegen = 1
    Austauschen = 2
End Enum

Public Enum geBriefvorlage
    Eingangsbestätigung = 1
    ZusageBis15KW = 2
    ZusageÜber15kW = 3
End Enum

Public Type gtypZahlenInterneQS
    AnzOhne_iB_Datum As Integer
    AnzOhne_vNnE As Integer
    AnzOhneAnlagenschluessel As Integer
    AnzOhneLeistung As Integer
    AnzOhneSpgEbene As Integer
    AnzOhneVkat As Integer
End Type

Public Enum geAnrede
    Familie = 1
    Herr = 2
    Frau = 3
    Eheleute = 4
    Divers = 5
    Erbengemeinschaft = 6
    AndereOrganisationMitPersonenbezug = 7
End Enum

'Task-342
Public Type gtypZusatzWind
    IDZW As Long
    IDVertrag As Long
    DatumAb As Date
    DatumBis As Date
    Gebotswert As Double
    Standortguete As Double
    Korrekturfaktor As Double
    ErmittelterAW As Double
End Type

