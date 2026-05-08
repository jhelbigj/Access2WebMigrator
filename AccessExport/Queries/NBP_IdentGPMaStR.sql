SELECT NBP_offen.netzbetreiberpruefungId AS Ausdr1, NBP_offen.netzbetreiberpruefungTicketId AS Ausdr2, NBP_offen.MastrNummer AS Ausdr1, dbo_Geschaeftspartner.IDGP AS Ausdr2, dbo_Geschaeftspartner.BetreiberMaStRNr AS Ausdr3
FROM dbo_Geschaeftspartner, NBP_offen
WHERE ((([dbo_Geschaeftspartner].[BetreiberMaStRNr])=[NBP_offen].[MastrNummer]));
