SELECT NBP_Solar.netzbetreiberpruefungId AS Ausdr1, NBP_Solar.netzbetreiberpruefungTicketId AS Ausdr2, NBP_Solar.EinheitMastrNummer AS Ausdr3, DateSerial(Left([Inbetriebnahmedatum],4),Mid([Inbetriebnahmedatum],6,2),Mid([Inbetriebnahmedatum],9,2)) AS IBDAT, MaStR_Einheiten_Basis_InBetriebAktuell.EinheitMaStRNr AS Ausdr1
FROM NBP_Solar, MaStR_Einheiten_Basis_InBetriebAktuell
WHERE ((([MaStR_Einheiten_Basis_InBetriebAktuell].[EinheitMaStRNr])=[NBP_Solar].[EinheitMastrNummer]));
