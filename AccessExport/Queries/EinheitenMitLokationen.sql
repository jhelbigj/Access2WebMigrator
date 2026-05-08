SELECT Anlagen.IDAnl, Anlagen.MeLo, Anschlussobjekt.LokationMaStRNr, Anschlussobjekt.NAPMaStRNr, TechnAnlagen.EinheitMastrNummer
FROM Anschlussobjekt INNER JOIN ((Anlagen INNER JOIN TechnAnlagen ON Anlagen.IDAnl = TechnAnlagen.IDAnl) INNER JOIN Verbrauchsstellen ON Anlagen.IDVS = Verbrauchsstellen.IDVS) ON Anschlussobjekt.IDAO = Verbrauchsstellen.IDAO
WHERE (((Anschlussobjekt.LokationMaStRNr) Is Not Null) AND ((TechnAnlagen.EinheitMastrNummer) Is Not Null));
