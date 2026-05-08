SELECT Anschlussobjekt.IDAO, [AO-doppelt].AOPLZ, [AO-doppelt].AOOrt, [AO-doppelt].AOStraße, [AO-doppelt].AOHausNr, [AO-doppelt].Anzahl, Anschlussobjekt.Bilanzierungsgebiet, Anschlussobjekt.vNB, Anschlussobjekt.Adresse
FROM [AO-doppelt] INNER JOIN Anschlussobjekt ON ([AO-doppelt].AOHausNr = Anschlussobjekt.AOHausNr) AND ([AO-doppelt].AOStraße = Anschlussobjekt.AOStraße) AND ([AO-doppelt].AOPLZ = Anschlussobjekt.AOPLZ)
WHERE ((([AO-doppelt].Anzahl)>1));
