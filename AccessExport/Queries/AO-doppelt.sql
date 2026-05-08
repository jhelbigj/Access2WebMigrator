SELECT Anschlussobjekt.AOPLZ, Anschlussobjekt.AOOrt, Anschlussobjekt.AOStraße, Anschlussobjekt.AOHausNr, Count(Anschlussobjekt.[AOStraße]) AS Anzahl
FROM Anschlussobjekt
GROUP BY Anschlussobjekt.AOPLZ, Anschlussobjekt.AOOrt, Anschlussobjekt.AOStraße, Anschlussobjekt.AOHausNr
ORDER BY Count(Anschlussobjekt.[AOStraße]) DESC;
