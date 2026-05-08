SELECT Tabelle1.IDAnlage, Anschlussobjekt.IDAO, Anschlussobjekt.Bilanzierungsgebiet
FROM ((Tabelle1 INNER JOIN Anlagen ON Tabelle1.IDAnlage = Anlagen.IDAnl) INNER JOIN Verbrauchsstellen ON Anlagen.IDVS = Verbrauchsstellen.IDVS) INNER JOIN Anschlussobjekt ON Verbrauchsstellen.IDAO = Anschlussobjekt.IDAO;
