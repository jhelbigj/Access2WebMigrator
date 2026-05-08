SELECT BiLa1.ID, BiLa1.IDAO, Anschlussobjekt.AOPLZ, Anschlussobjekt.AOOrt, Anschlussobjekt.AOStraße, Anschlussobjekt.Bilanzierungsgebiet, Anschlussobjekt.vNB
FROM BiLa1 INNER JOIN Anschlussobjekt ON BiLa1.IDAO = Anschlussobjekt.IDAO;
