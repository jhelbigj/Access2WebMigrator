SELECT BiLa2.IDAOok, BiLa2.BG, Anschlussobjekt.Bilanzierungsgebiet, Anschlussobjekt.vNB
FROM BiLa2 LEFT JOIN Anschlussobjekt ON BiLa2.IDAOok = Anschlussobjekt.IDAO;
