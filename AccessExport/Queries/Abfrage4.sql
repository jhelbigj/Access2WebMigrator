SELECT BiLa2.IDAO, BiLa2.Bilanzierungsgebiet, Anschlussobjekt.Bilanzierungsgebiet, Anschlussobjekt.vNB, Anschlussobjekt.AOOrt
FROM BiLa2 INNER JOIN Anschlussobjekt ON BiLa2.IDAO = Anschlussobjekt.IDAO;
