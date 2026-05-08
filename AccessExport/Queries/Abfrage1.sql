SELECT Anlagen.IDAnl, Anlagen.IDEN, Anlagen.IDStatus, Anlagen.Inbetrieb_A, Anlagen.Ausserbetr_A
FROM Anlagen
WHERE (((Anlagen.IDStatus)=7) AND ((Anlagen.Ausserbetr_A) Is Not Null));
