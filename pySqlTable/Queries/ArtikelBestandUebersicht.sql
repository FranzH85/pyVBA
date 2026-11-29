SELECT Artikel.ArtikelNr, Artikel.Bezeichnung, ArtikelLagerorte.Bestand, Lagerorte.SAP_Lagerort, Lagerorte.Bezeichnung, Lagerorte.Deck_Sektion, Lagerorte.Werk
FROM (Artikel INNER JOIN ArtikelLagerorte ON Artikel.ArtikelNr = ArtikelLagerorte.ArtikelNr) INNER JOIN Lagerorte ON ArtikelLagerorte.SAP_Lagerort = Lagerorte.SAP_Lagerort;
