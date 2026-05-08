SELECT vwLogAnalyse.[WT], vwLogAnalyse.[ZeitAufruf], vwLogAnalyse.[wo], vwLogAnalyse.[IDLogging], vwLogAnalyse.[aufruf], vwLogAnalyse.[Parameter], vwLogAnalyse.[Ergebniscode], vwLogAnalyse.[Meldung]
FROM vwLogAnalyse
ORDER BY vwLogAnalyse.[ZeitAufruf], vwLogAnalyse.[wo], vwLogAnalyse.[IDLogging];
