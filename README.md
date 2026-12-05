pdf_extract.py - estrae da un PDF testo, tabelle, immagini e grafici (grafici -> CSV).

Uso:
    python pdf_extract.py documento.pdf -o output --pages 1-5,8
    python pdf_extract.py documento.pdf --calib calib.json   # calibrazione assi (opzionale)

calib.json:
    grafici vettoriali (nome del CSV senza .csv): valori agli estremi della cornice degli assi
        {"p7_g2": {"y": [0, 100], "x": [0.001, 1], "xlog": true}}     # y: [basso, alto]; x: [sinistra, destra]
    grafici raster (nome immagine): due punti noti per asse, in pixel
        {"p3_i1.png": {"y": [[250, 0], [50, 10]], "x": [[40, 0], [300, 5]]}}

Dipendenze: pip install pymupdf pdfplumber numpy pillow

Output (cartella -o):
    testo.md                     testo pagina per pagina
    tabelle/pN_tK.csv            tabelle vere e proprie
    immagini/pN_iK.png           immagini incorporate
    grafici/pN_gK.csv            grafici vettoriali (barre / linee) -> tabella
    grafici/pN_iK_raster.csv     grafici raster digitalizzati (colori -> serie)
    riepilogo.json               cosa e' stato trovato e avvertenze
I CSV usano ';' come separatore e UTF-8 con BOM (si aprono bene in Excel italiano).
