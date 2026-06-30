package com.lcavalli.renamer;

// Importazione di librerie necessarie per leggere il file Excel
import org.dhatim.fastexcel.reader.Cell;
import org.dhatim.fastexcel.reader.ReadableWorkbook;
import org.dhatim.fastexcel.reader.Row;
import org.dhatim.fastexcel.reader.Sheet;

// Importazione di librerie standard per la gestione dei file
import java.io.File;
import java.io.FileInputStream;
import java.io.InputStream;
import java.nio.file.Files;
import java.nio.file.StandardCopyOption;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.HashSet;
import java.util.List;
import java.util.Map;
import java.util.Set;
import java.util.function.Consumer;
import java.util.stream.Stream;

public class FileRenamerEngine {
    
    // Metodo principale che esegue il processo di rinomina
    public static void eseguiRidenominazione(String excelPath, String folderPath, String destFolderPath, Consumer<String> logCallback) throws Exception {
        File cartellaOrigine = new File(folderPath);
        File cartellaDestinazione = new File(destFolderPath);
        
        // Controllo per verificare l'esistenza della cartella di origine e di destinazione
        if (!cartellaOrigine.exists() || !cartellaOrigine.isDirectory()) {
            logCallback.accept("ERRORE: La cartella di origine selezionata non è valida.");
            return;
        }
        
        // Se la cartella di destinazione non esiste, viene creata automaticamente
        if (!cartellaDestinazione.exists()) {
            cartellaDestinazione.mkdirs();
        }
        
        // Log di inizio processo
        logCallback.accept("--- INIZIO PROCESSO DI ELABORAZIONE ---");
        logCallback.accept("Cartella Origine: " + cartellaOrigine.getAbsolutePath());
        logCallback.accept("Cartella Destinazione: " + cartellaDestinazione.getAbsolutePath());
        logCallback.accept("File Excel: " + excelPath);

        // ==========================================
        // FASE 1: Estrazione dati da Excel (Senza filtri anti-duplicato)
        // ==========================================
        
        // Lista che conterrà le configurazioni delle pratiche estratte
        List<RigaPratica> listaPratiche = new ArrayList<>();
        
        // Uso del try-with-resources per aprire il file Excel evitando memory leak
        try (InputStream is = new FileInputStream(new File(excelPath));
             ReadableWorkbook workbook = new ReadableWorkbook(is)) {
            
            // Viene preso il primo foglio del file Excel
            Sheet sheet = workbook.getFirstSheet();
            // Tramite Stream leggiamo le righe del foglio 
            try (Stream<Row> rows = sheet.openStream()) {
                
                // Si salta la prima riga che corrisponde alle intestazioni delle colonne
                rows.skip(1).forEach(row -> {
                    // Controllo sulla riga per verificare che abbia almeno 3 colonne
                    if (row.getCellCount() >= 3) {
                        // Estrazione del testo per la colonna PTR (indice 1) e la colonna del nome (indice 2)
                        String ptrRaw = getTestoCella(row.getCell(1));
                        String nomeAttuale = getTestoCella(row.getCell(2));
                        
                        // Poiché Excel può formattare i numeri interi aggiungendo un ".0" alla fine, lo rimuoviamo
                        if (ptrRaw.endsWith(".0")) {
                            ptrRaw = ptrRaw.substring(0, ptrRaw.length() - 2);
                        }
                        
                        // Si controlla che i campi espressi non siano vuoti
                        if (!nomeAttuale.isEmpty() && !ptrRaw.isEmpty()) {
                            // MODIFICA CRUCIALE: Rimosso il Set di controllo. Adesso accettiamo tutte 
                            // le righe fornite dall'Excel, inclusi i duplicati intenzionali (es. doc_D e doc_E)
                            listaPratiche.add(new RigaPratica(ptrRaw, nomeAttuale));
                        }
                    }
                });
            }
        }

        logCallback.accept(">> Lista Excel: Caricate " + listaPratiche.size() + " configurazioni di pratica dall'Excel.");

        // ==========================================
        // FASE 2: Scansione del File System
        // ==========================================
        
        // Creazione di una lista che conterrà tutti i file fisici trovati nella sorgente
        List<File> tuttiIFileSorgente = new ArrayList<>();
        // Metodo ricorsivo per riempire la lista esplorando anche le sottocartelle
        trovaFileRicorsivo(cartellaOrigine, tuttiIFileSorgente, logCallback);
        logCallback.accept(">> Scansione Completata: " + tuttiIFileSorgente.size() + " file totali rilevati nel perimetro.");

        // ==========================================
        // FASE 3: Incrocio dati e Copia/Rinomina
        // ==========================================
        
        // Questa Mappa serve per contare quante volte è stato riscontrato un certo nome finale in scrittura
        Map<String, Integer> conteggioOmonimie = new HashMap<>();
        
        // MODIFICA CRUCIALE: Set per memorizzare i file fisici di origine già "consumati"
        Set<File> fileGiaElaborati = new HashSet<>();
        int fileCopiati = 0;

        logCallback.accept(">> Avvio confronto diretto (Nome + Estensione)...");
        // Iterazione su ogni riga estratta dall'Excel
        for (RigaPratica pratica : listaPratiche) {
            // Puliamo il nome cercato rimuovendo eventuali spazi iniziali o finali (trim)
            String nomeCercatoExcel = pratica.getNomeAttuale().trim();
            
            // Per ogni riga di Excel, si itera sui file fisici trovati sul disco
            for (File fileCorrente : tuttiIFileSorgente) {
                
                // MODIFICA CRUCIALE: Se questo specifico file su disco è già stato assegnato
                // a una riga precedente di Excel, lo saltiamo per evitare doppie conversioni dello stesso file
                if (fileGiaElaborati.contains(fileCorrente)) {
                    continue;
                }

                // Salta i file Excel stessi o i file temporanei di sistema (es. "~$") per evitare conflitti
                if (fileCorrente.getName().endsWith(".xlsx") || fileCorrente.getName().endsWith(".xls") || fileCorrente.getName().startsWith("~$")) {
                    continue;
                }

                // Confronto diretto (case-insensitive) tra il nome del file su disco e quello letto dall'Excel
                if (fileCorrente.getName().trim().equalsIgnoreCase(nomeCercatoExcel)) {
                    
                    // In caso di corrispondenza, separiamo il nome del file in "nome" ed "estensione"
                    String[] componentiExcel = dividiEstensione(nomeCercatoExcel);
                    String nomeExcelSenzaEstensione = componentiExcel[0];
                    String estensioneOriginale = componentiExcel[1];

                    // Costruiamo il pattern richiesto: PTR-XXXX_NomeFileOriginale
                    String nomeBaseNuovo = "PTR-" + pratica.getPtr() + "_" + nomeExcelSenzaEstensione;
                    // Sostituzione dei caratteri non validi per il file system con un underscore "_"
                    nomeBaseNuovo = nomeBaseNuovo.replaceAll("[\\\\/:*?\"<>|]", "_");

                    String nomeFinale;
                    // Si controlla quante volte nella mappa sia già stato registrato questo nuovo nome base
                    int counter = conteggioOmonimie.getOrDefault(nomeBaseNuovo.toLowerCase(), 0);
                    
                    // Se è la prima volta, si usa il nome base e si registra "1" nella mappa
                    if (counter == 0) {
                        nomeFinale = nomeBaseNuovo + estensioneOriginale;
                        conteggioOmonimie.put(nomeBaseNuovo.toLowerCase(), 1);
                    } else {
                        // Se il nome finale collide con uno già generato (es. secondo Attestato), aggiunge il suffisso progressivo
                        nomeFinale = nomeBaseNuovo + "_" + counter + estensioneOriginale;
                        conteggioOmonimie.put(nomeBaseNuovo.toLowerCase(), counter + 1);
                    }

                    // Si prepara l'oggetto File per la destinazione finale
                    File nuovoFile = new File(cartellaDestinazione, nomeFinale);
                    // Controllo di sicurezza nell'ipotesi remota in cui il file esista già fisicamente sul disco
                    int subCounter = counter;
                    while (nuovoFile.exists()) {
                        subCounter++;
                        nomeFinale = nomeBaseNuovo + "_" + subCounter + estensioneOriginale;
                        nuovoFile = new File(cartellaDestinazione, nomeFinale);
                        conteggioOmonimie.put(nomeBaseNuovo.toLowerCase(), subCounter + 1);
                    }

                    // Tentativo di copia fisica del file
                    try {
                        // Esegue la copia del file
                        Files.copy(fileCorrente.toPath(), nuovoFile.toPath(), StandardCopyOption.REPLACE_EXISTING);
                        logCallback.accept("   ==> [SUCCESSO] Copiato da [" + fileCorrente.getParent() + "]: " + fileCorrente.getName() + " -> " + nuovoFile.getName());
                        fileCopiati++;
                        
                        // MODIFICA CRUCIALE:
                        fileGiaElaborati.add(fileCorrente); // 1. Segna questo file sul disco come "occupato"
                        break;                              // 2. Interrompe la ricerca per questa riga Excel e passa istantaneamente alla prossima
                        
                    } catch (Exception ex) {
                        // Gestione di eventuali eccezioni (es. permessi del file system negati o spazio insufficiente)
                        logCallback.accept("   ==> [ERRORE] Impossibile copiare [" + fileCorrente.getName() + "]: " + ex.getMessage());
                    }
                }
            }
        }

        // Log di chiusura del processo
        logCallback.accept("--- FINE PROCESSO ---");
        logCallback.accept("Totale file copiati e rinominati nella finestra: " + fileCopiati);
    }
    
    // Esplorazione ricorsiva della cartella principale e delle sottocartelle
    private static void trovaFileRicorsivo(File directory, List<File> listaRisultati, Consumer<String> logCallback) {
        File[] fileEIncartamenti = directory.listFiles();
        if (fileEIncartamenti != null) {
            for (File elemento : fileEIncartamenti) {
                if (elemento.isFile()) {
                    listaRisultati.add(elemento);
                } else if (elemento.isDirectory()) {
                    logCallback.accept("    └─ Analisi sotto-cartella: ./" + elemento.getName());
                    trovaFileRicorsivo(elemento, listaRisultati, logCallback);
                }
            }
        }
    }
    
    // Metodo per estrarre il testo da una cella di Excel in modo sicuro
    private static String getTestoCella(Cell cell) {
        return cell != null && cell.getRawValue() != null ? cell.getText().trim() : "";
    }
    
    // Metodo per separare il nome del file dalla sua estensione
    private static String[] dividiEstensione(String nomeFile) {
        int targetIdx = nomeFile.lastIndexOf('.');
        if (targetIdx == -1) {
            return new String[]{nomeFile, ""};
        }
        return new String[]{nomeFile.substring(0, targetIdx), nomeFile.substring(targetIdx)};
    }
}

class RigaPratica {
    private final String ptr;
    private final String nomeAttuale;
    
    public RigaPratica(String ptr, String nomeAttuale) {
        this.ptr = ptr;
        this.nomeAttuale = nomeAttuale;
    }
    
    public String getPtr() { return ptr; }
    public String getNomeAttuale() { return nomeAttuale; }
}