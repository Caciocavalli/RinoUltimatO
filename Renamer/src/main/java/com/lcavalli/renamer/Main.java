package com.lcavalli.renamer;

// Importiamo le classi necessarie della libreria Swing per la gestione dell'interfaccia
import javax.swing.SwingUtilities;
import javax.swing.UIManager;

public class Main {
    
    // Metodo main: il punto di partenza assoluto dell'applicazione
    public static void main(String[] args) {
        try {
            // Imposta il "Look and Feel" nativo per fare in modo che la GUI si adatti
            // allo stile visivo del sistema operativo in uso (es. Windows, macOS, Linux)
            UIManager.setLookAndFeel(UIManager.getSystemLookAndFeelClassName());
        } catch (Exception e) {
            // In caso di errore (raro), il commento vuoto è accettabile: Swing caricherà il tema di default
        }
        
        // Avvio dell'interfaccia grafica in modalità thread-safe.
        // Tramite invokeLater inseriamo l'avvio nell'Event Dispatch Thread (EDT) di Swing,
        // garantendo che la finestra venga creata in modo sicuro e senza conflitti.
        SwingUtilities.invokeLater(() -> {
            // Creazione dell'istanza della finestra principale
            MainFrame finestra = new MainFrame();
            // Rendiamo la finestra visibile a schermo
            finestra.setVisible(true);
        });
    }
}