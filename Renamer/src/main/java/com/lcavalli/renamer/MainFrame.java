package com.lcavalli.renamer;

// Importiamo gli strumenti grafici delle librerie Swing e AWT
import javax.swing.*;
import java.awt.*;
import java.awt.event.ActionEvent;

// La classe MainFrame è figlia di JFrame (MainFrame extends JFrame)
public class MainFrame extends JFrame {

    // I vari componenti grafici che compongono la finestra del software
    private JTextField txtExcelPath;
    private JTextField txtFolderPath;
    private JTextField txtDestFolderPath; 
    private JTextArea txtLog;
    private JButton btnAvvia;

    // Costruttore che viene chiamato dal Main ( new MainFrame() )
    public MainFrame() {
        // Chiama il costruttore della superclasse per impostare il titolo della finestra
        super("Copiatore e Rinominatore File tramite Excel");
        // Viene avviato il metodo che disegna i vari componenti dell'interfaccia
        initUI();
    }

    // Metodo utilizzato per costruire l'Interfaccia Utente (UI)
    private void initUI() {
        // Permette di chiudere definitivamente il programma premendo la "X" in alto a destra
        setDefaultCloseOperation(JFrame.EXIT_ON_CLOSE);
        setSize(650, 500); // Dimensioni della finestra
        setLocationRelativeTo(null); // Centra la finestra sullo schermo
        // Divide la finestra in 5 zone principali (North, South, East, West, Center)
        setLayout(new BorderLayout(10, 10));

        // Zona dei campi di input organizzata con GridBagLayout per un perfetto allineamento
        JPanel pnlInput = new JPanel(new GridBagLayout());
        GridBagConstraints gbc = new GridBagConstraints();
        gbc.insets = new Insets(5, 5, 5, 5); // Spaziatura tra i campi
        gbc.fill = GridBagConstraints.HORIZONTAL;

        // RIGA 1: Selezione File Excel
        gbc.gridx = 0; gbc.gridy = 0; gbc.weightx = 0.0;
        pnlInput.add(new JLabel("File Excel:"), gbc);
        txtExcelPath = new JTextField(30);
        txtExcelPath.setEditable(false); // Il percorso può essere immesso solo tramite il pulsante "Sfoglia"
        gbc.gridx = 1; gbc.gridy = 0; gbc.weightx = 1.0;
        pnlInput.add(txtExcelPath, gbc);
        JButton btnSfogliaExcel = new JButton("Sfoglia...");
        // Quando si preme il bottone si esegue il metodo selezionaExcel()
        btnSfogliaExcel.addActionListener(e -> selezionaExcel());
        gbc.gridx = 2; gbc.gridy = 0; gbc.weightx = 0.0;
        pnlInput.add(btnSfogliaExcel, gbc);

        // RIGA 2: Selezione Cartella Origine
        gbc.gridx = 0; gbc.gridy = 1;
        pnlInput.add(new JLabel("Cartella Origine:"), gbc);
        txtFolderPath = new JTextField(30);
        txtFolderPath.setEditable(false);
        gbc.gridx = 1; gbc.gridy = 1; gbc.weightx = 1.0;
        pnlInput.add(txtFolderPath, gbc);
        JButton btnSfogliaCartella = new JButton("Sfoglia...");
        // Quando si preme il bottone si esegue il metodo selezionaCartella() dedicato alla sorgente
        btnSfogliaCartella.addActionListener(e -> selezionaCartella(txtFolderPath, "Seleziona la cartella con i file originali"));
        gbc.gridx = 2; gbc.gridy = 1; gbc.weightx = 0.0;
        pnlInput.add(btnSfogliaCartella, gbc);

        // RIGA 3: Selezione Cartella Destinazione 
        gbc.gridx = 0; gbc.gridy = 2;
        pnlInput.add(new JLabel("Destinazione:"), gbc);
        txtDestFolderPath = new JTextField(30);
        txtDestFolderPath.setEditable(false);
        gbc.gridx = 1; gbc.gridy = 2; gbc.weightx = 1.0;
        pnlInput.add(txtDestFolderPath, gbc);
        JButton btnSfogliaDest = new JButton("Sfoglia...");
        // Quando si preme il bottone si esegue il metodo selezionaCartella() dedicato alla destinazione
        btnSfogliaDest.addActionListener(e -> selezionaCartella(txtDestFolderPath, "Seleziona la cartella dove salvare i file copiati"));
        gbc.gridx = 2; gbc.gridy = 2; gbc.weightx = 0.0;
        pnlInput.add(btnSfogliaDest, gbc);
        
        // Aggiunge tutto ciò che è stato creato in precedenza nella zona Nord della finestra
        add(pnlInput, BorderLayout.NORTH);

        // Zona del Log testuale (Centro della finestra)
        txtLog = new JTextArea();
        txtLog.setEditable(false);
        txtLog.setFont(new Font("Monospaced", Font.PLAIN, 12)); // Font a larghezza fissa tipo terminale
        add(new JScrollPane(txtLog), BorderLayout.CENTER);

        // Zona inferiore: Bottone di avvio del processo
        btnAvvia = new JButton("Avvia Copia e Ridenominazione");
        btnAvvia.setFont(new Font("Arial", Font.BOLD, 14));
        btnAvvia.addActionListener(this::avviaProcesso);
        
        JPanel pnlBottom = new JPanel();
        pnlBottom.add(btnAvvia);
        add(pnlBottom, BorderLayout.SOUTH);
    }

    // Apre la finestra di dialogo di sistema per far scegliere il file Excel .xlsx all'utente
    private void selezionaExcel() {
        JFileChooser chooser = new JFileChooser();
        chooser.setDialogTitle("Seleziona il file Excel .xlsx");
        chooser.setFileFilter(new javax.swing.filechooser.FileNameExtensionFilter("File Excel (*.xlsx)", "xlsx"));
        if (chooser.showOpenDialog(this) == JFileChooser.APPROVE_OPTION) {
            txtExcelPath.setText(chooser.getSelectedFile().getAbsolutePath());
        }
    }

    // Metodo riutilizzabile sia per la cartella di origine che di destinazione.
    // Riceve in input in QUALE casella di testo scrivere il risultato e il titolo da mostrare nella finestra.
    private void selezionaCartella(JTextField targetField, String titolo) {
        JFileChooser chooser = new JFileChooser();
        chooser.setDialogTitle(titolo);
        chooser.setFileSelectionMode(JFileChooser.DIRECTORIES_ONLY);
        if (chooser.showOpenDialog(this) == JFileChooser.APPROVE_OPTION) {
            targetField.setText(chooser.getSelectedFile().getAbsolutePath());
        }
    }
    
    // Gestione della logica innescata alla pressione del bottone di avvio
    private void avviaProcesso(ActionEvent e) {
        // Lettura dei percorsi inseriti nelle caselle di testo
        String excelPath = txtExcelPath.getText();
        String folderPath = txtFolderPath.getText();
        String destFolderPath = txtDestFolderPath.getText();

        // Controllo di sicurezza: se anche solo un percorso non è stato scelto, il processo non parte
        if (excelPath.isEmpty() || folderPath.isEmpty() || destFolderPath.isEmpty()) {
            JOptionPane.showMessageDialog(this, "Selezionare tutti i percorsi richiesti prima di procedere.", "Campi Mancanti", JOptionPane.ERROR_MESSAGE);
            return;
        }

        // Disabilita il bottone per impedire all'utente di cliccarlo più volte a processo in corso
        btnAvvia.setEnabled(false);
        txtLog.setText(""); 

        // Si utilizza la classe SwingWorker per eseguire il lavoro pesante in background,
        // evitando così di bloccare o congelare l'interfaccia grafica principale (Event Dispatch Thread)
        SwingWorker<Void, String> worker = new SwingWorker<>() {
            
            // Operazioni eseguite in background (sotto il cofano)
            @Override
            protected Void doInBackground() throws Exception {
                FileRenamerEngine.eseguiRidenominazione(excelPath, folderPath, destFolderPath, messaggio -> publish(messaggio));
                return null;
            }

            // I messaggi ricevuti durante l'elaborazione vengono pubblicati nell'area di testo (JTextArea)
            @Override
            protected void process(java.util.List<String> chunks) {
                // Calcolo dell'ora esatta per il timestamp del log
                String oraCorrente = new java.text.SimpleDateFormat("HH:mm:ss").format(new java.util.Date());
                for (String linea : chunks) {
                    txtLog.append("[" + oraCorrente + "] " + linea + "\n");
                }
                // Autoscroll: sposta la barra di scorrimento automaticamente verso il basso
                txtLog.setCaretPosition(txtLog.getDocument().getLength());
            }

            // Metodo attivato automaticamente quando doInBackground termina l'esecuzione (o fallisce)
            @Override
            protected void done() {
                try {
                    // Chiama get() per intercettare eventuali eccezioni lanciate nel thread in background
                    get();                   
                    JOptionPane.showMessageDialog(MainFrame.this, "Tutte le azioni sono state elaborate a schermo!", "Processo Concluso", JOptionPane.INFORMATION_MESSAGE);
                } catch (Exception ex) {
                    // Cattura l'errore effettivo e mostra un pop-up di avviso
                    String msg = (ex.getCause() != null) ? ex.getCause().getMessage() : ex.getMessage();
                    txtLog.append("\n[INTERRUZIONE] Errore di sistema: " + msg + "\n");
                    JOptionPane.showMessageDialog(MainFrame.this, "Errore rilevato: " + msg, "Errore", JOptionPane.ERROR_MESSAGE);
                } finally {
                    // Indipendentemente dall'esito, il bottone viene nuovamente reso cliccabile
                    btnAvvia.setEnabled(true);
                }
            }
        };
        
        // Viene avviato lo SwingWorker
        worker.execute();
    }
}