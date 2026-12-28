package launchers;

import weighday.WeighDayWorkflow;

import javax.imageio.ImageIO;
import javax.swing.BorderFactory;
import javax.swing.Box;
import javax.swing.BoxLayout;
import javax.swing.ImageIcon;
import javax.swing.JButton;
import javax.swing.JFrame;
import javax.swing.JLabel;
import javax.swing.JOptionPane;
import javax.swing.JPanel;
import javax.swing.JProgressBar;
import javax.swing.JScrollPane;
import javax.swing.JSpinner;
import javax.swing.JTextArea;
import javax.swing.SpinnerDateModel;
import javax.swing.SwingUtilities;
import javax.swing.SwingWorker;
import javax.swing.UIManager;
import javax.swing.border.EmptyBorder;
import java.awt.BorderLayout;
import java.awt.Color;
import java.awt.Component;
import java.awt.Cursor;
import java.awt.Desktop;
import java.awt.Dimension;
import java.awt.Font;
import java.awt.Image;
import java.awt.Toolkit;
import java.awt.datatransfer.StringSelection;
import java.awt.event.WindowAdapter;
import java.awt.event.WindowEvent;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.io.PrintStream;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.StandardOpenOption;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.time.ZoneId;
import java.time.format.DateTimeFormatter;
import java.util.ArrayList;
import java.util.Date;
import java.util.List;
import java.util.logging.Level;
import java.util.logging.Logger;

/**
 * Simple, high-contrast desktop launcher for TCH volunteers.
 */
public final class TCHLauncher extends JFrame {
    private static final Color BG_COLOR = new Color(250, 247, 242);
    private static final Color CARD_COLOR = Color.WHITE;
    private static final Color PRIMARY_PURPLE = new Color(100, 62, 139);
    private static final Color PRIMARY_PURPLE_DARK = new Color(83, 49, 116);
    private static final Color SECONDARY_BG = new Color(235, 240, 242);
    private static final Color TEXT_DARK = new Color(38, 43, 48);
    private static final Color TEXT_MUTED = new Color(95, 104, 112);
    private static final Color BORDER_SOFT = new Color(218, 224, 228);

    private static final Font TITLE_FONT = new Font("Segoe UI", Font.BOLD, 24);
    private static final Font SUBTITLE_FONT = new Font("Segoe UI", Font.PLAIN, 15);
    private static final Font STATUS_FONT = new Font("Segoe UI", Font.BOLD, 15);
    private static final Font LOG_FONT = new Font("Segoe UI", Font.PLAIN, 14);

    private final List<JButton> actionButtons = new ArrayList<>();
    private final JLabel statusLabel = new JLabel("Ready! Choose a workbook below when you are done in Excel.");
    private final JProgressBar progressBar = new JProgressBar();
    private final JTextArea activityArea = new JTextArea(6, 40);
    private final StringBuilder backendLog = new StringBuilder();

    private Path workbooksFolder;
    private volatile boolean taskRunning = false;

    private static final Logger CDP_FINDER_LOGGER =
            Logger.getLogger("org.openqa.selenium.devtools.CdpVersionFinder");
    private static final Logger CHROMIUM_DRIVER_LOGGER =
            Logger.getLogger("org.openqa.selenium.chromium.ChromiumDriver");

    public static void main(String[] args) {
        CDP_FINDER_LOGGER.setLevel(Level.SEVERE);
        CHROMIUM_DRIVER_LOGGER.setLevel(Level.SEVERE);
        try {
            UIManager.setLookAndFeel(UIManager.getSystemLookAndFeelClassName());
        } catch (Exception ignored) {
            // Fall back to default Swing look and feel.
        }

        redirectLogsToFile();

        SwingUtilities.invokeLater(() -> {
            TCHLauncher launcher = new TCHLauncher();
            attachLiveConsoleStream(launcher);
            launcher.setVisible(true);
            launcher.initializeWorkspaceOnStartup();
        });
    }

    public TCHLauncher() {
        super("TCH Data Collection");
        setDefaultCloseOperation(JFrame.DO_NOTHING_ON_CLOSE);
        addWindowListener(new WindowAdapter() {
            @Override
            public void windowClosing(WindowEvent e) {
                if (taskRunning) {
                    JOptionPane.showMessageDialog(
                            TCHLauncher.this,
                            "An upload is currently running.\nPlease wait until it finishes before closing.",
                            "Upload In Progress",
                            JOptionPane.WARNING_MESSAGE);
                    return;
                }
                dispose();
                System.exit(0);
            }
        });

        Image appIcon = loadCatIcon();
        if (appIcon != null) {
            setIconImage(appIcon);
        }

        JPanel root = new JPanel(new BorderLayout(0, 16));
        root.setBackground(BG_COLOR);
        root.setBorder(new EmptyBorder(20, 24, 20, 24));
        setContentPane(root);

        root.add(buildHeader(appIcon), BorderLayout.NORTH);
        root.add(buildCenterPanel(), BorderLayout.CENTER);
        root.add(buildFooter(), BorderLayout.SOUTH);

        setMinimumSize(new Dimension(640, 720));
        setSize(680, 770);
        setLocationRelativeTo(null);
    }

    private JPanel buildHeader(Image appIcon) {
        JPanel header = new JPanel(new BorderLayout(16, 0));
        header.setOpaque(false);

        if (appIcon != null) {
            Image scaled = appIcon.getScaledInstance(72, 72, Image.SCALE_SMOOTH);
            JLabel iconLabel = new JLabel(new ImageIcon(scaled));
            header.add(iconLabel, BorderLayout.WEST);
        }

        JPanel textPanel = new JPanel();
        textPanel.setLayout(new BoxLayout(textPanel, BoxLayout.Y_AXIS));
        textPanel.setOpaque(false);

        JLabel title = new JLabel("TCH Data Collection");
        title.setFont(TITLE_FONT);
        title.setForeground(TEXT_DARK);

        JLabel step1 = new JLabel("1. Fill out & save your workbook in Excel, then close Excel.");
        step1.setFont(SUBTITLE_FONT);
        step1.setForeground(TEXT_MUTED);

        JLabel step2 = new JLabel("2. Click the matching button below to send it to iShelters.");
        step2.setFont(SUBTITLE_FONT);
        step2.setForeground(TEXT_MUTED);

        textPanel.add(title);
        textPanel.add(Box.createVerticalStrut(4));
        textPanel.add(step1);
        textPanel.add(step2);

        header.add(textPanel, BorderLayout.CENTER);
        return header;
    }

    private JPanel buildCenterPanel() {
        JPanel center = new JPanel();
        center.setLayout(new BoxLayout(center, BoxLayout.Y_AXIS));
        center.setOpaque(false);

        center.add(createWorkflowButton(
                "Run DC Workbook",
                "Sends DCWorkbook.xlsx (New intakes, medical, vaccinations, updates)",
                () -> startWorkflow(
                        "DC Workbook",
                        "This will upload DCWorkbook.xlsx to iShelters.",
                        () -> StandardShelterMaint.run(
                                workbooksFolder.resolve(DesktopWorkspace.DC_WORKBOOK).toFile()))));
        center.add(Box.createVerticalStrut(12));

        center.add(createWorkflowButton(
                "Run TNR Workbook",
                "Sends TNRWorkbook.xlsx (Colonies, TNR intakes, releases, medical)",
                () -> startWorkflow(
                        "TNR Workbook",
                        "This will upload TNRWorkbook.xlsx to iShelters.",
                        () -> TNRMaint.run(
                                workbooksFolder.resolve(DesktopWorkspace.TNR_WORKBOOK).toFile()))));
        center.add(Box.createVerticalStrut(12));

        center.add(createWorkflowButton(
                "Run Weigh Day",
                "Updates the Blue-Green-Q and Purple tabs in Weigh-Day.xlsx from iShelters",
                this::launchWeighDayWorkflow));
        center.add(Box.createVerticalStrut(12));

        center.add(createWorkflowButton(
                "Enter weigh day results to iShelters",
                "Copies new weights & flea treatments from Weigh-Day.xlsx into DCWorkbook.xlsx",
                this::launchMigrateWeighDayResults));
        center.add(Box.createVerticalStrut(18));

        center.add(buildStatusCard());
        return center;
    }

    private JPanel buildStatusCard() {
        JPanel card = new JPanel(new BorderLayout(0, 10));
        card.setBackground(CARD_COLOR);
        card.setBorder(BorderFactory.createCompoundBorder(
                BorderFactory.createLineBorder(BORDER_SOFT, 1, true),
                new EmptyBorder(14, 16, 14, 16)));
        card.setMaximumSize(new Dimension(Integer.MAX_VALUE, 240));
        card.setAlignmentX(Component.LEFT_ALIGNMENT);

        statusLabel.setFont(STATUS_FONT);
        statusLabel.setForeground(PRIMARY_PURPLE_DARK);

        progressBar.setIndeterminate(false);
        progressBar.setVisible(false);
        progressBar.setPreferredSize(new Dimension(100, 14));

        JPanel top = new JPanel(new BorderLayout(0, 8));
        top.setOpaque(false);
        top.add(statusLabel, BorderLayout.NORTH);
        top.add(progressBar, BorderLayout.SOUTH);

        activityArea.setEditable(false);
        activityArea.setLineWrap(true);
        activityArea.setWrapStyleWord(true);
        activityArea.setFont(LOG_FONT);
        activityArea.setForeground(TEXT_DARK);
        activityArea.setBackground(new Color(248, 250, 251));
        activityArea.setBorder(new EmptyBorder(8, 10, 8, 10));

        JScrollPane scroll = new JScrollPane(activityArea);
        scroll.setBorder(BorderFactory.createLineBorder(BORDER_SOFT, 1));

        card.add(top, BorderLayout.NORTH);
        card.add(scroll, BorderLayout.CENTER);
        return card;
    }

    private JPanel buildFooter() {
        JPanel footer = new JPanel(new BorderLayout(12, 0));
        footer.setOpaque(false);

        JButton openFolderBtn = createUtilityButton("Open Workbooks Folder");
        openFolderBtn.addActionListener(e -> openWorkbooksFolder());

        JButton resetBtn = createUtilityButton("Get Fresh Blank Workbook...");
        resetBtn.addActionListener(e -> promptResetWorkbook());

        JButton copyLogBtn = createUtilityButton("Copy Log");
        copyLogBtn.addActionListener(e -> copyLogToClipboard());

        JButton historyBtn = createUtilityButton("Weigh-Day History");
        historyBtn.addActionListener(e -> showWeighDayHistory());

        actionButtons.add(openFolderBtn);
        actionButtons.add(resetBtn);

        JPanel left = new JPanel();
        left.setOpaque(false);
        left.setLayout(new BoxLayout(left, BoxLayout.X_AXIS));
        left.add(openFolderBtn);
        left.add(Box.createHorizontalStrut(10));
        left.add(resetBtn);
        left.add(Box.createHorizontalStrut(10));
        left.add(copyLogBtn);
        left.add(Box.createHorizontalStrut(10));
        left.add(historyBtn);

        footer.add(left, BorderLayout.WEST);
        return footer;
    }

    private void showWeighDayHistory() {
        JTextArea area = new JTextArea(weighday.WeighDayHistoryStore.formatReadOnlySummary());
        area.setEditable(false);
        area.setFont(LOG_FONT);
        area.setBackground(new Color(248, 250, 251));
        area.setBorder(new EmptyBorder(8, 10, 8, 10));
        JScrollPane scroll = new JScrollPane(area);
        scroll.setPreferredSize(new Dimension(360, 200));
        JOptionPane.showMessageDialog(
                this,
                scroll,
                "Recorded Weigh Days (Read-Only)",
                JOptionPane.INFORMATION_MESSAGE);
    }

    private JButton createWorkflowButton(String title, String description, Runnable onClick) {
        JButton button = new JButton(
                "<html><div style='text-align:left;'>"
                        + "<span style='font-size:15pt;font-weight:bold;color:#FFFFFF;'>" + title + "</span><br/>"
                        + "<span style='font-size:10.5pt;color:#EAE2F3;'>" + description + "</span>"
                        + "</div></html>");
        button.setBackground(PRIMARY_PURPLE);
        button.setForeground(Color.WHITE);
        button.setFocusPainted(false);
        button.setBorder(new EmptyBorder(14, 18, 14, 18));
        button.setCursor(Cursor.getPredefinedCursor(Cursor.HAND_CURSOR));
        button.setAlignmentX(Component.LEFT_ALIGNMENT);
        button.setMaximumSize(new Dimension(Integer.MAX_VALUE, 76));
        button.setPreferredSize(new Dimension(560, 76));
        button.setHorizontalAlignment(JButton.LEFT);
        button.setOpaque(true);
        button.setBorderPainted(false);
        button.addActionListener(e -> onClick.run());
        actionButtons.add(button);
        return button;
    }

    private JButton createUtilityButton(String label) {
        JButton button = new JButton(label);
        button.setFont(new Font("Segoe UI", Font.BOLD, 13));
        button.setBackground(SECONDARY_BG);
        button.setForeground(TEXT_DARK);
        button.setFocusPainted(false);
        button.setBorder(BorderFactory.createCompoundBorder(
                BorderFactory.createLineBorder(BORDER_SOFT, 1, true),
                new EmptyBorder(8, 14, 8, 14)));
        button.setCursor(Cursor.getPredefinedCursor(Cursor.HAND_CURSOR));
        button.setOpaque(true);
        return button;
    }

    private void initializeWorkspaceOnStartup() {
        try {
            workbooksFolder = DesktopWorkspace.ensureWorkbooksInitialized();
            appendActivity("Workbooks folder ready on Desktop: " + workbooksFolder);
        } catch (IOException e) {
            appendActivity("Could not set up the Desktop workbooks folder: " + e.getMessage());
            JOptionPane.showMessageDialog(
                    this,
                    "Could not create the 'TCH Workbooks' folder on your Desktop.\n"
                            + "Details: " + e.getMessage(),
                    "Folder Setup Error",
                    JOptionPane.ERROR_MESSAGE);
        }
    }

    private void launchWeighDayWorkflow() {
        if (taskRunning) {
            return;
        }
        if (workbooksFolder == null) {
            initializeWorkspaceOnStartup();
            if (workbooksFolder == null) {
                return;
            }
        }

        LocalDate weighDay = promptForWeighDayDate();
        if (weighDay == null) {
            return;
        }

        Path weighDayPath = workbooksFolder.resolve(DesktopWorkspace.WEIGH_DAY_WORKBOOK);
        String formattedDate = weighDay.format(DateTimeFormatter.ofPattern("M/d/yyyy"));

        try {
            if (WeighDayWorkflow.isAlreadyBuiltForDate(weighDayPath, weighDay)) {
                if (LocalDate.now().isAfter(weighDay)) {
                    appendActivity("Weigh-Day.xlsx is already built for past weigh day "
                            + formattedDate + ". Skipping rebuild.");
                    Object[] options = {"Open Weigh-Day.xlsx", "Close"};
                    int openChoice = JOptionPane.showOptionDialog(
                            this,
                            "Weigh-Day.xlsx has already been built for " + formattedDate + ".\n\n"
                                    + "Because that weigh day has passed, it will not be rebuilt.\n"
                                    + "Would you like to open Weigh-Day.xlsx to view it?",
                            "Already Built for " + formattedDate,
                            JOptionPane.YES_NO_OPTION,
                            JOptionPane.INFORMATION_MESSAGE,
                            null,
                            options,
                            options[0]);
                    if (openChoice == JOptionPane.YES_OPTION && Desktop.isDesktopSupported()) {
                        Desktop.getDesktop().open(weighDayPath.toFile());
                    }
                    return;
                }

                Object[] options = {"Rebuild / Refresh", "Open to View", "Cancel"};
                int rebuildChoice = JOptionPane.showOptionDialog(
                        this,
                        "Weigh-Day.xlsx already has a column for " + formattedDate + ".\n\n"
                                + "Would you like to rebuild/refresh it with the latest iShelters data,\n"
                                + "or open Weigh-Day.xlsx just to view it?",
                        "Weigh-Day Already Built for " + formattedDate,
                        JOptionPane.YES_NO_CANCEL_OPTION,
                        JOptionPane.QUESTION_MESSAGE,
                        null,
                        options,
                        options[0]);
                if (rebuildChoice == JOptionPane.NO_OPTION) {
                    if (Desktop.isDesktopSupported()) {
                        Desktop.getDesktop().open(weighDayPath.toFile());
                    }
                    return;
                }
                if (rebuildChoice != JOptionPane.YES_OPTION) {
                    return;
                }
            }
        } catch (Exception ex) {
            ex.printStackTrace(System.err);
            String friendlyMessage = toFriendlyErrorMessage("Weigh Day", ex);
            appendActivity("Stopped: " + friendlyMessage.replace('\n', ' '));
            JOptionPane.showMessageDialog(
                    this,
                    friendlyMessage,
                    "Weigh Day Needs Attention",
                    JOptionPane.WARNING_MESSAGE);
            return;
        }

        startWorkflow(
                "Weigh Day",
                "This will build Weigh-Day.xlsx for " + formattedDate + ".",
                () -> WeighDayWorkflow.syncShelterRoster(weighDayPath, weighDay));
    }

    private LocalDate promptForWeighDayDate() {
        SpinnerDateModel model = new SpinnerDateModel();
        JSpinner dateSpinner = new JSpinner(model);
        JSpinner.DateEditor editor = new JSpinner.DateEditor(dateSpinner, "MM/dd/yyyy");
        dateSpinner.setEditor(editor);
        dateSpinner.setFont(new Font("Segoe UI", Font.PLAIN, 16));
        dateSpinner.setPreferredSize(new Dimension(160, 34));

        JPanel panel = new JPanel(new BorderLayout(0, 10));
        JLabel prompt = new JLabel("When is the next weigh-day? (MM/DD/YYYY)");
        prompt.setFont(SUBTITLE_FONT);
        panel.add(prompt, BorderLayout.NORTH);
        panel.add(dateSpinner, BorderLayout.CENTER);

        int result = JOptionPane.showConfirmDialog(
                this,
                panel,
                "Select Weigh-Day Date",
                JOptionPane.OK_CANCEL_OPTION,
                JOptionPane.QUESTION_MESSAGE);
        if (result != JOptionPane.OK_OPTION) {
            return null;
        }
        String rawText = editor.getTextField().getText();
        if (rawText != null && !rawText.trim().isEmpty()) {
            DateTimeFormatter flexible = DateTimeFormatter.ofPattern("[M/d/yyyy][M/d/yy]");
            try {
                LocalDate parsed = LocalDate.parse(rawText.trim(), flexible);
                if (parsed.getYear() < 100) {
                    parsed = parsed.withYear(2000 + parsed.getYear());
                }
                return parsed;
            } catch (java.time.format.DateTimeParseException ex) {
                JOptionPane.showMessageDialog(
                        this,
                        "Could not understand the date \"" + rawText.trim()
                                + "\".\nPlease enter a date like 01/30/2027 or 1/30/27.",
                        "Invalid Weigh-Day Date",
                        JOptionPane.WARNING_MESSAGE);
                return null;
            }
        }
        Date selected = (Date) dateSpinner.getValue();
        LocalDate fallback = selected.toInstant().atZone(ZoneId.systemDefault()).toLocalDate();
        if (fallback.getYear() < 100) {
            fallback = fallback.withYear(2000 + fallback.getYear());
        }
        return fallback;
    }

    private void launchMigrateWeighDayResults() {
        if (taskRunning) {
            return;
        }
        if (workbooksFolder == null) {
            initializeWorkspaceOnStartup();
            if (workbooksFolder == null) {
                return;
            }
        }

        int choice = JOptionPane.showConfirmDialog(
                this,
                "Ready to copy the latest weights and flea treatments from Weigh-Day.xlsx\n"
                        + "into DCWorkbook.xlsx?\n\n"
                        + "Please make sure both spreadsheets are saved and closed in Excel first.",
                "Confirm Copy Weigh-Day Results",
                JOptionPane.YES_NO_OPTION,
                JOptionPane.QUESTION_MESSAGE);
        if (choice != JOptionPane.YES_OPTION) {
            return;
        }

        Path weighDayPath = workbooksFolder.resolve(DesktopWorkspace.WEIGH_DAY_WORKBOOK);
        Path dcPath = workbooksFolder.resolve(DesktopWorkspace.DC_WORKBOOK);

        setRunningState(true, "Copying weigh-day results into DCWorkbook.xlsx…");
        appendActivity("Copying weights and flea treatments from Weigh-Day.xlsx to DCWorkbook.xlsx...");

        SwingWorker<WeighDayWorkflow.MigrationResult, Void> worker = new SwingWorker<>() {
            @Override
            protected WeighDayWorkflow.MigrationResult doInBackground() throws Exception {
                return WeighDayWorkflow.exportResultsToDCWorkbook(weighDayPath, dcPath);
            }

            @Override
            protected void done() {
                try {
                    WeighDayWorkflow.MigrationResult result = get();
                    String dateText = result.getWeighDayDate()
                            .format(DateTimeFormatter.ofPattern("M/d/yyyy"));
                    setRunningState(false, "Copied weigh-day results into DCWorkbook.xlsx.");
                    appendActivity("Copied " + result.getMedicalCheckUpCount()
                            + " weight(s) to Medical Check-Up and "
                            + result.getPrescriptionCount()
                            + " flea treatment(s) to Prescriptions for " + dateText + ".");
                    JOptionPane.showMessageDialog(
                            TCHLauncher.this,
                            "Done! Copied weigh-day results for " + dateText + " into DCWorkbook.xlsx:\n\n"
                                    + "• Medical Check-Up: " + result.getMedicalCheckUpCount() + " row(s)\n"
                                    + "• Prescriptions: " + result.getPrescriptionCount() + " row(s)\n\n"
                                    + "You can review DCWorkbook.xlsx in Excel or click 'Run DC Workbook' to send them to iShelters.",
                            "Results Copied to DCWorkbook",
                            JOptionPane.INFORMATION_MESSAGE);
                } catch (Exception ex) {
                    Throwable cause = ex.getCause() != null ? ex.getCause() : ex;
                    cause.printStackTrace(System.err);
                    String friendlyMessage = toFriendlyErrorMessage(
                            "Enter weigh day results to iShelters", cause);
                    setRunningState(false, "Copy stopped — see message.");
                    appendActivity("Stopped: " + friendlyMessage.replace('\n', ' '));
                    JOptionPane.showMessageDialog(
                            TCHLauncher.this,
                            friendlyMessage,
                            "Needs Attention",
                            JOptionPane.WARNING_MESSAGE);
                }
            }
        };
        worker.execute();
    }

    private void startWorkflow(String workflowName, String summary, ThrowingRunnable task) {
        if (taskRunning) {
            return;
        }
        if (workbooksFolder == null) {
            initializeWorkspaceOnStartup();
            if (workbooksFolder == null) {
                return;
            }
        }

        int choice = JOptionPane.showConfirmDialog(
                this,
                "Ready to run " + workflowName + "?\n\n"
                        + summary + "\n"
                        + "Please make sure you have saved and closed your spreadsheet in Excel first.",
                "Confirm " + workflowName,
                JOptionPane.YES_NO_OPTION,
                JOptionPane.QUESTION_MESSAGE);
        if (choice != JOptionPane.YES_OPTION) {
            return;
        }

        setRunningState(true, "Running " + workflowName + "… Please wait and do not close Chrome.");
        appendActivity("Starting " + workflowName + "...");
        appendActivity("Checking spreadsheet and opening Chrome...");

        SwingWorker<Void, String> worker = new SwingWorker<>() {
            @Override
            protected Void doInBackground() throws Exception {
                publish("Signing into iShelters and processing rows...");
                task.run();
                return null;
            }

            @Override
            protected void process(List<String> chunks) {
                for (String msg : chunks) {
                    appendActivity(msg);
                }
            }

            @Override
            protected void done() {
                try {
                    get();
                    setRunningState(false, "All done! " + workflowName + " finished successfully.");
                    appendActivity("Finished " + workflowName + " successfully! You may close Chrome now.");
                    JOptionPane.showMessageDialog(
                            TCHLauncher.this,
                            workflowName + " is all done!\n\n"
                                    + "Your updates have been saved. You may close Chrome now.",
                            "All Done!",
                            JOptionPane.INFORMATION_MESSAGE);
                } catch (Exception ex) {
                    Throwable cause = ex.getCause() != null ? ex.getCause() : ex;
                    cause.printStackTrace(System.err);
                    String friendlyMessage = toFriendlyErrorMessage(workflowName, cause);
                    setRunningState(false, workflowName + " stopped — see message.");
                    appendActivity("Stopped: " + friendlyMessage.replace('\n', ' '));
                    JOptionPane.showMessageDialog(
                            TCHLauncher.this,
                            friendlyMessage,
                            workflowName + " Needs Attention",
                            JOptionPane.WARNING_MESSAGE);
                }
            }
        };
        worker.execute();
    }

    private void setRunningState(boolean running, String statusText) {
        taskRunning = running;
        statusLabel.setText(statusText);
        progressBar.setVisible(running);
        progressBar.setIndeterminate(running);
        for (JButton button : actionButtons) {
            button.setEnabled(!running);
        }
    }

    private void copyLogToClipboard() {
        String logText;
        synchronized (backendLog) {
            logText = backendLog.toString();
        }
        if (logText.isBlank()) {
            logText = activityArea.getText();
        }
        StringSelection selection = new StringSelection(logText);
        Toolkit.getDefaultToolkit().getSystemClipboard().setContents(selection, null);
        JOptionPane.showMessageDialog(
                this,
                "Copied the full diagnostic log to your clipboard.",
                "Log Copied",
                JOptionPane.INFORMATION_MESSAGE);
    }

    private void appendActivity(String message) {
        String time = LocalDateTime.now().format(DateTimeFormatter.ofPattern("h:mm:ss a"));
        String formatted = "[" + time + "] " + message;
        activityArea.append(formatted + "\n");
        activityArea.setCaretPosition(activityArea.getDocument().getLength());
        appendBackendLog(formatted);
    }

    private void appendBackendLog(String line) {
        synchronized (backendLog) {
            backendLog.append(line).append('\n');
        }
    }

    private void openWorkbooksFolder() {
        try {
            if (workbooksFolder == null) {
                workbooksFolder = DesktopWorkspace.ensureWorkbooksInitialized();
            }
            if (Desktop.isDesktopSupported()) {
                Desktop.getDesktop().open(workbooksFolder.toFile());
            }
        } catch (IOException ex) {
            JOptionPane.showMessageDialog(
                    this,
                    "Could not open the workbooks folder:\n" + ex.getMessage(),
                    "Could Not Open Folder",
                    JOptionPane.ERROR_MESSAGE);
        }
    }

    private void promptResetWorkbook() {
        String[] options = {
                "DC Workbook (DCWorkbook.xlsx)",
                "TNR Workbook (TNRWorkbook.xlsx)",
                "Weigh Day Workbook (Weigh-Day.xlsx)"
        };
        Object selected = JOptionPane.showInputDialog(
                this,
                "Which workbook would you like a fresh blank copy of?\n"
                        + "(Your current file will be safely moved to the Archive folder first.)",
                "Get Fresh Blank Workbook",
                JOptionPane.QUESTION_MESSAGE,
                null,
                options,
                options[0]);
        if (selected == null) {
            return;
        }

        int confirm = JOptionPane.showConfirmDialog(
                this,
                "Please make sure the workbook is closed in Excel.\n\n"
                        + "Your current copy will be moved to 'TCH Workbooks\\Archive' and replaced with a fresh blank copy.\n"
                        + "Continue?",
                "Confirm Fresh Workbook",
                JOptionPane.YES_NO_OPTION,
                JOptionPane.WARNING_MESSAGE);
        if (confirm != JOptionPane.YES_OPTION) {
            return;
        }

        try {
            String choice = selected.toString();
            if (choice.startsWith("DC Workbook")) {
                DesktopWorkspace.resetWorkbookToBlank(DesktopWorkspace.DC_WORKBOOK);
            } else if (choice.startsWith("TNR Workbook")) {
                DesktopWorkspace.resetWorkbookToBlank(DesktopWorkspace.TNR_WORKBOOK);
            } else {
                DesktopWorkspace.resetWorkbookToBlank(DesktopWorkspace.WEIGH_DAY_WORKBOOK);
            }
            appendActivity("Created fresh blank copy for: " + choice + " (previous file moved to Archive).");
            JOptionPane.showMessageDialog(
                    this,
                    "Done! A fresh blank workbook is ready in your 'TCH Workbooks' folder.\n"
                            + "Your previous copy was saved in 'TCH Workbooks\\Archive'.",
                    "Fresh Workbook Ready",
                    JOptionPane.INFORMATION_MESSAGE);
        } catch (IOException ex) {
            JOptionPane.showMessageDialog(
                    this,
                    "Could not replace the workbook. Please make sure it is closed in Excel.\n\n"
                            + "Details: " + ex.getMessage(),
                    "Could Not Replace Workbook",
                    JOptionPane.ERROR_MESSAGE);
        }
    }

    private static String toFriendlyErrorMessage(String workflowName, Throwable cause) {
        String msg = cause.getMessage() == null ? "" : cause.getMessage();
        String lower = msg.toLowerCase();

        if (lower.contains("close") && lower.contains("workbook")
                || lower.contains("being used by another process")
                || lower.contains("~$")) {
            return "It looks like your spreadsheet is still open in Excel.\n\n"
                    + "Please save and close Excel completely, then click '" + workflowName + "' again.";
        }
        if (lower.contains("environment variable is not set")) {
            return "The iShelters login credentials are not set up on this computer yet.\n\n"
                    + "Please ask your TCH administrator to finish setting up USER_PROD and PASS_PROD.";
        }
        if (lower.contains("chrome") || lower.contains("webdriver") || lower.contains("session not created")) {
            return "Could not open Google Chrome for iShelters.\n\n"
                    + "Please make sure Google Chrome is installed and up to date, then try again.";
        }
        return "Something unexpected happened while running " + workflowName + ".\n\n"
                + "Don't worry—any rows that already finished were saved.\n"
                + "Details: " + (msg.isBlank() ? cause.getClass().getSimpleName() : msg) + "\n\n"
                + "A detailed log was saved in:\n" + DesktopWorkspace.getLogDirectory();
    }

    private static Image loadCatIcon() {
        try (InputStream in = TCHLauncher.class.getResourceAsStream("/icons/cat-icon.png")) {
            if (in != null) {
                return ImageIO.read(in);
            }
        } catch (IOException ignored) {
            // Ignore missing icon.
        }
        return null;
    }

    private static OutputStream logFileStream;

    private static void redirectLogsToFile() {
        try {
            Path logDir = DesktopWorkspace.getLogDirectory();
            Files.createDirectories(logDir);
            Path logFile = logDir.resolve("tch-launcher.log");
            logFileStream = Files.newOutputStream(
                    logFile,
                    StandardOpenOption.CREATE,
                    StandardOpenOption.APPEND);
            PrintStream tee = new PrintStream(logFileStream, true, StandardCharsets.UTF_8);
            System.setOut(tee);
            System.setErr(tee);
        } catch (IOException ignored) {
            // Keep default streams if log file cannot be opened.
        }
    }

    private static void attachLiveConsoleStream(TCHLauncher launcher) {
        OutputStream liveOut = new OutputStream() {
            private final java.io.ByteArrayOutputStream buffer = new java.io.ByteArrayOutputStream();

            @Override
            public synchronized void write(int b) throws IOException {
                if (logFileStream != null) {
                    logFileStream.write(b);
                }
                if (b == '\n') {
                    flushBuffer();
                } else if (b != '\r') {
                    buffer.write(b);
                }
            }

            @Override
            public synchronized void write(byte[] b, int off, int len) throws IOException {
                if (logFileStream != null) {
                    logFileStream.write(b, off, len);
                }
                for (int i = off; i < off + len; i++) {
                    byte ch = b[i];
                    if (ch == '\n') {
                        flushBuffer();
                    } else if (ch != '\r') {
                        buffer.write(ch);
                    }
                }
            }

            @Override
            public synchronized void flush() throws IOException {
                if (logFileStream != null) {
                    logFileStream.flush();
                }
            }

            private void flushBuffer() {
                String line = buffer.toString(StandardCharsets.UTF_8);
                buffer.reset();
                if (!line.isEmpty()) {
                    launcher.appendBackendLog(line);
                }
            }
        };
        PrintStream livePrint = new PrintStream(liveOut, true, StandardCharsets.UTF_8);
        System.setOut(livePrint);
        System.setErr(livePrint);
    }

    @FunctionalInterface
    private interface ThrowingRunnable {
        void run() throws Exception;
    }
}
