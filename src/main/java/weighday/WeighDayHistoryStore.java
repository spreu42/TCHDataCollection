package weighday;

import launchers.DesktopWorkspace;

import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.nio.file.AtomicMoveNotSupportedException;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.StandardCopyOption;
import java.time.LocalDate;
import java.time.format.DateTimeFormatter;
import java.time.format.DateTimeParseException;
import java.util.ArrayList;
import java.util.List;
import java.util.Map;
import java.util.NavigableMap;
import java.util.TreeMap;

/**
 * Persists recorded weigh-day dates and flea-treatment products in the local
 * app data directory so missing historical weigh days can be reconstructed
 * dynamically even if Weigh-Day.xlsx is reset or replaced.
 */
public final class WeighDayHistoryStore {
    private static final String HISTORY_FILE_NAME = "weigh-days.properties";
    private static final DateTimeFormatter DISPLAY_DATE = DateTimeFormatter.ofPattern("MM/dd/yyyy");

    private WeighDayHistoryStore() {
    }

    public static Path getHistoryFilePath() {
        Path appDir = DesktopWorkspace.getLogDirectory().getParent();
        if (appDir == null) {
            appDir = Path.of(".");
        }
        return appDir.resolve(HISTORY_FILE_NAME);
    }

    public static synchronized NavigableMap<LocalDate, WeighDayWorkflow.FleaProduct> loadHistory() {
        Path file = getHistoryFilePath();
        NavigableMap<LocalDate, WeighDayWorkflow.FleaProduct> history = new TreeMap<>();
        if (!Files.exists(file)) {
            seedBaseline(history);
            try {
                saveHistory(file, history);
            } catch (IOException ignored) {
                // Return baseline in-memory even if local app data is temporarily unwritable.
            }
            return history;
        }

        try {
            for (String rawLine : Files.readAllLines(file, StandardCharsets.UTF_8)) {
                String line = rawLine.trim();
                if (line.isEmpty() || line.startsWith("#")) {
                    continue;
                }
                int eq = line.indexOf('=');
                if (eq <= 0) {
                    continue;
                }
                String datePart = line.substring(0, eq).trim();
                String productPart = line.substring(eq + 1).trim();
                try {
                    LocalDate date = LocalDate.parse(datePart);
                    WeighDayWorkflow.FleaProduct product = parseStoredProduct(productPart);
                    if (product != null) {
                        history.put(date, product);
                    }
                } catch (DateTimeParseException ignored) {
                    // Ignore malformed lines rather than breaking Weigh Day startup.
                }
            }
        } catch (IOException ignored) {
            // Fall back to baseline below if file cannot be read.
        }

        if (history.isEmpty()) {
            seedBaseline(history);
        }
        return history;
    }

    public static synchronized void recordWeighDay(
            LocalDate date, WeighDayWorkflow.FleaProduct product) throws IOException {
        if (date == null || product == null) {
            return;
        }
        NavigableMap<LocalDate, WeighDayWorkflow.FleaProduct> history = loadHistory();
        history.put(date, product);
        saveHistory(getHistoryFilePath(), history);
    }

    public static String formatReadOnlySummary() {
        NavigableMap<LocalDate, WeighDayWorkflow.FleaProduct> history = loadHistory();
        if (history.isEmpty()) {
            return "No weigh days recorded yet.";
        }
        StringBuilder sb = new StringBuilder();
        for (Map.Entry<LocalDate, WeighDayWorkflow.FleaProduct> entry : history.entrySet()) {
            if (sb.length() > 0) {
                sb.append('\n');
            }
            sb.append(entry.getKey().format(DISPLAY_DATE))
                    .append("  —  ")
                    .append(entry.getValue().getSummaryLabel());
        }
        return sb.toString();
    }

    private static void seedBaseline(NavigableMap<LocalDate, WeighDayWorkflow.FleaProduct> history) {
        history.put(LocalDate.of(2026, 9, 26), WeighDayWorkflow.FleaProduct.ADVANTAGE);
        history.put(LocalDate.of(2026, 10, 31), WeighDayWorkflow.FleaProduct.FRONTLINE);
        history.put(LocalDate.of(2026, 11, 28), WeighDayWorkflow.FleaProduct.ADVANTAGE);
        history.put(LocalDate.of(2026, 12, 26), WeighDayWorkflow.FleaProduct.FRONTLINE);
    }

    private static WeighDayWorkflow.FleaProduct parseStoredProduct(String value) {
        if (value == null || value.isEmpty()) {
            return null;
        }
        for (WeighDayWorkflow.FleaProduct product : WeighDayWorkflow.FleaProduct.values()) {
            if (product.name().equalsIgnoreCase(value)
                    || product.getLabel().equalsIgnoreCase(value)
                    || product.getSummaryLabel().equalsIgnoreCase(value)) {
                return product;
            }
        }
        return null;
    }

    private static void saveHistory(
            Path target, NavigableMap<LocalDate, WeighDayWorkflow.FleaProduct> history)
            throws IOException {
        Path parent = target.getParent();
        if (parent != null) {
            Files.createDirectories(parent);
        }
        List<String> lines = new ArrayList<>();
        lines.add("# TCH Weigh-Day History (managed automatically; read-only)");
        for (Map.Entry<LocalDate, WeighDayWorkflow.FleaProduct> entry : history.entrySet()) {
            lines.add(entry.getKey() + "=" + entry.getValue().name());
        }
        Path temp = Files.createTempFile(
                parent != null ? parent : Path.of("."), "weigh-days", ".tmp");
        try {
            Files.write(temp, lines, StandardCharsets.UTF_8);
            try {
                Files.move(temp, target,
                        StandardCopyOption.ATOMIC_MOVE, StandardCopyOption.REPLACE_EXISTING);
            } catch (AtomicMoveNotSupportedException e) {
                Files.move(temp, target, StandardCopyOption.REPLACE_EXISTING);
            }
        } finally {
            Files.deleteIfExists(temp);
        }
    }
}
