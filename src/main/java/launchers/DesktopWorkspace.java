package launchers;

import javax.swing.filechooser.FileSystemView;
import java.io.IOException;
import java.io.InputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.StandardCopyOption;
import java.time.LocalDateTime;
import java.time.format.DateTimeFormatter;
import java.util.List;

/**
 * Resolves the shelter PC's Windows Desktop workbooks folder and manages
 * copying/archiving clean workbook templates.
 */
public final class DesktopWorkspace {
    public static final String WORKBOOKS_FOLDER_NAME = "TCH Workbooks";
    public static final String ARCHIVE_FOLDER_NAME = "Archive";

    public static final String DC_WORKBOOK = "DCWorkbook.xlsx";
    public static final String TNR_WORKBOOK = "TNRWorkbook.xlsx";
    public static final String WEIGH_BLUE_WORKBOOK = "BlueQGreenWD.xlsx";
    public static final String WEIGH_PURPLE_WORKBOOK = "PurpleWD.xlsx";

    private static final List<String> ALL_WORKBOOKS = List.of(
            DC_WORKBOOK,
            TNR_WORKBOOK,
            WEIGH_BLUE_WORKBOOK,
            WEIGH_PURPLE_WORKBOOK
    );

    private static final DateTimeFormatter ARCHIVE_STAMP =
            DateTimeFormatter.ofPattern("yyyy-MM-dd_HH-mm-ss");

    private DesktopWorkspace() {
    }

    /**
     * Finds the real Windows Desktop directory (including OneDrive-redirected Desktops)
     * and returns the {@code TCH Workbooks} folder inside it.
     */
    public static Path resolveWorkbooksFolder() {
        Path desktop = resolveDesktopDirectory();
        return desktop.resolve(WORKBOOKS_FOLDER_NAME);
    }

    public static Path resolveDesktopDirectory() {
        try {
            java.io.File home = FileSystemView.getFileSystemView().getHomeDirectory();
            if (home != null && Files.isDirectory(home.toPath())) {
                return home.toPath();
            }
        } catch (RuntimeException ignored) {
            // Fall back to standard environment paths below.
        }

        String userProfile = System.getProperty("user.home");
        if (userProfile != null && !userProfile.isBlank()) {
            Path oneDriveDesktop = Path.of(userProfile, "OneDrive", "Desktop");
            if (Files.isDirectory(oneDriveDesktop)) {
                return oneDriveDesktop;
            }
            Path standardDesktop = Path.of(userProfile, "Desktop");
            if (Files.isDirectory(standardDesktop)) {
                return standardDesktop;
            }
        }
        return Path.of(".").toAbsolutePath().normalize();
    }

    /**
     * Ensures the Desktop workbooks folder exists and copies any missing
     * workbook templates from the bundled {@code /templates/} resources.
     */
    public static Path ensureWorkbooksInitialized() throws IOException {
        Path folder = resolveWorkbooksFolder();
        Files.createDirectories(folder);
        for (String fileName : ALL_WORKBOOKS) {
            Path target = folder.resolve(fileName);
            if (!Files.exists(target)) {
                copyTemplate(fileName, target);
            }
        }
        return folder;
    }

    /**
     * Archives the existing workbook (if present) into {@code Archive/} with a timestamp
     * and replaces it with a fresh blank template.
     */
    public static Path resetWorkbookToBlank(String fileName) throws IOException {
        Path folder = resolveWorkbooksFolder();
        Files.createDirectories(folder);
        Path target = folder.resolve(fileName);

        if (Files.exists(target)) {
            Path archiveDir = folder.resolve(ARCHIVE_FOLDER_NAME);
            Files.createDirectories(archiveDir);
            String stamp = LocalDateTime.now().format(ARCHIVE_STAMP);
            int dot = fileName.lastIndexOf('.');
            String archivedName = dot > 0
                    ? fileName.substring(0, dot) + "_" + stamp + fileName.substring(dot)
                    : fileName + "_" + stamp;
            Files.move(target, archiveDir.resolve(archivedName), StandardCopyOption.REPLACE_EXISTING);
        }

        copyTemplate(fileName, target);
        return target;
    }

    public static Path getLogDirectory() {
        String localAppData = System.getenv("LOCALAPPDATA");
        if (localAppData != null && !localAppData.isBlank()) {
            return Path.of(localAppData, "TCHDataCollection", "logs");
        }
        return Path.of(System.getProperty("user.home", "."), ".tch-data-collection", "logs");
    }

    private static void copyTemplate(String fileName, Path target) throws IOException {
        String resourcePath = "/templates/" + fileName;
        try (InputStream in = DesktopWorkspace.class.getResourceAsStream(resourcePath)) {
            if (in == null) {
                throw new IOException("Bundled template not found: " + resourcePath);
            }
            Files.copy(in, target, StandardCopyOption.REPLACE_EXISTING);
        }
    }
}
