package helpers;

import org.openqa.selenium.By;
import org.openqa.selenium.JavascriptExecutor;
import org.openqa.selenium.Keys;
import org.openqa.selenium.StaleElementReferenceException;
import org.openqa.selenium.TimeoutException;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.support.ui.ExpectedConditions;
import org.openqa.selenium.support.ui.WebDriverWait;

import java.math.BigInteger;
import java.time.Duration;
import java.util.ArrayList;
import java.util.List;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

public final class CatIncrementer {
    private static final Duration QUICK_SEARCH_TIMEOUT = Duration.ofSeconds(10);
    private static final By QUICK_SEARCH_FIELD = By.id("s");
    private static final By QUICK_SEARCH_RESULTS =
            By.cssSelector("#sa a, #sa button, #sa [role='option'], #sa li");
    private static final Pattern TRAILING_NUMBER = Pattern.compile("(.*?)(\\d+)$");

    private CatIncrementer() {
    }

    /**
     * If adding a new cat, always check to see if the name has been used -
     * if it has, increment the number at the end of the name until you find
     * a name+number combo that hasn't been used yet.
     */
    public static String findAvailableName(WebDriver driver, String requestedName) {
        String candidate = requestedName == null ? "" : requestedName.trim();
        if (candidate.isEmpty()) {
            throw new IllegalArgumentException("A cat name is required for Quick Search.");
        }

        while (hasExactMatch(driver, candidate)) {
            candidate = incrementName(candidate);
        }
        return candidate;
    }

    private static boolean hasExactMatch(WebDriver driver, String candidate) {
        WebDriverWait wait = new WebDriverWait(driver, QUICK_SEARCH_TIMEOUT);
        WebElement searchField;
        try {
            searchField = wait.until(
                    ExpectedConditions.visibilityOfElementLocated(QUICK_SEARCH_FIELD));
        } catch (TimeoutException e) {
            throw new IllegalStateException(
                    "Quick Search was not available while checking cat name '" + candidate + "'.", e);
        }

        searchField.clear();
        double requestStart = ((Number) ((JavascriptExecutor) driver).executeScript(
                "return window.performance.now();")).doubleValue();
        searchField.sendKeys(candidate);

        List<List<String>> previousResults = new ArrayList<>();
        int[] stableSamples = { 0 };
        try {
            List<String> results = wait.until(currentDriver -> {
                if (!quickSearchRequestCompleted(currentDriver, requestStart)) {
                    return null;
                }

                List<String> currentResults = getVisibleResultTexts(currentDriver);
                if (currentResults == null) {
                    stableSamples[0] = 0;
                    return null;
                }
                if (!previousResults.isEmpty()
                        && previousResults.get(0).equals(currentResults)) {
                    stableSamples[0]++;
                } else {
                    previousResults.clear();
                    previousResults.add(currentResults);
                    stableSamples[0] = 0;
                }
                return stableSamples[0] >= 1 ? currentResults : null;
            });
            boolean exactMatch = results.stream().anyMatch(
                    result -> AutocompleteHelper.matchesName(result, candidate));
            if (!exactMatch) {
                WebElement currentSearchField = driver.findElement(QUICK_SEARCH_FIELD);
                currentSearchField.clear();
                currentSearchField.sendKeys(Keys.ESCAPE);
            }
            return exactMatch;
        } catch (TimeoutException e) {
            throw new IllegalStateException(
                    "Quick Search did not return a stable result for cat name '" + candidate + "'.", e);
        }
    }

    private static boolean quickSearchRequestCompleted(WebDriver driver, double requestStart) {
        // Empty results are valid; wait for every keyup request and the final response before
        // interpreting the suggestion list.
        Object completed = ((JavascriptExecutor) driver).executeScript(
                "var requestStart = arguments[0];"
                        + "var requests = window.performance.getEntriesByType('resource').filter("
                        + "function(entry) { return entry.name.indexOf("
                        + "'/aj/getQuickSearchSelections.php') >= 0"
                        + " && entry.startTime >= requestStart; });"
                        + "if (requests.length === 0 || !requests.every(function(entry) {"
                        + "return entry.responseEnd > entry.startTime; })) return false;"
                        + "var lastRequestStart = Math.max.apply(null, requests.map("
                        + "function(entry) { return entry.startTime; }));"
                        + "return window.performance.now() - lastRequestStart >= 1000;",
                requestStart);
        return Boolean.TRUE.equals(completed);
    }

    private static List<String> getVisibleResultTexts(WebDriver driver) {
        List<String> texts = new ArrayList<>();
        try {
            for (WebElement result : driver.findElements(QUICK_SEARCH_RESULTS)) {
                if (result.isDisplayed()) {
                    texts.add(result.getText().trim());
                }
            }
            return texts;
        } catch (StaleElementReferenceException e) {
            return null;
        }
    }

    private static String incrementName(String name) {
        Matcher suffix = TRAILING_NUMBER.matcher(name);
        if (!suffix.matches()) {
            return name + "2";
        }
        return suffix.group(1) + new BigInteger(suffix.group(2)).add(BigInteger.ONE);
    }
}