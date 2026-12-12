// Title: C# program to translate Excel chart axis labels and titles using Aspose.Cells and LibreTranslate API
// Common Searches: how to translate Excel chart axis labels with Aspose.Cells in C# | using LibreTranslate to localize chart axis titles in a .NET workbook | C# code to update category axis values of an Aspose.Cells chart via external translation service | translate Excel chart axis text to another language with Aspose.Cells and HTTP API | example of translating chart axis titles in Aspose.Cells using async HttpClient
// Tags: Aspose.Cells chart axis label localization | C# LibreTranslate HTTP client integration | programmatic Excel chart category data update | localize chart axis titles with Aspose.Cells | async translation of Excel chart text

using System;
using System.IO;
using System.Net.Http;
using System.Text;
using System.Text.Json;
using System.Threading.Tasks;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace TranslateChartAxis
{
    // The example loads an Excel workbook, accesses the first chart, translates the category (X) axis labels by reading the cells referenced in the chart's CategoryData range and calling the LibreTranslate service, optionally translates the axis titles, writes the translated text back to the cells and chart objects, and saves the modified workbook to a new file.
    class Program
    {
        // Entry point – async to allow awaiting HTTP calls
        static async Task Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: TranslateChartAxis <input.xlsx> <output.xlsx> [targetLanguage]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];
            string targetLanguage = args.Length >= 3 ? args[2] : "en";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load workbook
                Workbook workbook = new Workbook(inputPath);
                Worksheet sheet = workbook.Worksheets[0];

                if (sheet.Charts.Count == 0)
                {
                    Console.WriteLine("Error: No charts found in the first worksheet.");
                    return;
                }

                // Work with the first chart
                Chart chart = sheet.Charts[0];

                // Translate Category (X) axis labels – they are taken from the cells referenced by CategoryData
                await TranslateCategoryAxisLabelsAsync(workbook, sheet, chart, targetLanguage);

                // Optionally translate axis titles themselves
                await TranslateAxisTitlesAsync(chart, targetLanguage);

                // Ensure output directory exists
                string? outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\" with translated axis labels.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unhandled exception: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static async Task TranslateCategoryAxisLabelsAsync(Workbook workbook, Worksheet sheet, Chart chart, string targetLang)
        {
            // The CategoryData property holds a range reference like "A2:A5"
            string categoryRange = chart.NSeries.CategoryData;
            if (string.IsNullOrWhiteSpace(categoryRange))
            {
                Console.WriteLine("Warning: Chart has no CategoryData defined; skipping label translation.");
                return;
            }

            // Resolve the range using WorksheetCollection.CreateRange (avoids ambiguity with System.Range)
            Aspose.Cells.Range range;
            try
            {
                range = workbook.Worksheets.CreateRange(categoryRange, sheet.Index);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Warning: Unable to create range \"{categoryRange}\": {ex.Message}");
                return;
            }

            if (range == null)
            {
                Console.WriteLine($"Warning: Range \"{categoryRange}\" could not be resolved.");
                return;
            }

            // Iterate over each cell in the resolved range
            for (int i = 0; i < range.RowCount; i++)
            {
                for (int j = 0; j < range.ColumnCount; j++)
                {
                    Cell cell = range[i, j];
                    string originalText = cell.StringValue?.Trim();

                    if (string.IsNullOrEmpty(originalText))
                    {
                        continue; // Nothing to translate
                    }

                    try
                    {
                        string? translated = await TranslateTextAsync(originalText, targetLang);
                        if (!string.IsNullOrEmpty(translated))
                        {
                            Console.WriteLine($"\"{originalText}\" => \"{translated}\"");
                            cell.PutValue(translated);
                        }
                        else
                        {
                            // Keep original if translation returned null/empty
                            Console.WriteLine($"\"{originalText}\" => (no translation, kept original)");
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Failed to translate \"{originalText}\": {ex.Message}");
                        // Keep original text if translation fails
                    }
                }
            }
        }

        private static async Task TranslateAxisTitlesAsync(Chart chart, string targetLang)
        {
            // Category (X) axis title
            if (chart.CategoryAxis.Title != null && !string.IsNullOrWhiteSpace(chart.CategoryAxis.Title.Text))
            {
                try
                {
                    string? translated = await TranslateTextAsync(chart.CategoryAxis.Title.Text, targetLang);
                    if (!string.IsNullOrEmpty(translated))
                    {
                        chart.CategoryAxis.Title.Text = translated;
                        Console.WriteLine($"Category axis title translated to \"{translated}\"");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to translate category axis title: {ex.Message}");
                }
            }

            // Value (Y) axis title
            if (chart.ValueAxis.Title != null && !string.IsNullOrWhiteSpace(chart.ValueAxis.Title.Text))
            {
                try
                {
                    string? translated = await TranslateTextAsync(chart.ValueAxis.Title.Text, targetLang);
                    if (!string.IsNullOrEmpty(translated))
                    {
                        chart.ValueAxis.Title.Text = translated;
                        Console.WriteLine($"Value axis title translated to \"{translated}\"");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to translate value axis title: {ex.Message}");
                }
            }
        }

        /// <param name="text">The source text.</param>
        /// <param name="targetLang">Target language code (e.g., "en", "es", "fr").</param>
        /// <returns>Translated text, or null if translation fails.</returns>
        private static async Task<string?> TranslateTextAsync(string text, string targetLang)
        {
            const string endpoint = "https://libretranslate.de/translate";

            using HttpClient client = new HttpClient { Timeout = TimeSpan.FromSeconds(15) };

            var payload = new
            {
                q = text,
                source = "auto",
                target = targetLang,
                format = "text"
            };

            string jsonPayload = JsonSerializer.Serialize(payload);
            using var content = new StringContent(jsonPayload, Encoding.UTF8, "application/json");

            HttpResponseMessage response = await client.PostAsync(endpoint, content);
            if (!response.IsSuccessStatusCode)
            {
                throw new HttpRequestException($"Translation service returned status code {response.StatusCode}");
            }

            string responseBody = await response.Content.ReadAsStringAsync();

            using JsonDocument doc = JsonDocument.Parse(responseBody);
            if (doc.RootElement.TryGetProperty("translatedText", out JsonElement translatedElement))
            {
                return translatedElement.GetString();
            }

            throw new InvalidDataException("Translation response missing 'translatedText' field.");
        }
    }
}
