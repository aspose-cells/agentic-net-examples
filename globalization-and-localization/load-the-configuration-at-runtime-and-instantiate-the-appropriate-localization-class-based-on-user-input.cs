// Title: Load a JSON configuration at runtime and instantiate a locale‑specific ResourceManager for an Aspose.Cells workbook in C#
// Common Searches: C# read JSON config to set Aspose.Cells workbook culture dynamically | How to use ResourceManager with locale suffix for Aspose.Cells localization | Load workbook path from config file and apply CultureInfo in Aspose.Cells | Instantiate localization class based on user‑provided locale in Aspose.Cells C# example | Validate workbook file existence before loading with Aspose.Cells
// Tags: json configuration loading Aspose.Cells C# | locale specific ResourceManager Aspose.Cells | set workbook CultureInfo Aspose.Cells | embedded .resx localization Aspose.Cells | runtime workbook path validation Aspose.Cells

using System;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Resources;
using System.Text.Json;
using Aspose.Cells;

namespace AsposeCellsLocalizationDemo
{
    // Simple POCO to map configuration file
    // The sample reads a JSON configuration file, validates the locale, workbook path, and resource base name, builds a locale‑specific ResourceManager, loads the workbook with Aspose.Cells, assigns the workbook's CultureInfo, and reports success or detailed errors.
    public class AppConfig
    {
        public string? Locale { get; set; }
        public string? WorkbookPath { get; set; }
        public string? ResourceBaseName { get; set; } // e.g. "AsposeCellsLocalizationDemo.Resources.GridDesktopResource"
    }

    static class Program
    {
        [STAThread]
        static void Main()
        {
            try
            {
                // 1. Load configuration
                var config = LoadConfiguration("config.json");

                // 2. Validate configuration values
                if (string.IsNullOrWhiteSpace(config.Locale))
                    throw new InvalidOperationException("Locale is not specified in the configuration.");

                if (string.IsNullOrWhiteSpace(config.ResourceBaseName))
                    throw new InvalidOperationException("ResourceBaseName is not specified in the configuration.");

                if (string.IsNullOrWhiteSpace(config.WorkbookPath) || !File.Exists(config.WorkbookPath))
                    throw new FileNotFoundException("Workbook file not found.", config.WorkbookPath);

                // 3. Build the full resource base name using the locale.
                // Expected pattern: <ResourceBaseName>.<locale>
                string fullResourceBaseName = $"{config.ResourceBaseName}.{config.Locale}";

                // 4. Create the ResourceManager that will look for a .resources file embedded in the assembly.
                // The .resx files must be compiled as Embedded Resource.
                ResourceManager rm = new ResourceManager(fullResourceBaseName, Assembly.GetExecutingAssembly());

                // 5. Load the workbook (wrapped in try-catch for safety)
                Workbook workbook;
                try
                {
                    workbook = new Workbook(config.WorkbookPath);
                }
                catch (Exception ex)
                {
                    throw new InvalidOperationException($"Failed to load workbook: {ex.Message}", ex);
                }

                // 6. Apply culture info based on the locale (if needed for localization)
                try
                {
                    workbook.Settings.CultureInfo = new CultureInfo(config.Locale);
                }
                catch (CultureNotFoundException)
                {
                    // Locale not recognized; continue without setting culture.
                }

                // 7. (Optional) Use the custom resource manager for any further localization logic here.
                // For this demo we simply confirm loading succeeded.
                Console.WriteLine($"Workbook '{Path.GetFileName(config.WorkbookPath)}' loaded successfully with locale '{config.Locale}'.");
            }
            catch (Exception ex)
            {
                // Log error details to console
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="path">Relative or absolute path to the JSON config file.</param>
        /// <returns>Populated AppConfig object.</returns>
        private static AppConfig LoadConfiguration(string path)
        {
            if (!File.Exists(path))
                throw new FileNotFoundException("Configuration file not found.", path);

            string json = File.ReadAllText(path);
            var options = new JsonSerializerOptions
            {
                PropertyNameCaseInsensitive = true
            };
            AppConfig? config = JsonSerializer.Deserialize<AppConfig>(json, options);
            if (config == null)
                throw new InvalidOperationException("Failed to deserialize configuration file.");

            return config;
        }
    }
}
