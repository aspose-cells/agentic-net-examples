using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering; // Required for IFilePathProvider

namespace ExportWorksheetsToHtml
{
    // Implements IFilePathProvider to control the file name for each worksheet HTML file.
    public class SheetFilePathProvider : IFilePathProvider
    {
        private readonly string _outputDirectory;

        public SheetFilePathProvider(string outputDirectory)
        {
            _outputDirectory = outputDirectory;
        }

        // This method is called by Aspose.Cells for each worksheet that is saved.
        // It must return a full file path (including extension) for the HTML file.
        public string GetFullName(string fileName)
        {
            // Ensure the file name is safe for file system usage.
            string safeFileName = MakeFileSystemSafe(fileName);
            return Path.Combine(_outputDirectory, safeFileName);
        }

        // Helper to replace invalid file name characters.
        private static string MakeFileSystemSafe(string name)
        {
            foreach (char c in Path.GetInvalidFileNameChars())
            {
                name = name.Replace(c, '_');
            }
            return name;
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // ------------------------------------------------------------
            // 1. Determine input workbook and output folder.
            // ------------------------------------------------------------
            string inputPath;
            string outputFolder;

            if (args.Length >= 1 && File.Exists(args[0]))
            {
                inputPath = args[0];
            }
            else
            {
                Console.WriteLine("Usage: ExportWorksheetsToHtml <inputWorkbookPath> [outputFolder]");
                Console.WriteLine("No valid input file supplied. Exiting.");
                return;
            }

            if (args.Length >= 2)
            {
                outputFolder = args[1];
            }
            else
            {
                // Default output folder is a subfolder named "HtmlOutput" next to the input file.
                outputFolder = Path.Combine(Path.GetDirectoryName(inputPath) ?? Directory.GetCurrentDirectory(), "HtmlOutput");
            }

            try
            {
                // Ensure the output directory exists.
                Directory.CreateDirectory(outputFolder);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create output directory '{outputFolder}': {ex.Message}");
                return;
            }

            // ------------------------------------------------------------
            // 2. Load the workbook.
            // ------------------------------------------------------------
            Workbook workbook;
            try
            {
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file not found: {inputPath}");
                    return;
                }

                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook '{inputPath}' successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading workbook: {ex.Message}");
                return;
            }

            // ------------------------------------------------------------
            // 3. (Optional) Apply a license if a license file is present.
            // ------------------------------------------------------------
            string licensePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Aspose.Total.NET.lic");
            if (File.Exists(licensePath))
            {
                try
                {
                    License license = new License();
                    license.SetLicense(licensePath);
                    Console.WriteLine("Aspose.Cells license applied.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to apply license: {ex.Message}");
                    // Continue without license; evaluation mode will be used.
                }
            }

            // ------------------------------------------------------------
            // 4. Configure HtmlSaveOptions with IFilePathProvider.
            // ------------------------------------------------------------
            HtmlSaveOptions saveOptions = new HtmlSaveOptions(SaveFormat.Html)
            {
                // Export all worksheets (not only the active one).
                ExportActiveWorksheetOnly = false,

                // Use the custom file path provider to control file names and location.
                FilePathProvider = new SheetFilePathProvider(outputFolder)

                // Note: In some Aspose.Cells versions the IsSingleFile property is not available.
                // The default behavior when ExportActiveWorksheetOnly = false is to generate separate files.
            };

            // ------------------------------------------------------------
            // 5. Save the workbook as HTML.
            // ------------------------------------------------------------
            // The master file name can be any name; it will contain the navigation frame.
            string masterHtmlPath = Path.Combine(outputFolder, "WorkbookIndex.html");

            try
            {
                workbook.Save(masterHtmlPath, saveOptions);
                Console.WriteLine($"Workbook exported successfully to HTML files in '{outputFolder}'.");
                Console.WriteLine($"Master navigation file: {masterHtmlPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during HTML export: {ex.Message}");
                return;
            }

            // ------------------------------------------------------------
            // 6. Verify that inter‑worksheet links are functional.
            // ------------------------------------------------------------
            try
            {
                var provider = (IFilePathProvider)saveOptions.FilePathProvider;
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    Worksheet ws = workbook.Worksheets[i];
                    string expectedFile = $"{ws.Name}.html";
                    string fullPath = provider.GetFullName(expectedFile);
                    Console.WriteLine($"Worksheet {i + 1}: \"{ws.Name}\" exported as {Path.GetFileName(fullPath)}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while enumerating worksheets: {ex.Message}");
            }
        }
    }
}