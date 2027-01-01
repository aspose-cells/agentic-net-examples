// Title: Export each worksheet to a separate .xlsx file with unique names using a custom IFilePathProvider in Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells export worksheets to individual files when sheet names are duplicated | how to create a custom IFilePathProvider for unique worksheet file names in .NET | generate safe file names from worksheet titles with Aspose.Cells | avoid filename collisions when saving multiple worksheets with the same name using Aspose.Cells | example of sanitizing worksheet titles for Windows file system in C#
// Tags: worksheet export unique filenames Aspose.Cells | duplicate sheet title handling Aspose.Cells | custom IFilePathProvider .NET implementation | sanitize worksheet title for Windows file system | save single worksheet to Xlsx file C#

using System;
using System.Collections.Generic;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace UniqueWorksheetFileNamesDemo
{
    // Interface for providing unique file paths for worksheets.
    public interface IFilePathProvider
    {
        /// <param name="worksheetTitle">The title of the worksheet.</param>
        /// <returns>A unique file name (with extension) for the worksheet.</returns>
        string GetFilePath(string worksheetTitle);
    }

    // The sample defines an IFilePathProvider interface and a UniqueFilePathProvider class that sanitizes worksheet titles, tracks how many times each title appears, and returns a distinct file path (adding an incremental suffix for duplicates). It creates an output folder, builds a workbook with several sheets sharing the same name, and then iterates through each worksheet, using the provider to obtain a unique .xlsx file path and exporting the sheet via Aspose.Cells. This ensures each worksheet is saved to its own file without naming conflicts.
    public class UniqueFilePathProvider : IFilePathProvider
    {
        private readonly Dictionary<string, int> _titleCounts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        private readonly string _outputDirectory;
        private readonly string _extension;

        public UniqueFilePathProvider(string outputDirectory, string extension = "xlsx")
        {
            if (string.IsNullOrWhiteSpace(outputDirectory))
                throw new ArgumentException("Output directory must be a valid path.", nameof(outputDirectory));

            _outputDirectory = outputDirectory;
            _extension = extension.StartsWith(".", StringComparison.Ordinal) ? extension : "." + extension;

            // Ensure the directory exists.
            Directory.CreateDirectory(_outputDirectory);
        }

        public string GetFilePath(string worksheetTitle)
        {
            if (worksheetTitle == null) worksheetTitle = "Sheet";

            // Sanitize title to be a valid file name.
            string safeTitle = SanitizeFileName(worksheetTitle);

            // Determine a unique name.
            if (!_titleCounts.TryGetValue(safeTitle, out int count))
            {
                _titleCounts[safeTitle] = 0;
                return Path.Combine(_outputDirectory, $"{safeTitle}{_extension}");
            }
            else
            {
                count++;
                _titleCounts[safeTitle] = count;
                return Path.Combine(_outputDirectory, $"{safeTitle}_{count}{_extension}");
            }
        }

        private static string SanitizeFileName(string name)
        {
            // Replace any character that is not allowed in Windows file names with an underscore.
            string invalidChars = new string(Path.GetInvalidFileNameChars()) + new string(Path.GetInvalidPathChars());
            string pattern = $"[{Regex.Escape(invalidChars)}]";
            return Regex.Replace(name, pattern, "_");
        }
    }

    class Program
    {
        static void Main()
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare a workbook with duplicate worksheet titles for demo.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();

                // Ensure we have at least three worksheets with the same name.
                Worksheet ws1 = workbook.Worksheets[0];
                ws1.Name = "Report";
                ws1.Cells["A1"].PutValue("Data for first Report sheet.");

                Worksheet ws2 = workbook.Worksheets.Add("Report");
                ws2.Cells["A1"].PutValue("Data for second Report sheet.");

                Worksheet ws3 = workbook.Worksheets.Add("Report");
                ws3.Cells["A1"].PutValue("Data for third Report sheet.");

                // Add another distinct sheet to show mixed naming.
                Worksheet ws4 = workbook.Worksheets.Add("Summary");
                ws4.Cells["A1"].PutValue("Summary data.");

                // -----------------------------------------------------------------
                // 2. Create the file path provider.
                // -----------------------------------------------------------------
                string outputFolder = Path.Combine(Environment.CurrentDirectory, "WorksheetExports");
                IFilePathProvider pathProvider = new UniqueFilePathProvider(outputFolder);

                // -----------------------------------------------------------------
                // 3. Export each worksheet to its own file using the provider.
                // -----------------------------------------------------------------
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    string targetPath = pathProvider.GetFilePath(sheet.Name);
                    ExportWorksheet(sheet, targetPath);
                    Console.WriteLine($"Exported worksheet \"{sheet.Name}\" to \"{targetPath}\"");
                }

                Console.WriteLine("All worksheets have been exported successfully.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An error occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Saves a single worksheet to a new workbook file.
        /// </summary>
        /// <param name="sourceWorksheet">The worksheet to export.</param>
        /// <param name="filePath">Full file path where the worksheet will be saved.</param>
        private static void ExportWorksheet(Worksheet sourceWorksheet, string filePath)
        {
            try
            {
                // Create a fresh workbook that will contain only the copied worksheet.
                Workbook singleSheetWorkbook = new Workbook();

                // Remove the default sheet that comes with a new workbook.
                singleSheetWorkbook.Worksheets.Clear();

                // Copy the source worksheet into the new workbook.
                // Use the worksheet name overload for compatibility with all Aspose.Cells versions.
                int newIndex = singleSheetWorkbook.Worksheets.AddCopy(sourceWorksheet.Name);

                // Save the workbook to the specified path.
                singleSheetWorkbook.Save(filePath, SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to export worksheet \"{sourceWorksheet?.Name}\": {ex.Message}");
                throw; // Re‑throw to allow outer handling if needed.
            }
        }
    }
}
