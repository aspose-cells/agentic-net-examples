using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsWordArtLogger
{
    class Program
    {
        // Path to the log file
        private const string LogFilePath = "WordArtLog.txt";

        static void Main(string[] args)
        {
            // Ensure the log file is clean at start
            if (File.Exists(LogFilePath))
            {
                File.Delete(LogFilePath);
            }

            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Add a few worksheets for demonstration
                Worksheet sheet1 = workbook.Worksheets[0]; // default sheet
                sheet1.Name = "SalesData";

                Worksheet sheet2 = workbook.Worksheets.Add("Marketing");
                Worksheet sheet3 = workbook.Worksheets.Add("Finance");

                // Add WordArt shapes to each worksheet with logging
                AddWordArtWithLogging(
                    sheet1,
                    PresetWordArtStyle.WordArtStyle2,
                    "Quarterly Sales",
                    topRow: 2, top: 0,
                    leftColumn: 2, left: 0,
                    height: 100, width: 400,
                    LogFilePath);

                AddWordArtWithLogging(
                    sheet2,
                    PresetWordArtStyle.WordArtStyle5,
                    "Campaign Launch",
                    topRow: 4, top: 0,
                    leftColumn: 1, left: 0,
                    height: 120, width: 450,
                    LogFilePath);

                AddWordArtWithLogging(
                    sheet3,
                    PresetWordArtStyle.WordArtStyle9,
                    "Annual Budget",
                    topRow: 3, top: 0,
                    leftColumn: 3, left: 0,
                    height: 110, width: 420,
                    LogFilePath);

                // Save the workbook
                string outputFile = "WordArtDemo.xlsx";
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to {outputFile}");

                // Output log content to console
                Console.WriteLine("\n--- WordArt Addition Log ---");
                Console.WriteLine(File.ReadAllText(LogFilePath));
            }
            catch (Exception ex)
            {
                // Log any unexpected exception
                LogError($"Unexpected error: {ex.Message}");
                Console.WriteLine("An error occurred. Check the log for details.");
            }
        }

        /// <summary>
        /// Adds a WordArt shape to the specified worksheet and records the action in a log file.
        /// </summary>
        /// <param name="worksheet">Target worksheet.</param>
        /// <param name="style">Preset WordArt style.</param>
        /// <param name="text">Text to display.</param>
        /// <param name="topRow">Upper left row index.</param>
        /// <param name="top">Vertical offset in pixels.</param>
        /// <param name="leftColumn">Upper left column index.</param>
        /// <param name="left">Horizontal offset in pixels.</param>
        /// <param name="height">Height in pixels.</param>
        /// <param name="width">Width in pixels.</param>
        /// <param name="logPath">Path to the log file.</param>
        private static void AddWordArtWithLogging(
            Worksheet worksheet,
            PresetWordArtStyle style,
            string text,
            int topRow,
            int top,
            int leftColumn,
            int left,
            int height,
            int width,
            string logPath)
        {
            try
            {
                // Add the WordArt shape
                Shape wordArt = worksheet.Shapes.AddWordArt(
                    style,
                    text,
                    topRow,
                    top,
                    leftColumn,
                    left,
                    height,
                    width);

                // Verify that the shape is indeed WordArt (property IsWordArt)
                bool isWordArt = wordArt.IsWordArt;

                // Build log entry
                string timestamp = DateTime.Now.ToString("o"); // ISO 8601 format
                string entry = $"{timestamp} | Worksheet: \"{worksheet.Name}\" | Shape: \"{wordArt.Name}\" | IsWordArt: {isWordArt}";

                // Append to log file
                File.AppendAllLines(logPath, new[] { entry });
            }
            catch (Exception ex)
            {
                // Log the failure with details
                string timestamp = DateTime.Now.ToString("o");
                string errorEntry = $"{timestamp} | Worksheet: \"{worksheet.Name}\" | ERROR adding WordArt: {ex.Message}";
                File.AppendAllLines(logPath, new[] { errorEntry });
                // Rethrow to allow higher-level handling if needed
                throw;
            }
        }

        /// <summary>
        /// Writes an error message to the log file.
        /// </summary>
        /// <param name="message">Error description.</param>
        private static void LogError(string message)
        {
            string timestamp = DateTime.Now.ToString("o");
            string entry = $"{timestamp} | ERROR: {message}";
            File.AppendAllLines(LogFilePath, new[] { entry });
        }
    }
}