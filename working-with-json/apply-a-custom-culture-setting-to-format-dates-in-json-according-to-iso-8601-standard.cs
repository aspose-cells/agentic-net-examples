// Title: How to use a custom CultureInfo to export dates in ISO‑8601 format from an Aspose.Cells worksheet to JSON in C#
// Common Searches: C# Aspose.Cells export worksheet to JSON with ISO 8601 date format | set workbook culture to ISO 8601 for JSON serialization using Aspose.Cells | custom CultureInfo for date formatting in Aspose.Cells JsonSaveOptions | Aspose.Cells ToJson date output ISO 8601 C# example | change date pattern when converting Excel to JSON with Aspose.Cells
// Tags: override CultureInfo date patterns Aspose.Cells | ISO 8601 date output in JSON using Aspose.Cells | Workbook.Settings.CultureInfo affects JSON export | Range.ToJson with JsonSaveOptions date formatting | export Excel worksheet to JSON with specific date format

using System;
using System.Globalization;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Utility;   // For JsonUtility if needed
using Aspose.Cells.Json;      // Namespace for JSON related classes (if any)

// The example creates a workbook, inserts a DateTime value, clones the invariant CultureInfo and sets ISO‑8601 short and long date patterns, assigns this culture to Workbook.Settings.CultureInfo, then exports the used range to JSON via Range.ToJson with JsonSaveOptions, producing ISO‑8601 formatted dates in the output file.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and add a date value
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Put a DateTime value into cell A1
            DateTime sampleDate = new DateTime(2023, 7, 21, 14, 35, 0);
            cells["A1"].PutValue(sampleDate);
            cells["A1"].PutValue(sampleDate); // ensure the cell type is DateTime

            // -----------------------------------------------------------------
            // 2. Create a custom CultureInfo that uses ISO‑8601 date patterns
            // -----------------------------------------------------------------
            // Clone the invariant culture (which is culture‑neutral) and then
            // override the date patterns to ISO‑8601.
            CultureInfo isoCulture = (CultureInfo)CultureInfo.InvariantCulture.Clone();

            // Short date pattern (e.g., 2023-07-21)
            isoCulture.DateTimeFormat.ShortDatePattern = "yyyy-MM-dd";

            // Long date pattern (e.g., 2023-07-21T14:35:00)
            isoCulture.DateTimeFormat.LongDatePattern = "yyyy-MM-ddTHH:mm:ss";

            // Ensure the culture is used for number and date formatting
            workbook.Settings.CultureInfo = isoCulture;

            // -----------------------------------------------------------------
            // 3. Export the worksheet (or a specific range) to JSON
            // -----------------------------------------------------------------
            // The Range.ToJson method accepts a JsonSaveOptions object.
            // We will use the default options; the custom culture set above
            // will drive the date formatting.
            JsonSaveOptions jsonOptions = new JsonSaveOptions();

            // Export the whole used range of the first worksheet
            string json = sheet.Cells.MaxDisplayRange.ToJson(jsonOptions);

            // -----------------------------------------------------------------
            // 4. Write JSON to a file and display it
            // -----------------------------------------------------------------
            string outputPath = Path.Combine(Environment.CurrentDirectory, "output.json");
            File.WriteAllText(outputPath, json);

            Console.WriteLine("JSON exported successfully:");
            Console.WriteLine(json);
            Console.WriteLine($"\nFile saved to: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred:");
            Console.Error.WriteLine(ex.Message);
        }
    }
}
