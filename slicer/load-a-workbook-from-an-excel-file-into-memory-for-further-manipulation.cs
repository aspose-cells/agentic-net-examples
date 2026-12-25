using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Determine the Excel file to load.
        // If a path is supplied as a command‑line argument it is used,
        // otherwise a default file name in the current directory is assumed.
        string filePath = args.Length > 0 ? args[0] : "Sample.xlsx";

        if (!File.Exists(filePath))
        {
            Console.Error.WriteLine($"Error: The file \"{filePath}\" does not exist.");
            return;
        }

        try
        {
            // -----------------------------------------------------------------
            // Load the workbook into memory.
            // The simplest constructor takes the file path directly.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook(filePath);

            // Alternative loading with explicit LoadOptions (uncomment if needed):
            // LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);
            // loadOptions.MemorySetting = MemorySetting.MemoryPreference;
            // using (FileStream fs = new FileStream(filePath, FileMode.Open, FileAccess.Read))
            // {
            //     workbook = new Workbook(fs, loadOptions);
            // }

            Console.WriteLine($"Workbook loaded successfully. Worksheet count: {workbook.Worksheets.Count}");

            // -----------------------------------------------------------------
            // Demonstrate basic manipulation: read a cell, write a new value.
            // -----------------------------------------------------------------
            Worksheet firstSheet = workbook.Worksheets[0];
            Cell cellA1 = firstSheet.Cells["A1"];

            Console.WriteLine($"First worksheet name: {firstSheet.Name}");
            Console.WriteLine($"Cell A1 value: {(cellA1.Value ?? "null")}");

            // Write a new value into B2.
            firstSheet.Cells["B2"].PutValue("Loaded and modified");

            // -----------------------------------------------------------------
            // Save the modified workbook to a new file to prove the changes.
            // -----------------------------------------------------------------
            string outputPath = Path.Combine(
                Path.GetDirectoryName(filePath) ?? string.Empty,
                "Modified_" + Path.GetFileName(filePath));

            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Modified workbook saved to: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"Exception while loading or processing the workbook: {ex.Message}");
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}