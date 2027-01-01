// Title: How to batch set the Built‑In Language property to en‑GB for all Excel and CSV files in a folder using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells batch set workbook language to en-GB for all files in a directory | update built‑in document property Language for multiple Excel workbooks with Aspose.Cells | process every .xlsx and .csv in a folder and change language property using Aspose.Cells .NET | automate setting Excel file language to British English with Aspose.Cells in C# | script to iterate over Excel files and set BuiltInDocumentProperties.Language via Aspose.Cells
// Tags: batch update workbook language Aspose.Cells | set built‑in document property Language C# | process multiple Excel files Aspose.Cells | preserve original file format when saving Aspose.Cells | determine SaveFormat from file extension Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Properties;

// The C# program scans a specified folder for supported Excel and CSV files, loads each workbook with Aspose.Cells, sets the BuiltInDocumentProperties.Language to "en-GB", selects the correct SaveFormat based on the file extension, and saves the workbook back preserving its original format.
class Program
{
    static void Main(string[] args)
    {
        // Determine the folder to process.
        string folderPath;
        if (args.Length > 0)
        {
            folderPath = args[0];
        }
        else
        {
            Console.WriteLine("Please provide the folder path containing workbooks as the first argument.");
            return;
        }

        if (!Directory.Exists(folderPath))
        {
            Console.WriteLine($"The folder \"{folderPath}\" does not exist.");
            return;
        }

        // Supported workbook extensions.
        string[] extensions = new[] { ".xls", ".xlsx", ".xlsm", ".xlsb", ".csv" };

        // Get all files with supported extensions.
        var files = Directory.GetFiles(folderPath, "*.*", SearchOption.TopDirectoryOnly);
        int processedCount = 0;
        foreach (var file in files)
        {
            if (Array.IndexOf(extensions, Path.GetExtension(file).ToLowerInvariant()) < 0)
                continue; // Skip unsupported files.

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(file);

                // Set the Language built‑in property.
                workbook.BuiltInDocumentProperties.Language = "en-GB";

                // Save back to the same file (preserving original format).
                SaveFormat format = GetSaveFormat(file);
                workbook.Save(file, format);

                Console.WriteLine($"Successfully updated language for \"{Path.GetFileName(file)}\".");
                processedCount++;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error processing \"{Path.GetFileName(file)}\": {ex.Message}");
            }
        }

        Console.WriteLine($"Processing complete. {processedCount} file(s) updated.");
    }

    private static SaveFormat GetSaveFormat(string filePath)
    {
        string ext = Path.GetExtension(filePath).ToLowerInvariant();
        return ext switch
        {
            ".xls"  => SaveFormat.Excel97To2003,
            ".xlsx" => SaveFormat.Xlsx,
            ".xlsm" => SaveFormat.Xlsm,
            ".xlsb" => SaveFormat.Xlsb,
            ".csv"  => SaveFormat.Csv,
            _       => SaveFormat.Xlsx // Fallback; should never reach here due to earlier filter.
        };
    }
}
