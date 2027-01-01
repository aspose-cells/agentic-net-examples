// Title: Remove workbook and worksheet write protection and clear shared flag with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# remove workbook protection without password | C# code to unprotect shared Excel workbook using Aspose.Cells | How to clear the shared flag in an Excel file with Aspose.Cells .NET | Save an unprotected Excel workbook in a specific format using Aspose.Cells C# | Programmatically remove worksheet protection with Aspose.Cells
// Tags: Aspose.Cells workbook unprotect C# | Aspose.Cells clear shared workbook setting | Aspose.Cells worksheet unprotect method | Aspose.Cells save workbook without protection | Aspose.Cells map file extension to SaveFormat

using System;
using System.IO;
using Aspose.Cells;

namespace RemoveWriteProtection
{
    // The example validates command‑line arguments, loads an Excel file with Aspose.Cells, removes workbook‑level protection using an optional password, iterates through all worksheets to unprotect them, clears the shared workbook flag if it is set, determines the appropriate SaveFormat from the output file extension, and saves the resulting unprotected workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Insufficient arguments.");
                Console.WriteLine("Usage: RemoveWriteProtection.exe <inputFile> <outputFile> [password]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];
            string password = args.Length >= 3 ? args[2] : string.Empty; // empty string for no‑password protection

            // Verify input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // -------------------------------------------------
                // 1. Remove workbook level protection (if any)
                // -------------------------------------------------
                try
                {
                    workbook.Unprotect(password);
                    Console.WriteLine("Workbook protection removed.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Warning: Unable to unprotect workbook. {ex.Message}");
                }

                // -------------------------------------------------
                // 2. Remove worksheet level protection (if any)
                // -------------------------------------------------
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    if (sheet.IsProtected)
                    {
                        try
                        {
                            if (string.IsNullOrEmpty(password))
                                sheet.Unprotect(); // no‑password protection
                            else
                                sheet.Unprotect(password);

                            Console.WriteLine($"Worksheet \"{sheet.Name}\" protection removed.");
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Warning: Unable to unprotect worksheet \"{sheet.Name}\". {ex.Message}");
                        }
                    }
                }

                // -------------------------------------------------
                // 3. Remove shared workbook flag (if the workbook is shared)
                // -------------------------------------------------
                try
                {
                    // The shared flag is accessed via Workbook.Settings.Shared
                    if (workbook.Settings.Shared)
                    {
                        workbook.Settings.Shared = false;
                        Console.WriteLine("Shared workbook flag cleared.");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Warning: Unable to modify shared workbook flag. {ex.Message}");
                }

                // -------------------------------------------------
                // 4. Save the unprotected workbook
                // -------------------------------------------------
                try
                {
                    SaveFormat saveFormat = GetSaveFormatFromExtension(Path.GetExtension(outputPath));
                    workbook.Save(outputPath, saveFormat);
                    Console.WriteLine($"Workbook saved without protection to \"{outputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error saving workbook: {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Fatal error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static SaveFormat GetSaveFormatFromExtension(string extension)
        {
            if (string.IsNullOrWhiteSpace(extension))
                return SaveFormat.Xlsx;

            switch (extension.TrimStart('.').ToLowerInvariant())
            {
                case "xls":
                    return SaveFormat.Excel97To2003;
                case "xlsx":
                    return SaveFormat.Xlsx;
                case "xlsm":
                    return SaveFormat.Xlsm;
                case "xlsb":
                    return SaveFormat.Xlsb;
                case "csv":
                    return SaveFormat.Csv;
                case "ods":
                    return SaveFormat.Ods;
                default:
                    return SaveFormat.Xlsx;
            }
        }
    }
}
