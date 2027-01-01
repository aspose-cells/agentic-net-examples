// Title: Validate named ranges in an Excel workbook for broken references with Aspose.Cells for .NET (C#)
// Common Searches: how to validate named ranges in an Excel file using Aspose.Cells C# | C# code to find broken named range references with Aspose.Cells | detect invalid named ranges in a workbook using Aspose.Cells for .NET | generate a report of invalid named ranges in Excel via Aspose.Cells C# | Aspose.Cells example for checking named range integrity in a spreadsheet
// Tags: named range validation Aspose.Cells | broken named range detection .NET | named range integrity check Excel | named range resolution Aspose.Cells | validation report generation .NET

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

// The sample loads an Excel workbook, retrieves all defined names (named ranges and tables) with GetNamedRangesAndTables, and validates each by re‑resolving it, confirming the worksheet exists, the address is within sheet limits, and the top‑left cell can be accessed. Invalid named ranges are listed in the console and written to a text report placed alongside the source file.
class Program
{
    static void Main(string[] args)
    {
        // -----------------------------------------------------------------
        // 1. Resolve input file
        // -----------------------------------------------------------------
        string inputPath;
        if (args.Length > 0 && File.Exists(args[0]))
        {
            inputPath = args[0];
        }
        else
        {
            Console.Write("Enter the full path to the Excel workbook: ");
            inputPath = Console.ReadLine()?.Trim('"');
            if (string.IsNullOrWhiteSpace(inputPath) || !File.Exists(inputPath))
            {
                Console.WriteLine("File not found. Exiting.");
                return;
            }
        }

        // -----------------------------------------------------------------
        // 2. Load workbook
        // -----------------------------------------------------------------
        Workbook workbook;
        try
        {
            workbook = new Workbook(inputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to load workbook: {ex.Message}");
            return;
        }

        // -----------------------------------------------------------------
        // 3. Retrieve all defined names (named ranges & tables)
        // -----------------------------------------------------------------
        AsposeRange[] allRanges = null;
        try
        {
            allRanges = workbook.Worksheets.GetNamedRangesAndTables();
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error retrieving named ranges: {ex.Message}");
            return;
        }

        if (allRanges == null || allRanges.Length == 0)
        {
            Console.WriteLine("No named ranges or tables were found in the workbook.");
            return;
        }

        // -----------------------------------------------------------------
        // 4. Validate each named range
        // -----------------------------------------------------------------
        List<string> invalidNames = new List<string>();
        foreach (AsposeRange namedRange in allRanges)
        {
            string name = namedRange.Name ?? "<unnamed>";
            bool isValid = true;

            // 4a. Try to resolve the name again via GetRangeByName – if it returns null,
            // the reference is broken (e.g., external reference, malformed address).
            try
            {
                AsposeRange resolved = workbook.Worksheets.GetRangeByName(name);
                if (resolved == null)
                {
                    isValid = false;
                }
                else
                {
                    // 4b. Verify that the underlying worksheet exists.
                    Worksheet ws = resolved.Worksheet;
                    if (ws == null)
                    {
                        isValid = false;
                    }
                    else
                    {
                        // 4c. Verify that the address points to cells inside the worksheet limits.
                        int firstRow = resolved.FirstRow;
                        int firstCol = resolved.FirstColumn;
                        int rowCount = resolved.RowCount;
                        int colCount = resolved.ColumnCount;

                        if (firstRow < 0 || firstCol < 0 || rowCount <= 0 || colCount <= 0)
                        {
                            isValid = false;
                        }
                        else
                        {
                            // Attempt to access the top‑left cell – any exception means the address is illegal.
                            try
                            {
                                Cell testCell = ws.Cells[firstRow, firstCol];
                                // No further checks needed; the cell object always exists even if empty.
                            }
                            catch
                            {
                                isValid = false;
                            }
                        }
                    }
                }
            }
            catch
            {
                // Any unexpected exception while resolving the name marks it as invalid.
                isValid = false;
            }

            if (!isValid)
            {
                invalidNames.Add(name);
                Console.WriteLine($"Invalid named range detected: \"{name}\" (RefersTo: {namedRange.RefersTo})");
            }
        }

        // -----------------------------------------------------------------
        // 5. Summary output
        // -----------------------------------------------------------------
        Console.WriteLine();
        Console.WriteLine("=== Validation Summary ===");
        if (invalidNames.Count == 0)
        {
            Console.WriteLine("All named ranges reference existing cells.");
        }
        else
        {
            Console.WriteLine($"Total invalid named ranges: {invalidNames.Count}");
            foreach (string n in invalidNames)
            {
                Console.WriteLine($" - {n}");
            }
        }

        // Optional: write a simple text report next to the source file.
        try
        {
            string reportPath = Path.Combine(
                Path.GetDirectoryName(inputPath) ?? Environment.CurrentDirectory,
                Path.GetFileNameWithoutExtension(inputPath) + "_NamedRangeValidationReport.txt");

            using (StreamWriter sw = new StreamWriter(reportPath, false))
            {
                sw.WriteLine("Named Range Validation Report");
                sw.WriteLine($"Workbook: {Path.GetFileName(inputPath)}");
                sw.WriteLine($"Generated: {DateTime.Now}");
                sw.WriteLine();

                if (invalidNames.Count == 0)
                {
                    sw.WriteLine("All named ranges are valid.");
                }
                else
                {
                    sw.WriteLine($"Invalid named ranges ({invalidNames.Count}):");
                    foreach (string n in invalidNames)
                    {
                        sw.WriteLine($" - {n}");
                    }
                }
            }

            Console.WriteLine($"Report written to: {reportPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to write report file: {ex.Message}");
        }
    }
}
