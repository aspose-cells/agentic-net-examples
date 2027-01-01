// Title: How to create a workbook‑scoped named range that references an external Excel file using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# add workbook scoped named range pointing to another workbook | set external reference for a named range with Aspose.Cells .NET | create named range that refers to a range in an external .xlsx using Aspose.Cells | Aspose.Cells example for external workbook reference in a named range | C# code to define a named range referencing an external workbook with Aspose.Cells
// Tags: workbook scoped named range Aspose.Cells | external reference syntax Aspose.Cells | RefersTo property usage Aspose.Cells | add named range to Worksheets.Names Aspose.Cells | create external workbook for range Aspose.Cells | C# Aspose.Cells external named range example

using System;
using System.IO;
using Aspose.Cells;

// The sample ensures an external workbook (ExternalData.xlsx) exists, creates a main workbook, adds a workbook‑scoped named range called "ExternalDataRange" to the main workbook's Names collection, sets its RefersTo property to an Excel‑style external reference (='[ExternalData.xlsx]Sheet1'!$A$1:$B$5), and saves the result as MainWorkbookWithExternalRange.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // Step 1: Prepare an external workbook that will be referenced.
            // -----------------------------------------------------------------
            string externalFileName = "ExternalData.xlsx";
            string externalFullPath = Path.GetFullPath(externalFileName);
            EnsureExternalWorkbookExists(externalFullPath);

            // -----------------------------------------------------------------
            // Step 2: Create the main workbook where the named range will live.
            // -----------------------------------------------------------------
            Workbook mainWorkbook = new Workbook();

            // -----------------------------------------------------------------
            // Step 3: Define a workbook‑scoped named range that points to a range
            //         in the external workbook. The reference string follows Excel's
            //         external reference syntax: ='[FileName]SheetName'!$A$1:$B$5
            // -----------------------------------------------------------------
            string externalReference = $"='[{Path.GetFileName(externalFullPath)}]Sheet1'!$A$1:$B$5";

            // Add the named range to the workbook's Names collection (workbook‑scoped).
            // In some Aspose.Cells versions Add takes only the name; the reference is set afterwards.
            int nameIndex = mainWorkbook.Worksheets.Names.Add("ExternalDataRange");
            Name namedRange = mainWorkbook.Worksheets.Names[nameIndex];
            namedRange.RefersTo = externalReference;
            Console.WriteLine($"Named range 'ExternalDataRange' added at index {nameIndex}.");
            Console.WriteLine($"Reference: {externalReference}");

            // -----------------------------------------------------------------
            // Step 4: Save the main workbook.
            // -----------------------------------------------------------------
            string outputFile = "MainWorkbookWithExternalRange.xlsx";
            mainWorkbook.Save(outputFile, SaveFormat.Xlsx);
            Console.WriteLine($"Main workbook saved to '{outputFile}'.");
        }
        catch (Exception ex)
        {
            // Report any unexpected errors.
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }

    /// <param name="fullPath">Full file path of the external workbook.</param>
    private static void EnsureExternalWorkbookExists(string fullPath)
    {
        try
        {
            if (File.Exists(fullPath))
            {
                Console.WriteLine($"External workbook already exists at '{fullPath}'.");
                return;
            }

            // Create a new workbook with a single worksheet named "Sheet1".
            Workbook externalWb = new Workbook();
            Worksheet sheet = externalWb.Worksheets[0];
            sheet.Name = "Sheet1";

            // Populate some sample data in the range A1:B5.
            for (int row = 0; row < 5; row++)
            {
                sheet.Cells[row, 0].PutValue($"Item{row + 1}");
                sheet.Cells[row, 1].PutValue((row + 1) * 10);
            }

            // Save the external workbook.
            externalWb.Save(fullPath, SaveFormat.Xlsx);
            Console.WriteLine($"Created external workbook at '{fullPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to ensure external workbook exists: {ex.Message}");
            throw;
        }
    }
}
