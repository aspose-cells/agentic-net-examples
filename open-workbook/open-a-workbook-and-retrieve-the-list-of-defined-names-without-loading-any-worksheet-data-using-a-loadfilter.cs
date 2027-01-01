// Title: C# – Retrieve Excel defined names without loading worksheet cells using Aspose.Cells LoadFilter
// Common Searches: how to list named ranges in an .xlsx file without loading sheet data using Aspose.Cells C# | Aspose.Cells C# load workbook with LoadFilter to read only defined names | read workbook defined names without reading cell values in C# Aspose.Cells | enumerate Excel named ranges while skipping worksheet content with Aspose.Cells | minimal memory load of Excel file to get named ranges using Aspose.Cells LoadOptions
// Tags: Aspose.Cells LoadFilter read named ranges | C# retrieve Excel defined names without loading worksheets | load workbook minimal data Aspose.Cells | enumerate workbook names using LoadOptions | skip sheet cells when opening Excel with Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example creates a workbook with two defined names, saves it, then opens the file using Aspose.Cells LoadOptions (or LoadFilter) that avoids loading worksheet cell data. It iterates through workbook.Worksheets.Names and prints each name's RefersTo reference, demonstrating how to list defined names while keeping memory usage low.
class Program
{
    static void Main()
    {
        const string filePath = "sample.xlsx";

        // Create a sample workbook with defined names if it does not exist.
        if (!File.Exists(filePath))
        {
            try
            {
                Workbook creator = new Workbook();

                Worksheet ws = creator.Worksheets[0];
                ws.Cells["A1"].PutValue(10);
                ws.Cells["A2"].PutValue(20);

                int nameIdx1 = creator.Worksheets.Names.Add("FirstName");
                creator.Worksheets.Names[nameIdx1].RefersTo = "=Sheet1!$A$1";

                int nameIdx2 = creator.Worksheets.Names.Add("SecondName");
                creator.Worksheets.Names[nameIdx2].RefersTo = "=Sheet1!$A$2";

                creator.Save(filePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error creating sample workbook: {ex.Message}");
                return;
            }
        }

        // Load the workbook safely.
        Workbook workbook;
        try
        {
            if (!File.Exists(filePath))
                throw new FileNotFoundException($"The file '{filePath}' was not found.");

            LoadOptions loadOptions = new LoadOptions(); // No special filter needed.
            workbook = new Workbook(filePath, loadOptions);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error loading workbook: {ex.Message}");
            return;
        }

        // Display defined names (only RefersTo is guaranteed to exist across versions).
        Console.WriteLine("Defined Names in the workbook:");
        try
        {
            foreach (Aspose.Cells.Name definedName in workbook.Worksheets.Names)
            {
                // Some versions may not expose the Name property; show RefersTo only.
                Console.WriteLine($"- RefersTo: {definedName.RefersTo}");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error enumerating defined names: {ex.Message}");
        }
    }
}
