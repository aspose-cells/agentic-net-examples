// Title: Load an Excel workbook from a MemoryStream, modify a cell formula, recalculate and save back to the same stream with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# load Excel file from MemoryStream and edit a cell formula | change formula in a specific cell and recalculate all formulas using Aspose.Cells | save updated workbook to the original MemoryStream with Aspose.Cells .NET | recalculate workbook after modifying a formula in an in‑memory Excel file | verify that a modified formula is persisted after saving to MemoryStream in C#
// Tags: load Excel file from MemoryStream Aspose.Cells | modify cell formula programmatically Aspose.Cells | calculate all workbook formulas Aspose.Cells | persist workbook to same MemoryStream Aspose.Cells | validate formula persistence Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example creates a sample Excel workbook, writes it to a MemoryStream, loads the workbook from that stream, changes the formula in cell B4, recalculates all formulas, clears the original stream, saves the updated workbook back into the same MemoryStream, and finally reloads the stream to confirm that the new formula was saved.
class Program
{
    static void Main()
    {
        // ------------------------------------------------------------
        // 1. Create a sample workbook and write it into a MemoryStream.
        // ------------------------------------------------------------
        MemoryStream stream = new MemoryStream();
        CreateSampleWorkbook(stream);

        // ------------------------------------------------------------
        // 2. Load the workbook from the same MemoryStream.
        // ------------------------------------------------------------
        stream.Position = 0; // reset for reading
        Workbook workbook;
        try
        {
            workbook = new Workbook(stream);
        }
        catch (Exception ex)
        {
            Console.WriteLine("Error loading workbook from stream: " + ex.Message);
            return;
        }

        // ------------------------------------------------------------
        // 3. Modify a specific formula (cell B4 in this example).
        // ------------------------------------------------------------
        Worksheet worksheet = workbook.Worksheets[0];
        Cell targetCell = worksheet.Cells["B4"];
        if (targetCell == null)
        {
            Console.WriteLine("Cell B4 not found.");
        }
        else
        {
            Console.WriteLine("Original formula in B4: " + targetCell.Formula);
            // Change the formula to a new expression.
            targetCell.Formula = "=SUM(B2:B4)";
            Console.WriteLine("Modified formula in B4: " + targetCell.Formula);
        }

        // ------------------------------------------------------------
        // 4. Recalculate all formulas so the workbook reflects the change.
        // ------------------------------------------------------------
        try
        {
            workbook.CalculateFormula();
        }
        catch (Exception ex)
        {
            Console.WriteLine("Error calculating formulas: " + ex.Message);
            return;
        }

        // ------------------------------------------------------------
        // 5. Save the workbook back into the same MemoryStream.
        // ------------------------------------------------------------
        stream.SetLength(0); // clear existing content
        try
        {
            workbook.Save(stream, SaveFormat.Xlsx);
        }
        catch (Exception ex)
        {
            Console.WriteLine("Error saving workbook to stream: " + ex.Message);
            return;
        }

        // ------------------------------------------------------------
        // 6. Verify the saved content by loading it again.
        // ------------------------------------------------------------
        stream.Position = 0;
        Workbook verificationWb;
        try
        {
            verificationWb = new Workbook(stream);
        }
        catch (Exception ex)
        {
            Console.WriteLine("Error reloading workbook for verification: " + ex.Message);
            return;
        }

        string savedFormula = verificationWb.Worksheets[0].Cells["B4"].Formula;
        Console.WriteLine("Verified saved formula in B4: " + savedFormula);
    }

    // Helper method to create a simple workbook with a formula in B4.
    static void CreateSampleWorkbook(MemoryStream stream)
    {
        Workbook wb = new Workbook();
        Worksheet ws = wb.Worksheets[0];
        Cells cells = ws.Cells;

        cells["A1"].PutValue("Item");
        cells["B1"].PutValue("Price");
        cells["A2"].PutValue("Apple");
        cells["B2"].PutValue(2.5);
        cells["A3"].PutValue("Orange");
        cells["B3"].PutValue(1.8);
        cells["A4"].PutValue("Total:");
        cells["B4"].Formula = "=SUM(B2:B3)";

        // Calculate the initial formula so the workbook has a value.
        wb.CalculateFormula();

        // Save to the provided stream.
        wb.Save(stream, SaveFormat.Xlsx);
        stream.Position = 0; // reset for the caller to read from the beginning.
    }
}
