// Title: C# example: Delete blank rows and columns from the first worksheet using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# delete empty rows and columns in the first worksheet | How to remove blank rows and columns from an Excel workbook with Aspose.Cells for .NET | C# code to clean up gaps using Aspose.Cells DeleteBlankRows and DeleteBlankColumns | Example of DeleteBlankRowsAndColumns method on the first worksheet in Aspose.Cells | Remove empty rows and columns from a sheet using Aspose.Cells C# API
// Tags: Aspose.Cells DeleteBlankRows C# | Aspose.Cells DeleteBlankColumns C# | remove empty rows Aspose.Cells .NET | clean worksheet blanks Aspose.Cells | first worksheet blank row removal Aspose.Cells

using System;
using Aspose.Cells;

namespace DeleteBlankRowsAndColumnsDemo
{
    // The sample creates a new Workbook, populates cells A1, C1, A2, C2, A5, and C5 leaving blank rows and columns, then calls worksheet.Cells.DeleteBlankRows() and worksheet.Cells.DeleteBlankColumns() to purge the empty rows and columns before saving the workbook as output.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "DemoSheet";

                // Populate the worksheet with data leaving blank rows and columns
                worksheet.Cells["A1"].PutValue("ID");
                worksheet.Cells["C1"].PutValue("Name");
                worksheet.Cells["A2"].PutValue(1);
                worksheet.Cells["C2"].PutValue("Alice");
                worksheet.Cells["A5"].PutValue(2);
                worksheet.Cells["C5"].PutValue("Bob");

                Console.WriteLine("Workbook created with intentional blank rows and columns.");

                // Delete empty rows and columns
                worksheet.Cells.DeleteBlankRows();
                worksheet.Cells.DeleteBlankColumns();

                Console.WriteLine("Blank rows and columns deleted.");

                // Save the resulting workbook
                string outputPath = "output.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
