// Title: Hide a named range from the Name Manager in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# hide named range from Name Manager | set IsVisible false for a named range using Aspose.Cells .NET | make a named range invisible in an Excel workbook with Aspose.Cells | remove a name entry from the Name Manager programmatically in C# | Aspose.Cells example to hide a Name object
// Tags: Aspose.Cells hide named range | Name.IsVisible property Aspose.Cells | Excel named range visibility .NET | Aspose.Cells workbook hide name manager entry | C# set named range invisible

using System;
using Aspose.Cells;

// The example creates a workbook, defines a named range "PriceRange" for cells B2:B3, sets its Name.IsVisible property to false to hide it from the Name Manager, and saves the file as HiddenNamedRange.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Fill sample data
            sheet.Cells["A1"].PutValue("Item");
            sheet.Cells["B1"].PutValue("Price");
            sheet.Cells["A2"].PutValue("Apple");
            sheet.Cells["B2"].PutValue(2.5);
            sheet.Cells["A3"].PutValue("Orange");
            sheet.Cells["B3"].PutValue(1.8);

            // Define a named range covering the price column (B2:B3)
            Aspose.Cells.Range priceRange = sheet.Cells.CreateRange("B2:B3");
            priceRange.Name = "PriceRange";

            // Retrieve the Name object from the workbook's Names collection
            Name priceName = workbook.Worksheets.Names["PriceRange"];

            // Hide the named range from the Name Manager
            priceName.IsVisible = false;

            // Verify visibility
            Console.WriteLine($"Named range 'PriceRange' visibility set to: {priceName.IsVisible}");

            // Save the workbook
            string outFile = "HiddenNamedRange.xlsx";
            workbook.Save(outFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outFile}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
