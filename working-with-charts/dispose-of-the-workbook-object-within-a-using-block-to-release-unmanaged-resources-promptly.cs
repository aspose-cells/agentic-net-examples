// Title: Use a C# using block to automatically dispose an Aspose.Cells Workbook and release unmanaged resources
// Common Searches: C# using statement to dispose Aspose.Cells Workbook after saving | how to ensure Workbook.Dispose is called in Aspose.Cells C# | release unmanaged resources with Aspose.Cells workbook using block | auto cleanup Aspose.Cells workbook resources in .NET | best practice for disposing Aspose.Cells Workbook in C#
// Tags: Aspose.Cells workbook disposal pattern | C# using block for Aspose.Cells | automatic Workbook.Dispose Aspose.Cells | unmanaged resource cleanup Aspose.Cells | save and release Excel workbook Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example creates an Aspose.Cells Workbook inside a C# using block, fills a worksheet with data and a SUM formula, saves the file as DisposedWorkbook.xlsx, and relies on the using block to call Workbook.Dispose automatically, ensuring unmanaged resources are freed when the block ends.
class Program
{
    static void Main()
    {
        // Define the output file path
        string outputPath = "DisposedWorkbook.xlsx";

        // Ensure the directory for the output file exists
        string outputDirectory = Path.GetDirectoryName(Path.GetFullPath(outputPath));
        if (!Directory.Exists(outputDirectory))
        {
            Directory.CreateDirectory(outputDirectory);
        }

        // The using block guarantees that Workbook.Dispose() is called automatically
        using (Workbook workbook = new Workbook())
        {
            // Access the default worksheet and give it a friendly name
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "DemoSheet";

            // Populate some sample data
            sheet.Cells["A1"].PutValue("Product");
            sheet.Cells["B1"].PutValue("Quantity");
            sheet.Cells["A2"].PutValue("Apples");
            sheet.Cells["B2"].PutValue(12);
            sheet.Cells["A3"].PutValue("Oranges");
            sheet.Cells["B3"].PutValue(8);

            // Add a simple formula to calculate total quantity
            sheet.Cells["B4"].Formula = "=SUM(B2:B3)";
            workbook.CalculateFormula();

            // Save the workbook to the specified file
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook successfully saved to: {outputPath}");
        }

        // At this point the Workbook instance has been disposed
        Console.WriteLine("Workbook object has been disposed after exiting the using block.");
    }
}
