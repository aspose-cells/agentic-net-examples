// Title: How to load an Excel workbook and read the address of a specific cell range (A1:C5) using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells load workbook and get address of range A1:C5 | Retrieve Excel range address string with Aspose.Cells .NET API | How to use Worksheet.Cells.CreateRange to obtain range address in C# | Aspose.Cells get range address without iterating cells | Read address of a defined range from an existing .xlsx file using Aspose.Cells
// Tags: Aspose.Cells load workbook .NET | Worksheet.Cells.CreateRange example | Excel range address property C# | Aspose.Cells get range address string | Read range address from .xlsx file

using System;
using System.IO;
using Aspose.Cells;

// The sample program loads an existing Excel file (or creates one if missing), accesses the first worksheet, creates a range covering cells A1:C5 with Worksheet.Cells.CreateRange, reads the range's Address property to obtain the string "A1:C5", and prints the address to the console.
class Program
{
    static void Main()
    {
        // Path to the Excel file.
        string workbookPath = "sample.xlsx";

        // Ensure the workbook exists; create a simple one if missing.
        if (!File.Exists(workbookPath))
        {
            Console.WriteLine($"File \"{workbookPath}\" not found. Creating a new workbook for demonstration.");
            Workbook tempWorkbook = new Workbook();
            Worksheet tempSheet = tempWorkbook.Worksheets[0];

            // Populate some sample data.
            tempSheet.Cells["A1"].PutValue("Demo");
            tempSheet.Cells["B2"].PutValue(123);
            tempSheet.Cells["C3"].PutValue(DateTime.Now);

            // Save the temporary workbook.
            tempWorkbook.Save(workbookPath, SaveFormat.Xlsx);
            Console.WriteLine($"Created workbook \"{workbookPath}\".");
        }

        try
        {
            // Load the workbook.
            Workbook workbook = new Workbook(workbookPath);
            Console.WriteLine($"Workbook \"{workbookPath}\" loaded successfully.");

            // Access the first worksheet.
            Worksheet worksheet = workbook.Worksheets[0];

            // Create a range representing cells A1:C5.
            // Use the fully qualified Aspose.Cells.Range to avoid ambiguity with System.Range.
            Aspose.Cells.Range range = worksheet.Cells.CreateRange("A1:C5");

            // Get the address string of the range.
            string address = range.Address; // Returns "A1:C5"

            // Output the address.
            Console.WriteLine($"The address of the range is: {address}");
        }
        catch (Exception ex)
        {
            // Report any runtime errors.
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
