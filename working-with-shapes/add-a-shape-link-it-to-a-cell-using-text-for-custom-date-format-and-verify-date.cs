// Title: Add a rectangle shape linked to a cell via the TEXT function for custom date formatting and validate the displayed date with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# link shape text to a cell using TEXT formula | display formatted date inside an Excel shape with Aspose.Cells | verify that a shape shows the same date as a worksheet cell in C# | calculate formulas so shape text is evaluated in Aspose.Cells .NET | save workbook with a shape containing a custom date format using Aspose.Cells
// Tags: shape TEXT formula linking to worksheet cell Aspose.Cells | formatted date display in Excel shape C# | formula calculation for shape text Aspose.Cells | date parsing from shape text verification C# | export workbook with linked shape Aspose.Cells Xlsx

using System;
using System.Globalization;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeLinkDateDemo
{
    // The example creates a new workbook, writes a specific DateTime to cell A1, adds a rectangle shape, sets its Text property to the Excel TEXT formula ("=TEXT(A1,\"dd-MMM-yyyy\")"), forces formula calculation, reads the evaluated shape text, parses it back to a DateTime, compares it with the original date to confirm correctness, and finally saves the workbook as an .xlsx file.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // ------------------------------------------------------------
            // 1. Put a known date value into cell A1
            // ------------------------------------------------------------
            DateTime originalDate = new DateTime(2023, 12, 31);
            // Excel stores dates as numbers; PutValue will handle DateTime correctly
            sheet.Cells["A1"].PutValue(originalDate);

            // ------------------------------------------------------------
            // 2. Add a rectangle shape that will display the formatted date
            // ------------------------------------------------------------
            // Parameters: upperLeftRow, upperLeftColumn, upperLeftRowOffset, upperLeftColumnOffset, width, height
            Shape shape = sheet.Shapes.AddRectangle(2, 0, 0, 0, 200, 50);

            // Set a custom text that links to the cell using the TEXT function
            // The TEXT function formats the date as "dd-MMM-yyyy"
            shape.Text = "=TEXT(A1,\"dd-MMM-yyyy\")";

            // ------------------------------------------------------------
            // 3. Calculate all formulas so the shape text is evaluated
            // ------------------------------------------------------------
            workbook.CalculateFormula();

            // ------------------------------------------------------------
            // 4. Retrieve the evaluated text from the shape
            // ------------------------------------------------------------
            string shapeText = shape.Text;
            Console.WriteLine($"Shape evaluated text: {shapeText}");

            // ------------------------------------------------------------
            // 5. Verify that the shape text represents the same date as the original cell
            // ------------------------------------------------------------
            bool verificationPassed = false;
            try
            {
                DateTime parsedDate = DateTime.ParseExact(shapeText, "dd-MMM-yyyy", CultureInfo.InvariantCulture);
                verificationPassed = parsedDate.Date == originalDate.Date;
                Console.WriteLine($"Parsed date from shape: {parsedDate:yyyy-MM-dd}");
            }
            catch (FormatException fe)
            {
                Console.WriteLine($"Failed to parse shape text as date: {fe.Message}");
            }

            Console.WriteLine(verificationPassed
                ? "Verification succeeded: shape displays the correct formatted date."
                : "Verification failed: shape does not display the expected date.");

            // ------------------------------------------------------------
            // 6. Save the workbook for visual inspection (optional)
            // ------------------------------------------------------------
            string outputPath = "ShapeLinkDate.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
    }
}
