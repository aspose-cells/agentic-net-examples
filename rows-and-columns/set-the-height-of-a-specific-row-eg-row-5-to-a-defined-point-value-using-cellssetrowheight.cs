// Title: How to set the height of row 5 to a specific point value using Aspose.Cells SetRowHeight in C#
// Common Searches: C# Aspose.Cells set row 5 height to 30 points | Using Aspose.Cells SetRowHeight to adjust a specific row in Excel | Aspose.Cells zero‑based row index how to set height in C# | Set Excel row height in points with Aspose.Cells library | Save workbook after changing row height with Aspose.Cells C#
// Tags: Aspose.Cells SetRowHeight API C# | set Excel row height in points using Aspose.Cells | zero‑based row indexing in Aspose.Cells worksheets | save workbook as Xlsx after row height modification | write cell value after adjusting row height with Aspose.Cells

using System;
using Aspose.Cells;

namespace RowHeightDemo
{
    // The example creates a new workbook, accesses the first worksheet, and uses the Cells.SetRowHeight method with a zero‑based index (4) to set row 5’s height to 30 points. It then writes a label into cell A5, saves the file as RowHeightDemo.xlsx, and prints status messages while handling any exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (default format is XLSX)
                Workbook workbook = new Workbook();

                // Access the first worksheet (index 0)
                Worksheet worksheet = workbook.Worksheets[0];

                // Define the target row (row 5 in Excel is index 4 because the API is zero‑based)
                int targetRowIndex = 4;

                // Define the desired height in points (e.g., 30 points)
                double desiredHeight = 30.0;

                // Set the row height using the Cells collection
                // The SetRowHeight method expects the row index and the height in points.
                worksheet.Cells.SetRowHeight(targetRowIndex, desiredHeight);

                // Optional: Write a sample value into the row to visualize the height change
                worksheet.Cells["A5"].PutValue("Row 5 height set to 30 points");

                // Save the workbook to a file in the same directory as the executable
                string outputPath = "RowHeightDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Row {targetRowIndex + 1} height successfully set to {desiredHeight} points.");
                Console.WriteLine($"Workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing
                Console.WriteLine("An error occurred while setting row height:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
