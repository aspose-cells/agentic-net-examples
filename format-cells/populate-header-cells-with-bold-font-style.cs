// Title: Create a bold‑styled header row in an Excel worksheet using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells how to make the first row of an Excel sheet bold | set bold font and gray background for header cells with Aspose.Cells .NET | apply centered bold style to Excel header row using Aspose.Cells API | auto‑fit columns after styling header row in Aspose.Cells C# example | create styled table header in Excel workbook with Aspose.Cells for .NET
// Tags: Aspose.Cells set header cell font bold | Aspose.Cells apply background color to header row | Aspose.Cells center align header cells | Aspose.Cells auto fit columns after styling | Aspose.Cells create styled Excel header C# | Aspose.Cells workbook header formatting

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using System.Drawing;

namespace HeaderBoldDemo
{
    // The example creates a new workbook, writes header values to the first row, defines a style with a bold black font, light‑gray background, and centered alignment, applies this style to each header cell, auto‑fits the columns, and saves the file as HeaderBoldDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Define header values
                string[] headers = { "ID", "Name", "Date", "Amount", "Status" };

                // Populate header cells in the first row and apply bold style
                for (int col = 0; col < headers.Length; col++)
                {
                    // Put header text
                    cells[0, col].PutValue(headers[col]);

                    // Create a style for the cell
                    Style headerStyle = workbook.CreateStyle();
                    headerStyle.Font.IsBold = true;               // Set bold
                    headerStyle.Font.Color = Color.Black;         // Optional: set font color
                    headerStyle.HorizontalAlignment = TextAlignmentType.Center;
                    headerStyle.VerticalAlignment = TextAlignmentType.Center;
                    headerStyle.Pattern = BackgroundType.Solid;
                    headerStyle.ForegroundColor = Color.LightGray;

                    // Apply the style to the cell
                    cells[0, col].SetStyle(headerStyle);
                }

                // Optionally, adjust column widths to fit content
                worksheet.AutoFitColumns();

                // Save the workbook to an Excel file
                string outputPath = "HeaderBoldDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'. Header cells are bold.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
