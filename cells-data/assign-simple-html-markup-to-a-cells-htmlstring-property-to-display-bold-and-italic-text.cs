// Title: Use Aspose.Cells HtmlString in C# to display bold and italic text in an Excel cell
// Common Searches: how to set bold and italic text in an Excel cell using Aspose.Cells HtmlString C# | C# example of applying HTML markup to a worksheet cell with Aspose.Cells | Aspose.Cells HtmlString property to format cell A1 with <b> and <i> tags | adjust column width for HTML‑formatted cell in Aspose.Cells C# | save workbook as XLSX after using HtmlString formatting in Aspose.Cells
// Tags: Aspose.Cells HtmlString usage | bold italic HTML in Excel cell | set column width after HtmlString assignment | export workbook to XLSX with HtmlString | HTML markup assignment to worksheet cell

using System;
using Aspose.Cells;

namespace HtmlStringDemo
{
    // Creates a new workbook, accesses cell A1, assigns HTML markup containing <b> and <i> tags to the cell's HtmlString property, adjusts the column width so the formatted text is fully visible, and saves the workbook as an XLSX file.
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

                // Get the target cell
                Cell cell = worksheet.Cells["A1"];

                // Assign simple HTML markup to display bold and italic text
                cell.HtmlString = "<b>Bold Text</b> and <i>Italic Text</i>";

                // Adjust column width so the formatted text is fully visible
                worksheet.Cells.SetColumnWidth(0, 30);

                // Save the workbook to an XLSX file
                string outputPath = "HtmlStringDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
