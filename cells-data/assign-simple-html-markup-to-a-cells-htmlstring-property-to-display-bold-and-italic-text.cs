using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Create a new workbook
        Workbook workbook = new Workbook();

        // Access the first worksheet
        Worksheet worksheet = workbook.Worksheets[0];

        // Get the cell where the HTML will be applied
        Cell cell = worksheet.Cells["A1"];

        // Assign simple HTML markup to display bold and italic text
        cell.HtmlString = "<b>Bold Text</b> and <i>Italic Text</i>";

        // Save the workbook to an XLSX file
        string outputPath = "HtmlStringDemo.xlsx";
        workbook.Save(outputPath, SaveFormat.Xlsx);

        Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
    }
}