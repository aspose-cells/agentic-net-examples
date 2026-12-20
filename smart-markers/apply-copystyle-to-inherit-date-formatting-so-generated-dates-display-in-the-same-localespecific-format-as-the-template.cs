// Title: Use Aspose.Cells CopyStyle in C# to inherit a custom locale‑specific date format from a template workbook
// Common Searches: how to copy a custom date style from a template workbook using Aspose.Cells in C# | Aspose.Cells CopyStyle preserve date format when creating a new Excel file | C# copy cell style with locale‑specific date format using Aspose.Cells | apply template cell formatting to a new workbook with Aspose.Cells CopyStyle method | inherit date formatting from a source range to a destination range in Aspose.Cells .NET
// Tags: CopyStyle method Aspose.Cells | inherit custom date style Excel .NET | template workbook style copying Aspose.Cells | locale‑specific date formatting C# | smart markers style inheritance Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

// The example creates a template workbook with a custom date style (dd-MMM-yyyy) if needed, then loads the template, copies the style from cell B2 to cell A1 of a new workbook using the CopyStyle method, writes the current date, and saves the result, ensuring the generated date retains the same locale‑specific format as the template.
class Program
{
    static void Main()
    {
        const string templatePath = "Template.xlsx";
        const string resultPath = "Result.xlsx";

        try
        {
            // Ensure the template workbook exists; create it if missing.
            if (!File.Exists(templatePath))
            {
                Workbook templateWb = new Workbook();
                Worksheet tmplSheet = templateWb.Worksheets[0];

                // Define a date style with a custom format.
                Style dateStyle = templateWb.CreateStyle();
                dateStyle.Custom = "dd-MMM-yyyy";

                // Apply the style to cell B2.
                Cell srcCell = tmplSheet.Cells["B2"];
                srcCell.PutValue(DateTime.Now);
                srcCell.SetStyle(dateStyle);

                // Save the template.
                templateWb.Save(templatePath, SaveFormat.Xlsx);
                Console.WriteLine($"Template workbook created at '{templatePath}'.");
            }

            // Load the template workbook.
            Workbook templateWorkbook = new Workbook(templatePath);
            Worksheet templateSheet = templateWorkbook.Worksheets[0];

            // Source range containing the desired date style.
            AsposeRange srcRange = templateSheet.Cells.CreateRange("B2");

            // Create the destination workbook.
            Workbook destWorkbook = new Workbook();
            Worksheet destSheet = destWorkbook.Worksheets[0];

            // Destination range where dates will be placed.
            AsposeRange destRange = destSheet.Cells.CreateRange("A1");

            // Copy the style from the template range to the destination range.
            destRange.CopyStyle(srcRange);

            // Write a date value into the destination cell.
            Cell destCell = destSheet.Cells["A1"];
            destCell.PutValue(DateTime.Now);

            // Save the result workbook.
            destWorkbook.Save(resultPath, SaveFormat.Xlsx);
            Console.WriteLine($"Result workbook saved at '{resultPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
