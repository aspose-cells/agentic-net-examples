using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // ------------------------------------------------------------
        // 1. Prepare a sample HTML file containing <br> line break tags
        // ------------------------------------------------------------
        const string htmlFilePath = "sample.html";
        string htmlContent = @"
<!DOCTYPE html>
<html>
<head>
    <meta charset='UTF-8'>
    <title>LineBreak Test</title>
</head>
<body>
    Line1<br>
    Line2<br/>
    Line3
</body>
</html>";
        File.WriteAllText(htmlFilePath, htmlContent);
        Console.WriteLine($"HTML file '{htmlFilePath}' created.");

        // ------------------------------------------------------------
        // 2. Load the HTML file into an Aspose.Cells Workbook
        // ------------------------------------------------------------
        // Use LoadOptions with LoadFormat.Html to ensure proper parsing.
        LoadOptions loadOptions = new LoadOptions(LoadFormat.Html);
        Workbook workbook;
        try
        {
            workbook = new Workbook(htmlFilePath, loadOptions);
            Console.WriteLine("HTML file loaded into workbook successfully.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error loading HTML file: {ex.Message}");
            return;
        }

        // ------------------------------------------------------------
        // 3. Access the cell that should contain the imported text.
        //    Aspose.Cells places the body text into the first cell (A1)
        //    when the HTML does not contain a table.
        // ------------------------------------------------------------
        Worksheet sheet = workbook.Worksheets[0];
        Cell targetCell = sheet.Cells["A1"];
        string cellText = targetCell.StringValue; // Gets the displayed text

        Console.WriteLine("\n--- Cell Content ---");
        Console.WriteLine(cellText);
        Console.WriteLine("--------------------\n");

        // ------------------------------------------------------------
        // 4. Verify that <br> tags were converted to actual line breaks.
        //    Aspose.Cells represents line breaks as '\n' (LF) characters.
        // ------------------------------------------------------------
        bool containsLineBreak = cellText.Contains("\n") || cellText.Contains("\r");
        if (containsLineBreak)
        {
            Console.WriteLine("Verification SUCCESS: Line break tags were rendered as new lines.");
            // Show each line separately for clarity
            string[] lines = cellText.Split(new[] { "\r\n", "\n", "\r" }, StringSplitOptions.None);
            for (int i = 0; i < lines.Length; i++)
            {
                Console.WriteLine($"Line {i + 1}: '{lines[i]}'");
            }
        }
        else
        {
            Console.WriteLine("Verification FAILED: No line break characters found in the cell.");
        }

        // ------------------------------------------------------------
        // 5. (Optional) Save the workbook to an Excel file for visual inspection.
        // ------------------------------------------------------------
        const string outputExcel = "ResultFromHtml.xlsx";
        try
        {
            workbook.Save(outputExcel, SaveFormat.Xlsx);
            Console.WriteLine($"\nWorkbook saved as '{outputExcel}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error saving workbook: {ex.Message}");
        }

        // Clean up the temporary HTML file (optional)
        // File.Delete(htmlFilePath);
    }
}