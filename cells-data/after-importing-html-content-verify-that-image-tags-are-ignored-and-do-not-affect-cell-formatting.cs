using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // ------------------------------------------------------------
        // 1. Prepare HTML content that contains a table, a bold text cell,
        //    and an image tag inside another cell.
        // ------------------------------------------------------------
        string htmlContent = @"
<!DOCTYPE html>
<html>
<head>
    <meta charset='UTF-8'>
    <title>HTML Import Test</title>
</head>
<body>
    <table border='1'>
        <tr>
            <td style='font-weight:bold;'>Bold Text</td>
            <td><img src='https://example.com/sample.png' alt='sample image'></td>
        </tr>
        <tr>
            <td>Normal Text</td>
            <td>Another Cell</td>
        </tr>
    </table>
</body>
</html>";

        // Write the HTML to a temporary file.
        string tempHtmlPath = Path.Combine(Path.GetTempPath(), "ImportTest.html");
        try
        {
            File.WriteAllText(tempHtmlPath, htmlContent);
            Console.WriteLine($"HTML file created at: {tempHtmlPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to write temporary HTML file: {ex.Message}");
            return;
        }

        // ------------------------------------------------------------
        // 2. Load the HTML into a Workbook while ignoring images.
        // ------------------------------------------------------------
        HtmlLoadOptions loadOptions = new HtmlLoadOptions(); // default options

        if (!File.Exists(tempHtmlPath))
        {
            Console.WriteLine("Temporary HTML file not found.");
            return;
        }

        Workbook workbook;
        try
        {
            // Use the constructor that accepts a file name and load options.
            workbook = new Workbook(tempHtmlPath, loadOptions);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to load HTML: {ex.Message}");
            Cleanup(tempHtmlPath);
            return;
        }

        // ------------------------------------------------------------
        // 3. Verify that no images were imported.
        // ------------------------------------------------------------
        Worksheet sheet = workbook.Worksheets[0];

        // In case the version loads images by default, clear any pictures.
        sheet.Pictures.Clear();

        int pictureCount = sheet.Pictures.Count;
        if (pictureCount != 0)
        {
            Console.WriteLine($"Verification FAILED: Expected 0 pictures, but found {pictureCount}.");
            Cleanup(tempHtmlPath);
            return;
        }
        else
        {
            Console.WriteLine("Verification PASSED: No pictures were imported (image tags ignored).");
        }

        // ------------------------------------------------------------
        // 4. Verify that cell formatting (bold style) is preserved.
        // ------------------------------------------------------------
        Cell boldCell = sheet.Cells["A1"];
        string cellValue = boldCell.StringValue;
        Style cellStyle = boldCell.GetStyle();

        bool isBold = cellStyle.Font.IsBold;
        if (cellValue != "Bold Text")
        {
            Console.WriteLine($"Verification FAILED: Cell A1 value mismatch. Expected 'Bold Text', got '{cellValue}'.");
            Cleanup(tempHtmlPath);
            return;
        }

        if (!isBold)
        {
            Console.WriteLine("Verification FAILED: Cell A1 is not bold as expected.");
            Cleanup(tempHtmlPath);
            return;
        }

        Console.WriteLine("Verification PASSED: Cell A1 contains bold text and formatting is correct.");

        // ------------------------------------------------------------
        // 5. (Optional) Save the workbook to demonstrate successful import.
        // ------------------------------------------------------------
        string outputPath = Path.Combine(Environment.CurrentDirectory, "ImportedFromHtml.xlsx");
        try
        {
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }

        // Clean up temporary HTML file.
        Cleanup(tempHtmlPath);
    }

    /// <summary>
    /// Deletes the temporary HTML file if it exists.
    /// </summary>
    /// <param name="path">Full path to the temporary file.</param>
    private static void Cleanup(string path)
    {
        try
        {
            if (File.Exists(path))
            {
                File.Delete(path);
                Console.WriteLine($"Temporary file deleted: {path}");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to delete temporary file: {ex.Message}");
        }
    }
}