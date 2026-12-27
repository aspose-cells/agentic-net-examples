using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Path for the generated HTML file
            string htmlPath = "StyledOutput.html";

            // 1. Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // 2. Create a custom style
            Style customStyle = workbook.CreateStyle();
            customStyle.ForegroundColor = System.Drawing.Color.Yellow; // Cell background
            customStyle.Pattern = BackgroundType.Solid;
            customStyle.Font.Color = System.Drawing.Color.Red; // Font color
            customStyle.Font.IsBold = true; // Bold font
            customStyle.Font.Size = 12;

            // 3. Apply the custom style to a specific range (A1:C3)
            Aspose.Cells.Range range = sheet.Cells.CreateRange("A1:C3");
            StyleFlag flag = new StyleFlag { All = true };
            range.ApplyStyle(customStyle, flag);

            // 4. (Optional) Create another style but do NOT apply it – this will be an unused style
            Style unusedStyle = workbook.CreateStyle();
            unusedStyle.Font.Color = System.Drawing.Color.Blue;
            // No cells receive this style, so it should be excluded from the HTML output

            // 5. Save the workbook to HTML with ExcludeUnusedStyles enabled
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
            {
                ExcludeUnusedStyles = true // Omit any style not used in the sheet
            };
            workbook.Save(htmlPath, htmlOptions);

            Console.WriteLine($"Workbook saved to HTML at: {Path.GetFullPath(htmlPath)}");

            // 6. Verify that only used styles appear in the generated HTML
            if (!File.Exists(htmlPath))
            {
                Console.WriteLine("Error: HTML file was not created.");
                return;
            }

            string htmlContent = File.ReadAllText(htmlPath);

            // a) Check that the custom style's CSS properties are present
            bool hasBackground = htmlContent.Contains("background-color:#FFFF00"); // Yellow
            bool hasFontColor = htmlContent.Contains("color:#FF0000");           // Red
            bool hasBold = htmlContent.Contains("font-weight:bold");

            // b) Count the number of generated style classes (e.g., .s0, .s1, ...)
            int styleClassCount = 0;
            MatchCollection matches = Regex.Matches(htmlContent, @"\.s\d+\s*\{");
            if (matches != null)
            {
                styleClassCount = matches.Count;
            }

            // c) Determine if any unused style slipped through
            bool onlyUsedStylesPresent = hasBackground && hasFontColor && hasBold && styleClassCount == 1;

            // Output verification results
            Console.WriteLine("\nVerification Results:");
            Console.WriteLine($"- Custom background color present: {hasBackground}");
            Console.WriteLine($"- Custom font color present: {hasFontColor}");
            Console.WriteLine($"- Custom bold attribute present: {hasBold}");
            Console.WriteLine($"- Number of style classes generated: {styleClassCount}");
            Console.WriteLine($"- Only used styles are present: {onlyUsedStylesPresent}");

            if (!onlyUsedStylesPresent)
            {
                Console.WriteLine("\nWarning: Unused styles may still be present in the HTML output.");
            }
            else
            {
                Console.WriteLine("\nSuccess: HTML contains only the styles that were actually used.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}