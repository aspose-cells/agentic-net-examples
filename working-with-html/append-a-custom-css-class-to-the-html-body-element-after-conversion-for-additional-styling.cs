// Title: How to append a custom CSS class to the <body> tag of HTML exported from a workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# add custom CSS class to body element after Aspose.Cells HTML export | modify Aspose.Cells generated HTML to include additional body class | append class attribute to <body> tag in HTML file produced by Aspose.Cells | post‑process Aspose.Cells HTML output with regex to add body class | Aspose.Cells .NET export workbook to HTML and style body via custom class
// Tags: Aspose.Cells HTML export body class | C# regex replace body tag attributes | post‑process Aspose.Cells HTML output | add custom CSS class to exported HTML | modify HTML body element after workbook export

using System;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using Aspose.Cells;
using System.Drawing;

namespace AsposeCellsHtmlCssAppender
{
    // The example creates a sample workbook, saves it as HTML using Aspose.Cells with specific HtmlSaveOptions, reads the generated HTML file, uses a regular expression to locate the <body> tag, adds or appends a custom CSS class attribute, and writes the updated HTML to a new file for further styling.
    class Program
    {
        static void Main(string[] args)
        {
            const string htmlFile = "WorkbookExport.html";
            const string modifiedHtmlFile = "WorkbookExport_WithCustomBodyClass.html";
            const string customCssClass = "my-custom-body";

            try
            {
                // 1. Create a sample workbook with some data.
                Workbook workbook = CreateSampleWorkbook();

                // 2. Save the workbook as HTML.
                SaveWorkbookAsHtml(workbook, htmlFile);

                // 3. Load the generated HTML, append the CSS class to the <body> tag.
                if (!File.Exists(htmlFile))
                    throw new FileNotFoundException($"The HTML file '{htmlFile}' was not found.");

                string originalHtml = File.ReadAllText(htmlFile, Encoding.UTF8);
                string updatedHtml = AppendCssClassToBody(originalHtml, customCssClass);

                // 4. Write the modified HTML back to a new file.
                File.WriteAllText(modifiedHtmlFile, updatedHtml, Encoding.UTF8);

                Console.WriteLine($"HTML export completed: {htmlFile}");
                Console.WriteLine($"Custom CSS class \"{customCssClass}\" appended to <body>.");
                Console.WriteLine($"Modified HTML saved as: {modifiedHtmlFile}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during processing:");
                Console.Error.WriteLine(ex.ToString());
                Environment.Exit(1);
            }
        }

        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            ws.Cells["A1"].PutValue("Product");
            ws.Cells["B1"].PutValue("Quantity");
            ws.Cells["C1"].PutValue("Price");

            ws.Cells["A2"].PutValue("Apple");
            ws.Cells["B2"].PutValue(120);
            ws.Cells["C2"].PutValue(0.5);

            ws.Cells["A3"].PutValue("Banana");
            ws.Cells["B3"].PutValue(85);
            ws.Cells["C3"].PutValue(0.3);

            ws.Cells["A4"].PutValue("Cherry");
            ws.Cells["B4"].PutValue(60);
            ws.Cells["C4"].PutValue(1.2);

            // Apply a simple style to header row
            Style headerStyle = wb.CreateStyle();
            headerStyle.Font.IsBold = true;
            headerStyle.ForegroundColor = Color.LightGray;
            headerStyle.Pattern = BackgroundType.Solid;
            ws.Cells.CreateRange("A1:C1").SetStyle(headerStyle);

            return wb;
        }

        private static void SaveWorkbookAsHtml(Workbook workbook, string outputPath)
        {
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                ExportGridLines = true,
                ExportActiveWorksheetOnly = true,
                ExportImagesAsBase64 = true,
                ExportWorksheetCSSSeparately = false
            };

            workbook.Save(outputPath, htmlOptions);
        }

        private static string AppendCssClassToBody(string htmlContent, string cssClass)
        {
            if (string.IsNullOrEmpty(htmlContent))
                throw new ArgumentException("HTML content cannot be null or empty.", nameof(htmlContent));

            if (string.IsNullOrWhiteSpace(cssClass))
                throw new ArgumentException("CSS class name cannot be null or whitespace.", nameof(cssClass));

            const string pattern = @"<body(?<attrs>[^>]*)>";
            Match match = Regex.Match(htmlContent, pattern, RegexOptions.IgnoreCase);
            if (!match.Success)
                throw new InvalidOperationException("The HTML does not contain a <body> tag.");

            string existingAttrs = match.Groups["attrs"].Value;
            string newAttrs;

            if (Regex.IsMatch(existingAttrs, @"\bclass\s*=", RegexOptions.IgnoreCase))
            {
                newAttrs = Regex.Replace(
                    existingAttrs,
                    @"\bclass\s*=\s*[""'](?<cls>[^""']*)[""']",
                    m =>
                    {
                        string existingClasses = m.Groups["cls"].Value;
                        var classes = existingClasses.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
                        if (Array.IndexOf(classes, cssClass) < 0)
                        {
                            existingClasses = string.Join(" ", classes) + " " + cssClass;
                        }
                        return $"class=\"{existingClasses.Trim()}\"";
                    },
                    RegexOptions.IgnoreCase);
            }
            else
            {
                newAttrs = existingAttrs + $" class=\"{cssClass}\"";
            }

            string replacement = $"<body{newAttrs}>";

            // Replace the first occurrence of the <body> tag, preserving case-insensitivity.
            return Regex.Replace(htmlContent, pattern, replacement, RegexOptions.IgnoreCase);
        }
    }
}
