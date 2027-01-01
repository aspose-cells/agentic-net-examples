// Title: How to retain the original worksheet name’s capitalization in the <h1> heading when exporting Excel to HTML with Aspose.Cells for .NET
// Common Searches: Aspose.Cells export Excel to HTML keep worksheet name case | C# preserve original sheet name capitalization in generated HTML | how to check that the <h1> heading equals the worksheet name after export | HtmlSaveOptions export only active worksheet while retaining sheet name case | read Aspose.Cells HTML output to verify heading text
// Tags: preserve sheet name case during HTML export Aspose.Cells | export active worksheet only HtmlSaveOptions .NET | extract h1 tag from generated HTML C# | validate worksheet heading matches original name Aspose.Cells | mixed‑case worksheet name handling in HTML conversion

using System;
using System.IO;
using Aspose.Cells;

namespace PreserveWorksheetNameCaseHtml
{
    // The example creates a workbook with a mixed‑case worksheet name, saves it to HTML using Aspose.Cells HtmlSaveOptions (exporting only the active sheet and showing grid lines), then reads the resulting HTML file, extracts the first <h1> element, and confirms that its text exactly matches the original worksheet name, demonstrating case‑preserving export.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the sample workbook and the generated HTML file
            string workbookPath = "SampleWorkbook.xlsx";
            string htmlPath = "SampleWorkbook.html";

            // -----------------------------------------------------------------
            // 1. Create a sample workbook if it does not already exist.
            //    The worksheet name contains mixed case characters to test
            //    case preservation.
            // -----------------------------------------------------------------
            if (!File.Exists(workbookPath))
            {
                try
                {
                    Workbook wbCreate = new Workbook();
                    wbCreate.Worksheets.Clear(); // remove default sheet
                    Worksheet ws = wbCreate.Worksheets.Add("MiXeDCaSeShEeT");
                    ws.Cells["A1"].PutValue("This is a test worksheet.");
                    wbCreate.Save(workbookPath);
                    Console.WriteLine($"Created sample workbook: {workbookPath}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to create sample workbook. Error: {ex.Message}");
                    return;
                }
            }

            // -----------------------------------------------------------------
            // 2. Load the workbook.
            // -----------------------------------------------------------------
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Workbook file not found: {workbookPath}");
                return;
            }

            Workbook workbook;
            try
            {
                workbook = new Workbook(workbookPath);
                Console.WriteLine($"Loaded workbook: {workbookPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook. Error: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 3. Configure HtmlSaveOptions.
            //    ExportActiveWorksheetOnly = true  (export only the first sheet)
            //    ExportGridLines = true            (show grid lines)
            // -----------------------------------------------------------------
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                ExportActiveWorksheetOnly = true,
                ExportGridLines = true
            };

            // -----------------------------------------------------------------
            // 4. Save the workbook as HTML.
            // -----------------------------------------------------------------
            try
            {
                workbook.Save(htmlPath, htmlOptions);
                Console.WriteLine($"Workbook saved as HTML: {htmlPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save HTML. Error: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 5. Verify that the heading tag contains the original worksheet name
            //    with its exact capitalization.
            // -----------------------------------------------------------------
            try
            {
                if (!File.Exists(htmlPath))
                {
                    Console.WriteLine($"HTML file not found: {htmlPath}");
                    return;
                }

                string htmlContent = File.ReadAllText(htmlPath);
                // Look for the first <h1> tag (Aspose.Cells uses <h1> by default)
                const string headingTagStart = "<h1>";
                const string headingTagEnd = "</h1>";
                int startIdx = htmlContent.IndexOf(headingTagStart, StringComparison.OrdinalIgnoreCase);
                if (startIdx >= 0)
                {
                    startIdx += headingTagStart.Length;
                    int endIdx = htmlContent.IndexOf(headingTagEnd, startIdx, StringComparison.OrdinalIgnoreCase);
                    if (endIdx > startIdx)
                    {
                        string headingText = htmlContent.Substring(startIdx, endIdx - startIdx);
                        Console.WriteLine($"Extracted heading text from HTML: \"{headingText}\"");
                        string originalName = workbook.Worksheets[0].Name;
                        if (headingText == originalName)
                        {
                            Console.WriteLine("Success: The heading preserves the original worksheet name capitalization.");
                        }
                        else
                        {
                            Console.WriteLine($"Warning: The heading text does not match the original name.\nOriginal: \"{originalName}\"");
                        }
                    }
                    else
                    {
                        Console.WriteLine("Could not locate the closing heading tag in the HTML output.");
                    }
                }
                else
                {
                    Console.WriteLine("Heading tag not found in the generated HTML.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while verifying HTML content: {ex.Message}");
            }
        }
    }
}
