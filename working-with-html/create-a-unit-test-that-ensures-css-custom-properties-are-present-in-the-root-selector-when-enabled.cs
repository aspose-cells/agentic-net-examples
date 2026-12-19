// Title: C# unit test to verify CSS custom properties are emitted in the :root selector when EnableCssCustomProperties is true in Aspose.Cells HTML export
// Common Searches: how to assert CSS variables in :root after saving workbook as HTML with Aspose.Cells | C# test for EnableCssCustomProperties option in Aspose.Cells HtmlSaveOptions | verify custom workbook properties become CSS custom properties in generated HTML using Aspose.Cells | regex check for :root block containing --MyColor and --MySize in Aspose.Cells HTML output | unit testing Aspose.Cells HTML export for CSS custom properties support
// Tags: Aspose.Cells HtmlSaveOptions EnableCssCustomProperties | C# unit test for CSS variable emission | validate :root selector CSS custom properties | custom workbook properties to CSS variables conversion | regex parsing of generated HTML

using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace AsposeCellsCssCustomPropertiesTest
{
    // The example creates a temporary workbook, adds custom properties, saves it as HTML with HtmlSaveOptions.EnableCssCustomProperties enabled, reads the output, extracts the :root CSS block via regex, and confirms that the corresponding CSS variables (--MyColor and --MySize) are present before cleaning up the temporary file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                bool testResult = CssCustomPropertiesInRootSelectorTest();
                Console.WriteLine(testResult
                    ? "PASS: CSS custom properties are correctly emitted in the :root selector."
                    : "FAIL: CSS custom properties are missing or incorrectly emitted.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("ERROR: An exception occurred while running the test.");
                Console.WriteLine(ex.ToString());
            }
        }

        /// <returns>True if the test passes; otherwise false.</returns>
        private static bool CssCustomPropertiesInRootSelectorTest()
        {
            // Prepare temporary file paths
            string htmlFilePath = Path.Combine(Path.GetTempPath(), "CssCustomPropertiesTest.html");

            // Ensure any previous file is removed
            if (File.Exists(htmlFilePath))
                File.Delete(htmlFilePath);

            // 1. Create a workbook and add custom properties to the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Add a couple of custom properties that we expect to become CSS variables
            worksheet.CustomProperties.Add("MyColor", "#ff0000");
            worksheet.CustomProperties.Add("MySize", "12px");

            // 2. Configure HTML save options to enable CSS custom properties
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                // The property name is based on Aspose.Cells documentation.
                // If the SDK version differs, adjust the property name accordingly.
                EnableCssCustomProperties = true
            };

            // 3. Save the workbook as HTML
            workbook.Save(htmlFilePath, htmlOptions);

            // 4. Read the generated HTML content
            string htmlContent = File.ReadAllText(htmlFilePath);

            // 5. Locate the :root selector block using a regular expression
            //    Example expected output:
            //    :root {
            //        --MyColor: #ff0000;
            //        --MySize: 12px;
            //    }
            var rootRegex = new Regex(@":root\s*\{([^}]*)\}", RegexOptions.IgnoreCase);
            Match rootMatch = rootRegex.Match(htmlContent);
            if (!rootMatch.Success)
            {
                Console.WriteLine("The generated HTML does not contain a ':root' selector.");
                return false;
            }

            string rootBlock = rootMatch.Groups[1].Value;

            // 6. Verify that each custom property appears as a CSS variable inside the :root block
            bool hasMyColor = Regex.IsMatch(rootBlock, @"--MyColor\s*:\s*#ff0000\s*;", RegexOptions.IgnoreCase);
            bool hasMySize = Regex.IsMatch(rootBlock, @"--MySize\s*:\s*12px\s*;", RegexOptions.IgnoreCase);

            if (!hasMyColor)
                Console.WriteLine("Missing CSS variable '--MyColor' in :root selector.");

            if (!hasMySize)
                Console.WriteLine("Missing CSS variable '--MySize' in :root selector.");

            // Clean up the temporary file
            try { File.Delete(htmlFilePath); } catch { /* ignore cleanup errors */ }

            // Return true only if both variables are present
            return hasMyColor && hasMySize;
        }
    }
}
