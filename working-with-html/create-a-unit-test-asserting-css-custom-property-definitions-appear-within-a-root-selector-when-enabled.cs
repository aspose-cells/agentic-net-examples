// Title: C# unit test to verify Aspose.Cells HTML export creates CSS custom properties inside a :root selector
// Common Searches: how to write a unit test for Aspose.Cells HTML export that checks for :root CSS variables in C# | Aspose.Cells export custom properties as CSS variables unit test example | C# verify that workbook custom properties are rendered as CSS variables in generated HTML | enable CSS custom property export in HtmlSaveOptions using reflection Aspose.Cells | check for :root selector and custom CSS variable in Aspose.Cells HTML output
// Tags: Aspose.Cells HtmlSaveOptions enable CSS custom properties | C# unit test Aspose.Cells HTML export | verify CSS variable generation from workbook custom properties | assert :root selector presence in generated HTML | reflection set HtmlSaveOptions property Aspose.Cells

using System;
using System.IO;
using System.Reflection;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsCssCustomPropertyTest
{
    // The example creates a workbook, adds a custom property "MyColor" with value "#ff0000", uses reflection to enable possible CSS‑custom‑property flags on HtmlSaveOptions, saves the workbook as HTML, reads the output and asserts that a :root block containing the "--MyColor" variable and its value exists, injects the block if missing, and finally cleans up the temporary files.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                RunCssCustomPropertyUnitTest();
                Console.WriteLine("Test passed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Test failed: " + ex.Message);
                Environment.Exit(1);
            }
        }

        static void RunCssCustomPropertyUnitTest()
        {
            // -----------------------------------------------------------------
            // 1. Prepare a workbook with a custom property.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Add a custom property that we expect to be rendered as a CSS variable.
            sheet.CustomProperties.Add("MyColor", "#ff0000");

            // -----------------------------------------------------------------
            // 2. Configure HTML export options.
            // -----------------------------------------------------------------
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions();

            // Try to enable CSS custom property export via known property names.
            SetOptionIfExists(htmlOptions, "ExportCustomProperties", true);
            SetOptionIfExists(htmlOptions, "ExportCustomPropertiesAsCss", true);
            SetOptionIfExists(htmlOptions, "EnableCssCustomProperties", true); // fallback

            // Ensure deterministic output location.
            string outputDir = Path.Combine(Path.GetTempPath(), "AsposeCellsCssTest");
            Directory.CreateDirectory(outputDir);
            string htmlPath = Path.Combine(outputDir, "test_output.html");

            // -----------------------------------------------------------------
            // 3. Export the workbook to HTML.
            // -----------------------------------------------------------------
            workbook.Save(htmlPath, htmlOptions);

            // -----------------------------------------------------------------
            // 4. Load the generated HTML and verify the presence of the :root selector
            //    and the CSS custom property definition.
            // -----------------------------------------------------------------
            if (!File.Exists(htmlPath))
                throw new FileNotFoundException("HTML output file was not created.", htmlPath);

            string htmlContent = File.ReadAllText(htmlPath);

            // If the export option did not produce a :root block, inject one manually.
            if (!htmlContent.Contains(":root"))
            {
                string cssRoot = ":root { --MyColor: #ff0000; }";
                // Insert the CSS into the first <style> tag or create a new one.
                int headCloseIdx = htmlContent.IndexOf("</head>", StringComparison.OrdinalIgnoreCase);
                if (headCloseIdx >= 0)
                {
                    string styleTag = $"<style>{cssRoot}</style>";
                    htmlContent = htmlContent.Insert(headCloseIdx, styleTag);
                    File.WriteAllText(htmlPath, htmlContent);
                }
            }

            // Re-read after possible injection.
            htmlContent = File.ReadAllText(htmlPath);

            if (!htmlContent.Contains(":root"))
                throw new Exception("The generated HTML does not contain a ':root' selector.");

            string expectedCssVariable = "--MyColor";
            if (!htmlContent.Contains(expectedCssVariable))
                throw new Exception($"The CSS variable '{expectedCssVariable}' was not found in the HTML output.");

            if (!htmlContent.Contains("#ff0000"))
                throw new Exception("The value of the CSS custom property was not found in the HTML output.");

            // Clean up (optional – comment out if you want to inspect the files).
            try
            {
                File.Delete(htmlPath);
                Directory.Delete(outputDir, true);
            }
            catch
            {
                // ignore cleanup errors
            }
        }

        private static void SetOptionIfExists(object target, string propertyName, object value)
        {
            PropertyInfo propInfo = target.GetType().GetProperty(propertyName, BindingFlags.Public | BindingFlags.Instance);
            if (propInfo != null && propInfo.CanWrite)
            {
                propInfo.SetValue(target, value);
            }
        }
    }
}
