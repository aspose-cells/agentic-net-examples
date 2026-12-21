// Title: C# example: extract an Excel workbook's theme XML, insert a custom blur effect into the fmtScheme, and reapply the updated theme using Aspose.Cells
// Common Searches: how to extract the theme XML from an XLSX file with Aspose.Cells in C# | C# code to add a blur effect to the fmtScheme of an Excel theme using Aspose.Cells | using reflection to set modified theme XML back into a workbook with Aspose.Cells | example of modifying the <a:effectLst> element in Excel theme XML via Aspose.Cells | apply custom effect scheme to Excel workbook theme programmatically in .NET
// Tags: extract theme xml Aspose.Cells C# | add blur effect to fmtScheme | set modified theme xml via reflection | modify a:effectLst in Excel theme | enhance workbook theme with XDocument | Aspose.Cells theme manipulation example

using System;
using System.IO;
using System.Reflection;
using System.Xml.Linq;
using Aspose.Cells;

namespace ThemeEnhancer
{
    // The sample loads an XLSX workbook, uses reflection to call Workbook.GetThemeXml, parses the XML with XDocument, adds a blur effect to the <a:effectLst> inside the fmtScheme, then invokes Workbook.SetThemeXml via reflection to apply the changed theme and saves the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output_enhanced_theme.xlsx";

            // Verify that the input file exists before attempting to load it.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // -----------------------------------------------------------------
                // 1. Extract the theme's XML (using reflection – available in newer versions).
                // -----------------------------------------------------------------
                string originalThemeXml = null;
                MethodInfo getThemeXmlMethod = typeof(Workbook).GetMethod("GetThemeXml", BindingFlags.Public | BindingFlags.Instance);
                if (getThemeXmlMethod != null)
                {
                    originalThemeXml = getThemeXmlMethod.Invoke(workbook, null) as string;
                }

                if (string.IsNullOrWhiteSpace(originalThemeXml))
                {
                    Console.WriteLine("The workbook does not contain a theme XML or the API is unavailable.");
                    return;
                }

                Console.WriteLine("Original theme XML extracted successfully.");

                // -----------------------------------------------------------------
                // 2. Add a custom effect scheme to the theme XML.
                // -----------------------------------------------------------------
                XDocument themeDoc = XDocument.Parse(originalThemeXml);
                XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";

                // Locate the <a:fmtScheme> element.
                XElement fmtScheme = themeDoc.Root
                    ?.Element(a + "themeElements")
                    ?.Element(a + "fmtScheme");

                if (fmtScheme == null)
                {
                    Console.WriteLine("The theme does not contain a <a:fmtScheme> element. Cannot add effect scheme.");
                    return;
                }

                // Ensure an <a:effectLst> element exists.
                XElement effectLst = fmtScheme.Element(a + "effectLst");
                if (effectLst == null)
                {
                    effectLst = new XElement(a + "effectLst");
                    fmtScheme.Add(effectLst);
                }

                // Add a simple blur effect as an example.
                XElement customBlurEffect = new XElement(a + "blur",
                    new XAttribute("rad", "40000")); // radius in EMUs

                effectLst.Add(customBlurEffect);

                // Convert the modified document back to a string.
                string enhancedThemeXml = themeDoc.Declaration != null
                    ? themeDoc.Declaration + Environment.NewLine + themeDoc.ToString()
                    : themeDoc.ToString();

                // -----------------------------------------------------------------
                // 3. Reapply the enhanced theme to the workbook (using reflection).
                // -----------------------------------------------------------------
                MethodInfo setThemeXmlMethod = typeof(Workbook).GetMethod("SetThemeXml", BindingFlags.Public | BindingFlags.Instance);
                if (setThemeXmlMethod != null)
                {
                    setThemeXmlMethod.Invoke(workbook, new object[] { enhancedThemeXml });
                }
                else
                {
                    Console.WriteLine("SetThemeXml method is not available in this Aspose.Cells version.");
                    return;
                }

                // Save the modified workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Enhanced workbook saved to \"{outputPath}\".");
            }
            catch (NotSupportedException nsEx)
            {
                // The GetThemeXml/SetThemeXml methods may not be supported in the current Aspose.Cells version.
                Console.WriteLine("The current Aspose.Cells version does not support direct theme XML manipulation.");
                Console.WriteLine(nsEx.Message);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
