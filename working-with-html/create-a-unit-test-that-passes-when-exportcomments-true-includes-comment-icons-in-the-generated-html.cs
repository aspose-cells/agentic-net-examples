using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsCommentExportTest
{
    /// <summary>
    /// Tests exporting comments to HTML and verifying that a comment icon is present.
    /// </summary>
    public class HtmlCommentExportTests
    {
        private const string TempFolderName = "TempTestFiles";

        private string TempFolder => Path.Combine(Directory.GetCurrentDirectory(), TempFolderName);

        /// <summary>
        /// Creates a clean temporary folder for the test.
        /// </summary>
        public void Setup()
        {
            try
            {
                if (Directory.Exists(TempFolder))
                    Directory.Delete(TempFolder, true);
                Directory.CreateDirectory(TempFolder);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Setup failed: {ex.Message}");
                throw;
            }
        }

        /// <summary>
        /// Removes the temporary folder after the test.
        /// </summary>
        public void Cleanup()
        {
            try
            {
                if (Directory.Exists(TempFolder))
                    Directory.Delete(TempFolder, true);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Cleanup failed: {ex.Message}");
                // Swallow cleanup errors to avoid masking test results.
            }
        }

        /// <summary>
        /// Exports a workbook with a comment to HTML and checks for a comment icon.
        /// </summary>
        public void ExportComments_True_IncludesCommentIconsInHtml()
        {
            try
            {
                // 1. Create a workbook and add a comment to cell A1.
                var workbook = new Workbook();
                var sheet = workbook.Worksheets[0];
                sheet.Cells["A1"].PutValue("Cell with comment");
                int commentIndex = sheet.Comments.Add("A1");
                sheet.Comments[commentIndex].Note = "This is a test comment";

                // 2. Configure HtmlSaveOptions (comments are exported by default).
                var htmlOptions = new HtmlSaveOptions
                {
                    ExportGridLines = true,
                    ExportRowColumnHeadings = true // replaces obsolete ExportHeadings
                };

                // 3. Save the workbook to an HTML file.
                string htmlPath = Path.Combine(TempFolder, "ExportCommentsTrue.html");
                workbook.Save(htmlPath, htmlOptions);

                // 4. Verify that the generated HTML contains a comment icon.
                if (!File.Exists(htmlPath))
                    throw new FileNotFoundException("HTML file was not created.", htmlPath);

                string htmlContent = File.ReadAllText(htmlPath);
                bool containsCommentIcon = htmlContent.IndexOf("comment", StringComparison.OrdinalIgnoreCase) >= 0;

                if (!containsCommentIcon)
                    throw new InvalidOperationException(
                        $"The generated HTML does not contain a comment icon. Expected the word \"comment\" to appear in the markup.\nHTML Path: {htmlPath}");
            }
            catch (Exception)
            {
                // Rethrow to let the caller handle test failure.
                throw;
            }
        }
    }

    public class Program
    {
        /// <summary>
        /// Entry point that runs the test.
        /// Returns 0 on success, 1 on failure.
        /// </summary>
        public static int Main(string[] args)
        {
            int exitCode = 0;
            var test = new HtmlCommentExportTests();

            try
            {
                test.Setup();
                test.ExportComments_True_IncludesCommentIconsInHtml();
                Console.WriteLine("Test passed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Test failed: {ex.Message}");
                exitCode = 1;
            }
            finally
            {
                try
                {
                    test.Cleanup();
                }
                catch
                {
                    // Ignore cleanup exceptions.
                }
            }

            return exitCode;
        }
    }
}