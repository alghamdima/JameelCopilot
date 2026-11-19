using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Threading;
using JameelCopilot.Services.Export;

namespace JameelCopilot.Services.Tools
{
    // Exports: the Excel workbook and the PDF, and the file helpers they share.
    public sealed partial class LiveOutlookSurface
    {
        public FileSavedResult ExportExcel(ExportExcelArgs args, CancellationToken ct = default(CancellationToken))
        {
            if (args == null) throw new ArgumentNullException(nameof(args));

            ct.ThrowIfCancellationRequested();
            var pathResolver = new ExportPathResolver();
            var baseDir = pathResolver.ResolveBaseDir();
            try
            {
                pathResolver.EnsureExists();
            }
            catch (Exception ex) when (IsExpectedPathUnavailable(ex))
            {
                throw new ExportException("path_unavailable", ex.Message, ex);
            }

            var filename = ExportFilenameSanitizer.Build(args.FilenameHint, ".xlsx", DateTimeOffset.Now, candidate => File.Exists(Path.Combine(baseDir, candidate)));
            var fullPath = Path.Combine(baseDir, filename);

            try
            {
                var typedRows = new List<object[]>();
                for (var r = 0; r < args.Rows.Count; r++)
                {
                    ct.ThrowIfCancellationRequested();
                    var row = new object[args.Columns.Count];
                    for (var c = 0; c < args.Columns.Count; c++)
                    {
                        ct.ThrowIfCancellationRequested();
                        row[c] = ExcelCellCoercer.Coerce(args.Rows[r][c], args.Columns[c].Type);
                    }
                    typedRows.Add(row);
                }

                using (var workbook = ExcelWorkbookBuilder.Build(args.SheetName, args.Columns, typedRows))
                {
                    using (var stream = new MemoryStream())
                    {
                        workbook.SaveAs(stream);
                        ct.ThrowIfCancellationRequested();
                        stream.Position = 0;
                        try
                        {
                            SaveNewFile(stream, fullPath);
                        }
                        catch (IOException ex) when (IsSharingViolation(ex) || IsAlreadyExists(ex))
                        {
                            filename = ExportFilenameSanitizer.Build(args.FilenameHint + "-2", ".xlsx", DateTimeOffset.Now, candidate => File.Exists(Path.Combine(baseDir, candidate)));
                            fullPath = Path.Combine(baseDir, filename);
                            ct.ThrowIfCancellationRequested();
                            stream.Position = 0;
                            try
                            {
                                SaveNewFile(stream, fullPath);
                            }
                            catch (IOException retryEx) when (IsSharingViolation(retryEx))
                            {
                                throw new ExportException("file_locked", retryEx.Message, retryEx);
                            }
                            catch (IOException retryEx) when (IsDiskFull(retryEx))
                            {
                                throw new ExportException("disk_full", retryEx.Message, retryEx);
                            }
                            catch (IOException retryEx)
                            {
                                throw new ExportException("excel_build_failed", retryEx.Message, retryEx);
                            }
                        }
                    }
                }
            }
            catch (OperationCanceledException) { throw; }
            catch (ExportException) { throw; }
            catch (IOException ex) when (IsDiskFull(ex))
            {
                throw new ExportException("disk_full", ex.Message, ex);
            }
            catch (IOException ex) when (IsSharingViolation(ex))
            {
                throw new ExportException("file_locked", ex.Message, ex);
            }
            catch (Exception ex)
            {
                throw new ExportException("excel_build_failed", ex.Message, ex);
            }

            var info = new FileInfo(fullPath);
            return new FileSavedResult
            {
                Path = fullPath,
                FileUrl = new Uri(fullPath).AbsoluteUri,
                Format = "xlsx",
                Bytes = info.Length,
                Filename = filename,
            };
        }

        public FileSavedResult ExportPdf(ExportPdfArgs args, CancellationToken ct = default(CancellationToken))
        {
            if (args == null) throw new ArgumentNullException(nameof(args));

            ct.ThrowIfCancellationRequested();
            var pathResolver = Globals.ThisAddIn?.ExportPathResolver ?? new ExportPathResolver();
            string baseDir;
            try
            {
                baseDir = pathResolver.ResolveBaseDir();
                pathResolver.EnsureExists();
            }
            catch (Exception ex) when (IsExpectedPathUnavailable(ex))
            {
                throw new ExportException("path_unavailable", ex.Message, ex);
            }

            var generatedAt = DateTimeOffset.Now;
            var filename = ExportFilenameSanitizer.Build(args.FilenameHint, ".pdf", generatedAt, candidate => File.Exists(Path.Combine(baseDir, candidate)));
            var fullPath = Path.Combine(baseDir, filename);
            var tempPath = Path.Combine(baseDir, "." + Guid.NewGuid().ToString("N") + ".tmp.pdf");

            try
            {
                ct.ThrowIfCancellationRequested();
                var template = LoadPrintTemplateHtml();
                var html = new PrintTemplateRenderer(template).Render(args.Title ?? args.FilenameHint, args.Subtitle, args.ContentMarkdown, generatedAt);

                ct.ThrowIfCancellationRequested();
                var pdfRenderer = Globals.ThisAddIn?.PdfRenderer;
                if (pdfRenderer == null)
                {
                    throw new ExportException("pdf_render_failed", "PdfRenderer not initialized");
                }

                pdfRenderer.RenderAsync(html, tempPath, ct).GetAwaiter().GetResult();
                ct.ThrowIfCancellationRequested();

                try
                {
                    File.Move(tempPath, fullPath);
                }
                catch (IOException ex) when (IsSharingViolation(ex) || IsAlreadyExists(ex))
                {
                    filename = ExportFilenameSanitizer.Build(args.FilenameHint + "-2", ".pdf", DateTimeOffset.Now, candidate => File.Exists(Path.Combine(baseDir, candidate)));
                    fullPath = Path.Combine(baseDir, filename);
                    ct.ThrowIfCancellationRequested();
                    File.Move(tempPath, fullPath);
                }
            }
            catch (OperationCanceledException) { throw; }
            catch (ExportException) { throw; }
            catch (IOException ex) when (IsDiskFull(ex))
            {
                throw new ExportException("disk_full", ex.Message, ex);
            }
            catch (IOException ex) when (IsSharingViolation(ex))
            {
                throw new ExportException("file_locked", ex.Message, ex);
            }
            catch (Exception ex)
            {
                throw new ExportException("pdf_render_failed", ex.Message, ex);
            }
            finally
            {
                TryDeleteTempFile(tempPath);
            }

            var info = new FileInfo(fullPath);
            return new FileSavedResult
            {
                Path = fullPath,
                FileUrl = new Uri(fullPath).AbsoluteUri,
                Format = "pdf",
                Bytes = info.Length,
                Filename = filename,
            };
        }

        private static void SaveNewFile(Stream source, string fullPath)
        {
            using (var file = new FileStream(fullPath, FileMode.CreateNew, FileAccess.Write, FileShare.None))
            {
                source.CopyTo(file);
            }
        }

        private static string LoadPrintTemplateHtml()
        {
            var assembly = Assembly.GetExecutingAssembly();
            using (var stream = assembly.GetManifestResourceStream("JameelCopilot.WebUI.print-template.html"))
            {
                if (stream == null)
                {
                    throw new ExportException("pdf_render_failed", "print-template.html resource missing");
                }

                using (var reader = new StreamReader(stream))
                {
                    return reader.ReadToEnd();
                }
            }
        }

        private static bool IsExpectedPathUnavailable(Exception ex)
        {
            return ex is IOException
                || ex is UnauthorizedAccessException
                || ex is NotSupportedException
                || ex is ArgumentException;
        }

        private static bool IsSharingViolation(IOException ex)
        {
            return ((uint)ex.HResult & 0xFFFF) == 32;
        }

        private static bool IsAlreadyExists(IOException ex)
        {
            var code = (uint)ex.HResult & 0xFFFF;
            return code == 80 || code == 183;
        }

        private static bool IsDiskFull(IOException ex)
        {
            var code = (uint)ex.HResult & 0xFFFF;
            return code == 39 || code == 112;
        }
    }
}
