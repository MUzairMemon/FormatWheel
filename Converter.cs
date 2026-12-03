using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.Win32;
using SkiaSharp;
using WpfImg = System.Windows.Media.Imaging;
using WpfMedia = System.Windows.Media;
using WinPdf = global::Windows.Data.Pdf;
using WinImg = global::Windows.Graphics.Imaging;
using WinStreams = global::Windows.Storage.Streams;
using WinOcr = global::Windows.Media.Ocr;

namespace FormatWheel
{
    internal sealed class ConvOption
    {
        public string Key { get; }
        public string Title { get; }
        public string Sub { get; }
        public ConvOption(string key, string title, string sub = null) { Key = key; Title = title; Sub = sub; }
    }

    internal sealed class JobResult
    {
        public List<string> Outputs { get; } = new List<string>();
        public List<string> Errors { get; } = new List<string>();
    }

    internal static class Converter
    {
        static readonly string[] ImageExts = { ".png", ".jpg", ".jpeg", ".jfif", ".webp", ".bmp", ".gif", ".tif", ".tiff", ".ico", ".heic", ".heif" };
        static readonly string[] WriterExts = { ".doc", ".docx", ".odt", ".rtf", ".txt" };
        static readonly string[] CalcExts = { ".xls", ".xlsx", ".ods", ".csv" };
        static readonly string[] ImpressExts = { ".ppt", ".pptx", ".odp" };

        static readonly string[] ImageTargets = { "png", "jpg", "webp", "bmp", "tiff", "ico" };
        static readonly string[] WriterTargets = { "pdf", "docx", "doc", "odt", "rtf", "txt" };
        static readonly string[] CalcTargets = { "pdf", "xlsx", "xls", "ods", "csv" };
        static readonly string[] ImpressTargets = { "pdf", "pptx", "ppt", "odp" };

        public static bool IsImage(string path) => ImageExts.Contains(Ext(path));
        public static bool IsOfficeDoc(string path) { var e = Ext(path); return WriterExts.Contains(e) || CalcExts.Contains(e) || ImpressExts.Contains(e); }

        static string Ext(string path) => (Path.GetExtension(path) ?? "").ToLowerInvariant();

        static string NormExt(string ext)
        {
            ext = ext.TrimStart('.');
            if (ext == "jpeg" || ext == "jfif") return "jpg";
            if (ext == "tif") return "tiff";
            return ext;
        }

        static ConvOption Opt(string key)
        {
            switch (key)
            {
                case "txt-ocr": return new ConvOption(key, "TEXT", "OCR");
                case "merge-pdf": return new ConvOption(key, "PDF", "merge all");
                default: return new ConvOption(key, key.ToUpperInvariant());
            }
        }

        // ---------- which options to show on the wheel ----------

        public static List<ConvOption> OptionsFor(IList<string> files)
        {
            List<string> common = null;
            foreach (var f in files)
            {
                var keys = KeysFor(f);
                common = common == null ? keys : common.Where(keys.Contains).ToList();
            }
            var list = (common ?? new List<string>()).Select(Opt).ToList();
            if (files.Count > 1 && files.All(IsImage)) list.Add(Opt("merge-pdf"));
            return list;
        }

        static List<string> KeysFor(string file)
        {
            string ext = Ext(file);
            string own = NormExt(ext);
            var keys = new List<string>();

            if (ImageExts.Contains(ext))
            {
                keys.Add("pdf");
                keys.AddRange(ImageTargets.Where(t => t != own));
                keys.Add("txt-ocr");
            }
            else if (ext == ".pdf")
            {
                keys.Add("png");
                keys.Add("jpg");
                if (Office.HasWord || Office.HasLibre) keys.Add("docx");
                keys.Add("txt-ocr");
            }
            else if (WriterExts.Contains(ext) && (Office.HasWord || Office.HasLibre))
                keys.AddRange(WriterTargets.Where(t => t != own));
            else if (CalcExts.Contains(ext) && (Office.HasExcel || Office.HasLibre))
                keys.AddRange(CalcTargets.Where(t => t != own));
            else if (ImpressExts.Contains(ext) && (Office.HasPowerPoint || Office.HasLibre))
                keys.AddRange(ImpressTargets.Where(t => t != own));

            return keys;
        }

        // ---------- running a conversion ----------

        public static async Task<JobResult> RunAsync(IList<string> files, ConvOption opt)
        {
            var result = new JobResult();
            if (opt.Key == "merge-pdf")
            {
                try
                {
                    string output = UniquePath(files[0], ".pdf");
                    ImagesToPdf(files, output);
                    result.Outputs.Add(output);
                }
                catch (Exception ex) { Log.Write(ex); result.Errors.Add(ex.Message); }
                return result;
            }

            foreach (var f in files)
            {
                try { result.Outputs.AddRange(await ConvertOne(f, opt.Key)); }
                catch (Exception ex)
                {
                    Log.Write(ex);
                    result.Errors.Add(Path.GetFileName(f) + ": " + ex.Message);
                }
            }
            return result;
        }

        static async Task<List<string>> ConvertOne(string file, string key)
        {
            string ext = Ext(file);
            var outputs = new List<string>();

            if (ImageExts.Contains(ext))
            {
                if (key == "pdf")
                {
                    string o = UniquePath(file, ".pdf");
                    ImagesToPdf(new[] { file }, o);
                    outputs.Add(o);
                }
                else if (key == "txt-ocr")
                {
                    string text;
                    using (var bmp = ImageIO.Load(file)) text = await Ocr.RecognizeAsync(bmp);
                    string o = UniquePath(file, ".txt");
                    File.WriteAllText(o, text, new UTF8Encoding(true));
                    outputs.Add(o);
                }
                else
                {
                    byte[] bytes;
                    using (var bmp = ImageIO.Load(file)) bytes = ImageIO.Encode(bmp, key);
                    string o = UniquePath(file, "." + key);
                    File.WriteAllBytes(o, bytes);
                    outputs.Add(o);
                }
                return outputs;
            }

            if (ext == ".pdf")
            {
                if (key == "png" || key == "jpg")
                {
                    var pages = await PdfRender.RenderPagesAsync(file, 200);
                    string dir = Path.GetDirectoryName(file);
                    string name = Path.GetFileNameWithoutExtension(file);
                    int digits = Math.Max(2, pages.Count.ToString().Length);
                    for (int i = 0; i < pages.Count; i++)
                    {
                        byte[] data = pages[i];
                        if (key == "jpg")
                            using (var bmp = SKBitmap.Decode(data)) data = ImageIO.Encode(bmp, "jpg");
                        string baseName = pages.Count == 1 ? name : $"{name} - page {(i + 1).ToString().PadLeft(digits, '0')}";
                        string o = UniquePathIn(dir, baseName, "." + key);
                        File.WriteAllBytes(o, data);
                        outputs.Add(o);
                    }
                }
                else if (key == "txt-ocr")
                {
                    var pages = await PdfRender.RenderPagesAsync(file, 200);
                    var sb = new StringBuilder();
                    for (int i = 0; i < pages.Count; i++)
                    {
                        using (var bmp = SKBitmap.Decode(pages[i]))
                            sb.AppendLine(await Ocr.RecognizeAsync(bmp));
                        if (i < pages.Count - 1) sb.AppendLine().AppendLine($"----- page {i + 2} -----").AppendLine();
                    }
                    string o = UniquePath(file, ".txt");
                    File.WriteAllText(o, sb.ToString(), new UTF8Encoding(true));
                    outputs.Add(o);
                }
                else if (key == "docx")
                {
                    string o = UniquePath(file, ".docx");
                    Office.PdfToDocx(file, o);
                    outputs.Add(o);
                }
                return outputs;
            }

            if (IsOfficeDoc(file))
            {
                string o = UniquePath(file, "." + key);
                Office.Convert(file, o, key);
                outputs.Add(o);
                return outputs;
            }

            throw new NotSupportedException("This file type is not supported.");
        }

        // ---------- images -> PDF ----------

        static void ImagesToPdf(IEnumerable<string> files, string output)
        {
            try
            {
                using (var stream = new SKFileWStream(output))
                using (var doc = SKDocument.CreatePdf(stream))
                {
                    foreach (var f in files)
                    {
                        using (var img = ImageIO.LoadForPdf(f))
                        {
                            bool landscape = img.Width > img.Height;
                            float pw = landscape ? 842f : 595f;   // A4 in points
                            float ph = landscape ? 595f : 842f;
                            float s = Math.Min(pw / img.Width, ph / img.Height);
                            float dw = img.Width * s, dh = img.Height * s;
                            var rect = SKRect.Create((pw - dw) / 2f, (ph - dh) / 2f, dw, dh);

                            using (var canvas = doc.BeginPage(pw, ph))
                            using (var paint = new SKPaint { FilterQuality = SKFilterQuality.High, IsAntialias = true })
                            {
                                canvas.Clear(SKColors.White);
                                canvas.DrawImage(img, rect, paint);
                                doc.EndPage();
                            }
                        }
                    }
                    doc.Close();
                }
            }
            catch
            {
                try { if (File.Exists(output)) File.Delete(output); } catch { }
                throw;
            }
        }

        // ---------- naming ----------

        public static string UniquePath(string source, string newExt)
            => UniquePathIn(Path.GetDirectoryName(source), Path.GetFileNameWithoutExtension(source), newExt);

        public static string UniquePathIn(string dir, string name, string ext)
        {
            string p = Path.Combine(dir, name + ext);
            int i = 1;
            while (File.Exists(p)) p = Path.Combine(dir, $"{name} ({i++}){ext}");
            return p;
        }
    }

    // =====================================================================
    // Image decoding / encoding (SkiaSharp, with Windows WIC as fallback)
    // =====================================================================
    internal static class ImageIO
    {
        public static SKBitmap Load(string path)
        {
            byte[] bytes = File.ReadAllBytes(path);
            SKBitmap bmp = null;

            using (var data = SKData.CreateCopy(bytes))
            using (var codec = SKCodec.Create(data))
            {
                if (codec != null)
                {
                    var decoded = SKBitmap.Decode(codec);
                    if (decoded != null) bmp = ApplyOrigin(decoded, codec.EncodedOrigin);
                }
            }

            if (bmp == null)
            {
                // TIFF, HEIC, etc. -> let Windows decode it
                byte[] png = Sta.Run(() => WicToPng(bytes));
                bmp = SKBitmap.Decode(png);
            }
            if (bmp == null) throw new InvalidDataException("Could not read this image.");

            if (bmp.ColorType != SKImageInfo.PlatformColorType)
            {
                var copy = bmp.Copy(SKImageInfo.PlatformColorType);
                if (copy != null) { bmp.Dispose(); bmp = copy; }
            }
            return bmp;
        }

        /// <summary>Image for embedding in a PDF. Untouched JPEGs are embedded as-is (no quality loss, small file).</summary>
        public static SKImage LoadForPdf(string path)
        {
            byte[] bytes = File.ReadAllBytes(path);
            using (var data = SKData.CreateCopy(bytes))
            using (var codec = SKCodec.Create(data))
            {
                if (codec != null && codec.EncodedFormat == SKEncodedImageFormat.Jpeg && codec.EncodedOrigin == SKEncodedOrigin.TopLeft)
                {
                    var img = SKImage.FromEncodedData(bytes);
                    if (img != null) return img;
                }
            }

            using (var bmp = Load(path))
            {
                string ext = Path.GetExtension(path).ToLowerInvariant();
                if (ext == ".jpg" || ext == ".jpeg" || ext == ".jfif" || ext == ".heic" || ext == ".heif")
                    return SKImage.FromEncodedData(Encode(bmp, "jpg"));
                return SKImage.FromPixelCopy(bmp.PeekPixels());
            }
        }

        public static byte[] Encode(SKBitmap bmp, string key)
        {
            switch (key)
            {
                case "png": return EncodeSkia(bmp, SKEncodedImageFormat.Png, 100);
                case "jpg":
                    using (var flat = Flatten(bmp)) return EncodeSkia(flat, SKEncodedImageFormat.Jpeg, 92);
                case "webp": return EncodeSkia(bmp, SKEncodedImageFormat.Webp, 90);
                case "ico": return MakeIco(bmp);
                case "bmp":
                case "tiff":
                    byte[] png = EncodeSkia(bmp, SKEncodedImageFormat.Png, 100);
                    return Sta.Run(() => WpfReencode(png, key));
                default: throw new NotSupportedException("Unknown image format: " + key);
            }
        }

        static byte[] EncodeSkia(SKBitmap bmp, SKEncodedImageFormat fmt, int quality)
        {
            using (var img = SKImage.FromBitmap(bmp))
            using (var data = img.Encode(fmt, quality))
            {
                if (data == null) throw new InvalidOperationException("Encoding to " + fmt + " failed.");
                return data.ToArray();
            }
        }

        public static SKBitmap Flatten(SKBitmap src)
        {
            var dst = new SKBitmap(new SKImageInfo(src.Width, src.Height, SKImageInfo.PlatformColorType, SKAlphaType.Premul));
            using (var c = new SKCanvas(dst))
            {
                c.Clear(SKColors.White);
                c.DrawBitmap(src, 0, 0);
            }
            return dst;
        }

        static SKBitmap ApplyOrigin(SKBitmap src, SKEncodedOrigin origin)
        {
            if (origin == SKEncodedOrigin.TopLeft) return src;
            int w = src.Width, h = src.Height;
            bool swap = origin == SKEncodedOrigin.LeftTop || origin == SKEncodedOrigin.RightTop ||
                        origin == SKEncodedOrigin.RightBottom || origin == SKEncodedOrigin.LeftBottom;
            var dst = new SKBitmap(swap ? h : w, swap ? w : h, src.ColorType, src.AlphaType);
            using (var c = new SKCanvas(dst))
            {
                c.Clear(SKColors.Transparent);
                switch (origin)
                {
                    case SKEncodedOrigin.TopRight: c.Translate(w, 0); c.Scale(-1, 1); break;
                    case SKEncodedOrigin.BottomRight: c.Translate(w, h); c.RotateDegrees(180); break;
                    case SKEncodedOrigin.BottomLeft: c.Translate(0, h); c.Scale(1, -1); break;
                    case SKEncodedOrigin.LeftTop: c.Scale(-1, 1); c.RotateDegrees(90); break;
                    case SKEncodedOrigin.RightTop: c.Translate(h, 0); c.RotateDegrees(90); break;
                    case SKEncodedOrigin.RightBottom: c.Translate(h, w); c.Scale(1, -1); c.RotateDegrees(90); break;
                    case SKEncodedOrigin.LeftBottom: c.Translate(0, w); c.RotateDegrees(270); break;
                }
                c.DrawBitmap(src, 0, 0);
            }
            src.Dispose();
            return dst;
        }

        static byte[] MakeIco(SKBitmap src)
        {
            int[] sizes = { 16, 32, 48, 256 };
            var pngs = new List<byte[]>();
            foreach (int size in sizes)
            {
                using (var sq = new SKBitmap(new SKImageInfo(size, size, SKImageInfo.PlatformColorType, SKAlphaType.Premul)))
                {
                    using (var c = new SKCanvas(sq))
                    using (var p = new SKPaint { FilterQuality = SKFilterQuality.High, IsAntialias = true })
                    {
                        c.Clear(SKColors.Transparent);
                        float s = Math.Min((float)size / src.Width, (float)size / src.Height);
                        var r = SKRect.Create((size - src.Width * s) / 2f, (size - src.Height * s) / 2f, src.Width * s, src.Height * s);
                        c.DrawBitmap(src, r, p);
                    }
                    pngs.Add(EncodeSkia(sq, SKEncodedImageFormat.Png, 100));
                }
            }

            using (var ms = new MemoryStream())
            using (var w = new BinaryWriter(ms))
            {
                w.Write((short)0); w.Write((short)1); w.Write((short)sizes.Length);
                int offset = 6 + 16 * sizes.Length;
                for (int i = 0; i < sizes.Length; i++)
                {
                    byte d = (byte)(sizes[i] >= 256 ? 0 : sizes[i]);
                    w.Write(d); w.Write(d); w.Write((byte)0); w.Write((byte)0);
                    w.Write((short)1); w.Write((short)32);
                    w.Write(pngs[i].Length); w.Write(offset);
                    offset += pngs[i].Length;
                }
                foreach (var png in pngs) w.Write(png);
                w.Flush();
                return ms.ToArray();
            }
        }

        static byte[] WicToPng(byte[] bytes)
        {
            var dec = WpfImg.BitmapDecoder.Create(new MemoryStream(bytes), WpfImg.BitmapCreateOptions.None, WpfImg.BitmapCacheOption.OnLoad);
            var conv = new WpfImg.FormatConvertedBitmap(dec.Frames[0], WpfMedia.PixelFormats.Bgra32, null, 0);
            var enc = new WpfImg.PngBitmapEncoder();
            enc.Frames.Add(WpfImg.BitmapFrame.Create(conv));
            using (var ms = new MemoryStream()) { enc.Save(ms); return ms.ToArray(); }
        }

        static byte[] WpfReencode(byte[] png, string key)
        {
            var dec = new WpfImg.PngBitmapDecoder(new MemoryStream(png), WpfImg.BitmapCreateOptions.PreservePixelFormat, WpfImg.BitmapCacheOption.OnLoad);
            WpfImg.BitmapEncoder enc = key == "bmp"
                ? (WpfImg.BitmapEncoder)new WpfImg.BmpBitmapEncoder()
                : new WpfImg.TiffBitmapEncoder { Compression = WpfImg.TiffCompressOption.Lzw };
            enc.Frames.Add(WpfImg.BitmapFrame.Create(dec.Frames[0]));
            using (var ms = new MemoryStream()) { enc.Save(ms); return ms.ToArray(); }
        }
    }

    // =====================================================================
    // PDF rendering (built into Windows: Windows.Data.Pdf)
    // =====================================================================
    internal static class PdfRender
    {
        public static async Task<List<byte[]>> RenderPagesAsync(string path, double dpi)
        {
            var file = await global::Windows.Storage.StorageFile.GetFileFromPathAsync(path);
            var doc = await WinPdf.PdfDocument.LoadFromFileAsync(file);
            var pages = new List<byte[]>();
            for (uint i = 0; i < doc.PageCount; i++)
            {
                using (var page = doc.GetPage(i))
                using (var ras = new WinStreams.InMemoryRandomAccessStream())
                {
                    double scale = dpi / 96.0;
                    double w = page.Size.Width * scale, h = page.Size.Height * scale;
                    double cap = 9000.0 / Math.Max(w, h);
                    if (cap < 1) { w *= cap; h *= cap; }

                    var opts = new WinPdf.PdfPageRenderOptions
                    {
                        DestinationWidth = (uint)Math.Max(1, Math.Round(w)),
                        DestinationHeight = (uint)Math.Max(1, Math.Round(h)),
                        BitmapEncoderId = WinImg.BitmapEncoder.PngEncoderId
                    };
                    await page.RenderToStreamAsync(ras, opts);
                    pages.Add(await WinRt.ReadAllAsync(ras));
                }
            }
            return pages;
        }
    }

    // =====================================================================
    // OCR (built into Windows: Windows.Media.Ocr)
    // =====================================================================
    internal static class Ocr
    {
        public static async Task<string> RecognizeAsync(SKBitmap source)
        {
            var engine = WinOcr.OcrEngine.TryCreateFromUserProfileLanguages();
            if (engine == null)
                throw new InvalidOperationException("Windows OCR isn't available for your languages. Add English (or another language) in Settings > Time & language > Language.");

            uint max = WinOcr.OcrEngine.MaxImageDimension;
            int w = source.Width, h = source.Height;
            double scale = 1;
            if (Math.Max(w, h) < 1600) scale = Math.Min(2.0, (double)max / Math.Max(w, h));   // small text reads better when enlarged
            if (Math.Max(w, h) * scale > max) scale = (double)max / Math.Max(w, h);

            byte[] png;
            using (var flat = ImageIO.Flatten(source))
            {
                if (Math.Abs(scale - 1) > 0.01)
                {
                    var info = new SKImageInfo(Math.Max(1, (int)(w * scale)), Math.Max(1, (int)(h * scale)), SKImageInfo.PlatformColorType, SKAlphaType.Premul);
                    using (var resized = flat.Resize(info, SKFilterQuality.High))
                    using (var img = SKImage.FromBitmap(resized))
                    using (var data = img.Encode(SKEncodedImageFormat.Png, 100)) png = data.ToArray();
                }
                else
                {
                    using (var img = SKImage.FromBitmap(flat))
                    using (var data = img.Encode(SKEncodedImageFormat.Png, 100)) png = data.ToArray();
                }
            }

            using (var ras = new WinStreams.InMemoryRandomAccessStream())
            {
                await WinRt.WriteAllAsync(ras, png);
                var decoder = await WinImg.BitmapDecoder.CreateAsync(ras);
                using (var sb = await decoder.GetSoftwareBitmapAsync(WinImg.BitmapPixelFormat.Bgra8, WinImg.BitmapAlphaMode.Premultiplied))
                {
                    var result = await engine.RecognizeAsync(sb);
                    var text = new StringBuilder();
                    foreach (var line in result.Lines) text.AppendLine(line.Text);
                    return text.ToString();
                }
            }
        }
    }

    internal static class WinRt
    {
        public static async Task<byte[]> ReadAllAsync(WinStreams.IRandomAccessStream ras)
        {
            uint size = (uint)ras.Size;
            var bytes = new byte[size];
            using (var input = ras.GetInputStreamAt(0))
            using (var reader = new WinStreams.DataReader(input))
            {
                await reader.LoadAsync(size);
                reader.ReadBytes(bytes);
            }
            return bytes;
        }

        public static async Task WriteAllAsync(WinStreams.IRandomAccessStream ras, byte[] bytes)
        {
            using (var writer = new WinStreams.DataWriter(ras))
            {
                writer.WriteBytes(bytes);
                await writer.StoreAsync();
                await writer.FlushAsync();
                writer.DetachStream();
            }
            ras.Seek(0);
        }
    }

    // =====================================================================
    // Office documents: Microsoft Office (if installed) or LibreOffice (free)
    // =====================================================================
    internal static class Office
    {
        static readonly Lazy<bool> word = new Lazy<bool>(() => Type.GetTypeFromProgID("Word.Application") != null);
        static readonly Lazy<bool> excel = new Lazy<bool>(() => Type.GetTypeFromProgID("Excel.Application") != null);
        static readonly Lazy<bool> powerpoint = new Lazy<bool>(() => Type.GetTypeFromProgID("PowerPoint.Application") != null);
        static readonly Lazy<string> soffice = new Lazy<string>(FindSoffice);

        public static bool HasWord => word.Value;
        public static bool HasExcel => excel.Value;
        public static bool HasPowerPoint => powerpoint.Value;
        public static bool HasLibre => soffice.Value != null;

        static readonly Dictionary<string, int> WordFormats = new Dictionary<string, int>
        { ["pdf"] = 17, ["docx"] = 16, ["doc"] = 0, ["odt"] = 23, ["rtf"] = 6, ["txt"] = 7 };
        static readonly Dictionary<string, int> ExcelFormats = new Dictionary<string, int>
        { ["xlsx"] = 51, ["xls"] = 56, ["ods"] = 60, ["csv"] = 62 };
        static readonly Dictionary<string, int> PptFormats = new Dictionary<string, int>
        { ["pdf"] = 32, ["pptx"] = 24, ["ppt"] = 1, ["odp"] = 35 };

        static readonly Dictionary<string, string> LibreFilters = new Dictionary<string, string>
        {
            ["pdf"] = "pdf",
            ["docx"] = "docx:MS Word 2007 XML",
            ["doc"] = "doc:MS Word 97",
            ["odt"] = "odt",
            ["rtf"] = "rtf",
            ["txt"] = "txt:Text (encoded):UTF8",
            ["xlsx"] = "xlsx:Calc MS Excel 2007 XML",
            ["xls"] = "xls:MS Excel 97",
            ["ods"] = "ods",
            ["csv"] = "csv:Text - txt - csv (StarCalc):44,34,76",
            ["pptx"] = "pptx:Impress MS PowerPoint 2007 XML",
            ["ppt"] = "ppt:MS PowerPoint 97",
            ["odp"] = "odp",
        };

        public static void Convert(string input, string output, string key)
        {
            string ext = Path.GetExtension(input).ToLowerInvariant();
            bool writer = new[] { ".doc", ".docx", ".odt", ".rtf", ".txt" }.Contains(ext);
            bool calc = new[] { ".xls", ".xlsx", ".ods", ".csv" }.Contains(ext);

            if (writer && HasWord) { WordSave(input, output, key); return; }
            if (calc && HasExcel) { ExcelSave(input, output, key); return; }
            if (!writer && !calc && HasPowerPoint) { PptSave(input, output, key); return; }
            if (HasLibre) { Libre(input, output, LibreFilters[key], null); return; }
            throw new InvalidOperationException("Install Microsoft Office or the free LibreOffice to convert documents.");
        }

        public static void PdfToDocx(string input, string output)
        {
            if (HasWord)
            {
                try
                {
                    using (var k = Registry.CurrentUser.CreateSubKey(@"Software\Microsoft\Office\16.0\Word\Options"))
                        k?.SetValue("DisableConvertPdfWarning", 1, RegistryValueKind.DWord);
                }
                catch { }
                WordSave(input, output, "docx");
                return;
            }
            if (HasLibre) { Libre(input, output, LibreFilters["docx"], "writer_pdf_import"); return; }
            throw new InvalidOperationException("PDF to Word needs Microsoft Word or the free LibreOffice.");
        }

        static void WordSave(string input, string output, string key)
        {
            WithApp("Word.Application", app =>
            {
                try { app.Visible = false; } catch { }
                app.DisplayAlerts = 0;
                dynamic doc = app.Documents.Open(FileName: input, ConfirmConversions: false, ReadOnly: true,
                                                 AddToRecentFiles: false, Visible: false, NoEncodingDialog: true);
                try
                {
                    if (key == "pdf") doc.ExportAsFixedFormat(output, 17);
                    else if (key == "txt") doc.SaveAs2(FileName: output, FileFormat: 7, Encoding: 65001);
                    else doc.SaveAs2(FileName: output, FileFormat: WordFormats[key]);
                }
                finally
                {
                    try { doc.Close(0); } catch { }
                    Release(doc);
                }
            }, app => (int)app.Documents.Count, app => app.Quit(0));
        }

        static void ExcelSave(string input, string output, string key)
        {
            WithApp("Excel.Application", app =>
            {
                app.Visible = false;
                app.DisplayAlerts = false;
                dynamic wb = app.Workbooks.Open(input, 0, true);
                try
                {
                    if (key == "pdf") wb.ExportAsFixedFormat(0, output);
                    else if (key == "csv")
                    {
                        try { wb.SaveAs(output, 62); } catch { wb.SaveAs(output, 6); }   // UTF-8 CSV, or plain CSV on older Excel
                    }
                    else wb.SaveAs(output, ExcelFormats[key]);
                }
                finally
                {
                    try { wb.Close(false); } catch { }
                    Release(wb);
                }
            }, app => (int)app.Workbooks.Count, app => app.Quit());
        }

        static void PptSave(string input, string output, string key)
        {
            WithApp("PowerPoint.Application", app =>
            {
                dynamic pres = app.Presentations.Open(input, -1, 0, 0);   // ReadOnly, not Untitled, no window
                try { pres.SaveAs(output, PptFormats[key]); }
                finally
                {
                    try { pres.Close(); } catch { }
                    Release(pres);
                }
            }, app => (int)app.Presentations.Count, app => app.Quit());
        }

        // Runs Office automation on its own STA thread; only quits Office if the user has nothing else open in it.
        static void WithApp(string progId, Action<dynamic> work, Func<dynamic, int> openCount, Action<dynamic> quit)
        {
            Sta.Run(() =>
            {
                dynamic app = Activator.CreateInstance(Type.GetTypeFromProgID(progId));
                try { work(app); }
                finally
                {
                    try { if (openCount(app) == 0) quit(app); } catch { }
                    Release(app);
                }
            });
        }

        static void Release(object o)
        {
            try { if (o != null && Marshal.IsComObject(o)) Marshal.FinalReleaseComObject(o); } catch { }
        }

        static string FindSoffice()
        {
            var roots = new[]
            {
                Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles),
                Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86),
            };
            foreach (var r in roots)
            {
                if (string.IsNullOrEmpty(r)) continue;
                string p = Path.Combine(r, "LibreOffice", "program", "soffice.exe");
                if (File.Exists(p)) return p;
            }
            return null;
        }

        static void Libre(string input, string output, string filter, string infilter)
        {
            string outDir = Path.Combine(Path.GetTempPath(), "FormatWheel_" + Guid.NewGuid().ToString("N"));
            string profile = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "FormatWheel", "lo-profile");
            Directory.CreateDirectory(outDir);
            Directory.CreateDirectory(profile);
            try
            {
                var psi = new ProcessStartInfo(soffice.Value) { UseShellExecute = false, CreateNoWindow = true };
                psi.ArgumentList.Add("-env:UserInstallation=" + new Uri(profile).AbsoluteUri);
                psi.ArgumentList.Add("--headless");
                psi.ArgumentList.Add("--norestore");
                psi.ArgumentList.Add("--nolockcheck");
                if (infilter != null) psi.ArgumentList.Add("--infilter=" + infilter);
                psi.ArgumentList.Add("--convert-to");
                psi.ArgumentList.Add(filter);
                psi.ArgumentList.Add("--outdir");
                psi.ArgumentList.Add(outDir);
                psi.ArgumentList.Add(input);

                using (var p = Process.Start(psi))
                {
                    if (!p.WaitForExit(180000))
                    {
                        try { p.Kill(true); } catch { }
                        throw new TimeoutException("LibreOffice took too long.");
                    }
                }

                string produced = Directory.GetFiles(outDir).FirstOrDefault();
                if (produced == null) throw new InvalidOperationException("LibreOffice could not convert this file.");
                File.Move(produced, output);
            }
            finally
            {
                try { Directory.Delete(outDir, true); } catch { }
            }
        }
    }

    internal static class Sta
    {
        public static T Run<T>(Func<T> func)
        {
            T result = default;
            Exception error = null;
            var t = new Thread(() =>
            {
                try { result = func(); }
                catch (Exception e) { error = e; }
            });
            t.SetApartmentState(ApartmentState.STA);
            t.IsBackground = true;
            t.Start();
            t.Join();
            if (error != null) System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(error).Throw();
            return result;
        }

        public static void Run(Action action) => Run<object>(() => { action(); return null; });
    }

    internal static class Log
    {
        public static string Folder => Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "FormatWheel");
        public static string FilePath => Path.Combine(Folder, "log.txt");

        public static void Write(Exception ex) => Write(ex?.ToString() ?? "unknown error");

        public static void Write(string msg)
        {
            try
            {
                Directory.CreateDirectory(Folder);
                File.AppendAllText(FilePath, $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] {msg}{Environment.NewLine}");
            }
            catch { }
        }
    }
}
