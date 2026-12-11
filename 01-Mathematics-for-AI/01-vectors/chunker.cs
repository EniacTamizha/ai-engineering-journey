// ======================================================================
// RAG Indexing Lab - file in, chunks out
//
// WHAT IT DOES
//   Give it a file (or a folder). It extracts, cleans, structures and chunks the content, then
//   writes the chunks as JSON plus a readable listing. Embedding, indexing and the database come
//   next and will read the .chunks.json file this program produces.
//
// FLOW
//   Main()        configuration: model gateway, chunk sizes, switches        <- edit here
//   RAGLayers()   input loop, then for every file:
//     Layer 1  Extraction()      file -> blocks that keep page / slide / sheet / row / line / XML path
//     Layer 2  Cleaning()        lossless text repair (checked: letters and digits stay identical)
//     Layer 3  Structuring()     PDF: stitch page breaks, find headings and numbered clauses
//     Layer 4  Chunking()        five chunkers, chosen by block type (clause, record, table, slide, code)
//     Layer 5  ContextHeaders()  OPTIONAL: the chat model adds one context sentence (off by default)
//
// ORDER OF THIS FILE (search for the banner)
//   MAIN, RAG LAYERS            configuration and the layer order
//   LAYER 1: EXTRACTION         dispatcher, then one extractor per format, then file safety checks
//   LAYERS 2 AND 3              shared patterns, Cleaning(), Structuring(), outline
//   LAYER 4: CHUNKING           dispatcher and the five chunkers
//   LAYER 5: CONTEXT HEADERS    optional chat-model step
//   OUTPUT                      JSON / file / console helpers
//   MODELS                      block model, MODEL CLIENT, SETTINGS, CHUNK OUTPUT MODEL
//
// OUTPUT (in a "rag_output" folder beside the source file)
//   <name>.chunks.json   <name>.chunks.txt   (+ .extracted.json  .structured.json  .outline.txt)
//
// NuGet packages: PdfPig, DocumentFormat.OpenXml, ExcelDataReader
// ======================================================================
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Security.Cryptography;
using System.Text;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Xml;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using ExcelDataReader;
using UglyToad.PdfPig;
using UglyToad.PdfPig.DocumentLayoutAnalysis.TextExtractor;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;
using W = DocumentFormat.OpenXml.Wordprocessing;

class Program
{
    // ------------------------------ settings ------------------------------
    const long MaxFileSizeBytes = 200L * 1024 * 1024;
    const int EdgeLineCount = 3;               // lines at top/bottom of a page checked for headers/footers
    const double RepeatedLineMinShare = 0.40;  // a line must repeat on 40% of pages to be boilerplate
    const int NearEmptyPageWords = 15;
    const int MaxLinesPerTextBlock = 120;

    // ==================================================================
    // MAIN  -  all configuration lives here. No secrets in code:
    //    every gateway value can also come from an environment variable.
    // ==================================================================
    static async Task Main(string[] args)
    {
        var settings = new AppSettings
        {
            // ---- model gateway: replace the "demo ..." values, or set the RAG_* variables ----
            Models = new ModelSettings
            {
                ChatUrl = Env("RAG_CHAT_URL", "https://cap-ai-bsbcedcadkhsabf2.a02.azurefd.net/hub/text/small"),
                ChatModel = Env("RAG_CHAT_MODEL", "gpt-5.4"),
                EmbeddingUrl = Env("RAG_EMBEDDING_URL", "https://cap-ai-bsbcedcadkhsabf2.a02.azurefd.net/hub/text/vector"),
                EmbeddingModel = Env("RAG_EMBEDDING_MODEL", "text-embedding-3-small"),
                CallerId = Env("RAG_CALLER_ID", "AOAI-CLIENT-91C6F407"),   // sent as the X-Caller-ID header
                TrustAnyCertificate = true,                     // same as your sample; internal gateways only
                TimeoutSeconds = 120,
                MaxCompletionTokens = 4000,
                MaxRetries = 2
            },

            // ---- chunk sizes (words). Starting values, tune them against real questions ----
            Chunking = new ChunkSettings
            {
                TargetWords = 300,      // pack clauses/paragraphs up to about this size
                MinWords = 60,          // below this a chunk is merged with a neighbour when it fits
                MaxWords = 450,         // hard ceiling; bigger blocks are cut at line/sentence boundaries
                RecordsPerChunk = 10    // spreadsheet rows / XML records per chunk
            },

            // ---- switches ----
            UseContextHeaders = false,      // Layer 5: ask the chat model for a one-line context per chunk
            MaxContextHeaderCalls = 300,    // safety limit for Layer 5
            SaveIntermediateFiles = true,   // also write .extracted.json, .structured.json, .outline.txt
            Verbose = false                 // true = full report after every layer
        };

        await RAGLayers(settings, args);
    }

    static string Env(string name, string fallback)
    {
        string? value = Environment.GetEnvironmentVariable(name);
        return string.IsNullOrWhiteSpace(value) ? fallback : value.Trim();
    }

    // ==================================================================
    // RAG LAYERS  -  the input loop. Per file the layer order is fixed:
    //    Extraction -> Cleaning -> Structuring -> Chunking -> (ContextHeaders)
    // ==================================================================
    static readonly HashSet<string> SupportedExtensions = new(StringComparer.OrdinalIgnoreCase)
    {
        ".pdf", ".docx", ".pptx", ".xlsx", ".xls", ".csv", ".txt", ".md", ".xml"
    };

    static async Task RAGLayers(AppSettings settings, string[] args)
    {
        Console.OutputEncoding = Encoding.UTF8;

        try
        {
            settings.Chunking.Validate();
        }
        catch (ArgumentException ex)
        {
            Console.WriteLine($"Invalid chunk settings: {ex.Message}");
            return;
        }

        Console.WriteLine("RAG Indexing Lab - file in, chunks out");
        Console.WriteLine("Layers : 1 Extraction > 2 Cleaning > 3 Structuring > 4 Chunking > 5 Context headers (optional)");
        Console.WriteLine("Formats: .pdf .docx .pptx .xlsx .xls .csv .txt .md .xml");
        Console.WriteLine($"Chunks : target {settings.Chunking.TargetWords} words (min {settings.Chunking.MinWords}, max {settings.Chunking.MaxWords}), " +
                          $"{settings.Chunking.RecordsPerChunk} records per chunk");
        Console.WriteLine($"Models : chat {(settings.Models.ChatConfigured ? "configured" : "not configured")}, " +
                          $"embedding {(settings.Models.EmbeddingConfigured ? "configured" : "not configured")}, " +
                          $"context headers {(settings.UseContextHeaders ? "ON" : "off")}");

        using var models = settings.Models.ChatConfigured || settings.Models.EmbeddingConfigured
            ? new ModelClient(settings.Models)
            : null;

        // Non-interactive: dotnet run -- "C:\docs\policy.pdf" "C:\docs\more"
        if (args.Length > 0)
        {
            foreach (string arg in args)
                await ProcessPath(arg.Trim().Trim('"'), settings, models);
            return;
        }

        while (true)
        {
            Console.Write("\nFile or folder path (T = test models, blank = exit): ");
            string? input = Console.ReadLine()?.Trim().Trim('"');
            if (string.IsNullOrWhiteSpace(input)) return;

            if (input.Equals("t", StringComparison.OrdinalIgnoreCase))
            {
                await TestModels(models, settings.Models);
                continue;
            }

            await ProcessPath(input, settings, models);
        }
    }

    static async Task ProcessPath(string path, AppSettings settings, ModelClient? models)
    {
        if (Directory.Exists(path))
        {
            var files = Directory.EnumerateFiles(path)
                .Where(f => SupportedExtensions.Contains(Path.GetExtension(f)))
                .OrderBy(f => f, StringComparer.OrdinalIgnoreCase)
                .ToList();

            if (files.Count == 0)
            {
                Console.WriteLine("No supported files in that folder.");
                return;
            }

            Console.WriteLine($"{files.Count} file(s) found.");
            foreach (string file in files)
                await ProcessFile(file, settings, models);
            return;
        }

        if (!File.Exists(path))
        {
            Console.WriteLine("File or folder not found.");
            return;
        }

        await ProcessFile(path, settings, models);
    }

    // One file through every layer. Layers 1-3 are model-free and lossless; Layer 5 is optional.
    static async Task ProcessFile(string path, AppSettings settings, ModelClient? models)
    {
        Console.WriteLine();
        Console.WriteLine(new string('#', 78));
        Console.WriteLine($"# {Path.GetFileName(path)}");
        Console.WriteLine(new string('#', 78));

        try
        {
            var timer = new Stopwatch();
            var times = new List<LayerTiming>();

            // LAYER 1: EXTRACTION  (file -> blocks with their source location)
            timer.Restart();
            ExtractedDocument extracted = Extraction(path);
            times.Add(new LayerTiming("1 Extraction ", timer.ElapsedMilliseconds,
                $"{extracted.Blocks.Count:N0} blocks via {extracted.Extractor}"));
            if (settings.Verbose) PrintSummary(extracted, timer.ElapsedMilliseconds, "LAYER 1: EXTRACTION");

            // LAYER 2: CLEANING  (lossless: letters and digits are verified unchanged)
            timer.Restart();
            ExtractedDocument cleaned = Cleaning(extracted);
            times.Add(new LayerTiming("2 Cleaning   ", timer.ElapsedMilliseconds,
                $"{MetaText(cleaned, "cleaningBlocksChanged")} blocks changed, {MetaText(cleaned, "cleaningLineJoins")} line joins, " +
                $"{MetaText(cleaned, "cleaningBlocksReverted")} reverted"));
            if (settings.Verbose) PrintCleaningReport(cleaned, timer.ElapsedMilliseconds);

            // LAYER 3: STRUCTURING  (PDF: stitch page breaks, headings, numbered clauses)
            timer.Restart();
            ExtractedDocument structured = Structuring(cleaned);
            string structureNote = structured.Metadata.ContainsKey("structureHeadings")
                ? $"{MetaText(structured, "structureHeadings")} headings, {MetaText(structured, "structureClauses")} clauses, " +
                  $"{MetaText(structured, "pageBreakStitches")} page-break stitches"
                : "structure already provided by the extractor";
            times.Add(new LayerTiming("3 Structuring", timer.ElapsedMilliseconds, structureNote));
            if (settings.Verbose) PrintSummary(structured, timer.ElapsedMilliseconds, "LAYER 3: STRUCTURING");

            // LAYER 4: CHUNKING  (the deliverable of this program)
            timer.Restart();
            ChunkSet chunkSet = Chunking(structured, settings.Chunking);
            times.Add(new LayerTiming("4 Chunking   ", timer.ElapsedMilliseconds, $"{chunkSet.Chunks.Count:N0} chunks"));

            // LAYER 5: CONTEXT HEADERS  (optional, needs the chat model)
            if (settings.UseContextHeaders)
            {
                timer.Restart();
                await ContextHeaders(chunkSet, models, settings);
                times.Add(new LayerTiming("5 Ctx headers", timer.ElapsedMilliseconds,
                    $"{chunkSet.Stats.ContextHeadersAdded} added, {chunkSet.Stats.ContextHeadersRejected} rejected"));
            }

            // OUTPUT
            var saved = new List<string>
            {
                SaveFile(path, ".chunks.json", ToJson(chunkSet)),
                SaveFile(path, ".chunks.txt", BuildChunkListing(chunkSet))
            };
            if (settings.SaveIntermediateFiles)
            {
                saved.Add(SaveFile(path, ".extracted.json", ToJson(extracted)));
                saved.Add(SaveFile(path, ".structured.json", ToJson(structured)));
                saved.Add(SaveFile(path, ".outline.txt", BuildOutline(structured)));
            }

            PrintChunkReport(chunkSet, times, saved);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed: {ex.Message}");
        }
    }

    static string MetaText(ExtractedDocument d, string key) => d.Metadata.GetValueOrDefault(key) ?? "0";

    // Connectivity check for both models (menu option T).
    static async Task TestModels(ModelClient? models, ModelSettings s)
    {
        if (models == null)
        {
            Console.WriteLine("No model URL is configured. Set it in Main() or in RAG_CHAT_URL / RAG_EMBEDDING_URL.");
            return;
        }

        if (s.ChatConfigured)
        {
            try
            {
                string reply = await models.ChatAsync("Reply with the single word OK.", "ping");
                Console.WriteLine($"Chat      : {s.ChatModel} replied \"{Truncate(reply, 80)}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Chat      : FAILED - {ex.Message}");
            }
        }
        else Console.WriteLine("Chat      : not configured");

        if (s.EmbeddingConfigured)
        {
            try
            {
                float[] vector = await models.EmbedAsync("ping");
                string first = string.Join(", ", vector.Take(3).Select(v => v.ToString("0.0000", CultureInfo.InvariantCulture)));
                Console.WriteLine($"Embedding : {s.EmbeddingModel} returned {vector.Length} dimensions (first values: {first})");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Embedding : FAILED - {ex.Message}");
            }
        }
        else Console.WriteLine("Embedding : not configured");
    }

    // ==================================================================
    // LAYER 1: EXTRACTION  (dispatcher, then one extractor per format)
    // ==================================================================
    static ExtractedDocument Extraction(string filePath)
    {
        string ext = Path.GetExtension(filePath).ToLowerInvariant();

        if (ext == ".doc")
            throw new NotSupportedException(
                "Legacy .doc (binary Word) is not supported. Open it in Word and save it as .docx first.");

        ValidateFile(filePath, ext);

        var doc = new ExtractedDocument
        {
            DocumentId = HashFile(filePath),
            FileName = Path.GetFileName(filePath),
            FileType = ext,
            FileSizeBytes = new FileInfo(filePath).Length,
            ExtractedAtUtc = DateTime.UtcNow
        };

        switch (ext)
        {
            case ".pdf": ExtractPdf(filePath, doc); break;
            case ".docx": ExtractWord(filePath, doc); break;
            case ".pptx": ExtractPowerPoint(filePath, doc); break;
            case ".csv":
            case ".xls":
            case ".xlsx": ExtractSpreadsheet(filePath, ext, doc); break;
            case ".txt":
            case ".md": ExtractText(filePath, ext, doc); break;
            case ".xml": ExtractXml(filePath, doc); break;
            default: throw new NotSupportedException($"Unsupported file format: {ext}");
        }

        FinalizeDocument(doc);
        return doc;
    }

    // ==================================================================
    // PDF  (PdfPig content-order text, audited header/footer removal)
    // ==================================================================
    static void ExtractPdf(string filePath, ExtractedDocument doc)
    {
        doc.Extractor = "PdfPig ContentOrderTextExtractor";

        var pages = new List<PdfPageData>();
        long baselineTokens = 0, matchedTokens = 0;

        try
        {
            using var pdf = PdfDocument.Open(filePath);
            foreach (var page in pdf.GetPages())
            {
                string baseline = page.Text ?? string.Empty;
                string ordered = NormalizeNewlines(ContentOrderTextExtractor.GetText(page));

                // fidelity check: how many baseline words survive in the content-order text
                var (total, matched) = TokenCoverage(baseline, ordered);
                baselineTokens += total;
                matchedTokens += matched;

                pages.Add(new PdfPageData(page.Number, ordered));
            }
        }
        catch (Exception ex) when (ex.GetType().Name.Contains("Encrypted", StringComparison.OrdinalIgnoreCase))
        {
            throw new InvalidDataException("The PDF is password-protected. Remove the password and retry.");
        }

        doc.Metadata["pageCount"] = pages.Count.ToString();
        doc.Metadata["pageNumbers"] = "available";

        HashSet<string> repeated = DetectRepeatedEdgeLines(pages);
        var removedSamples = new List<string>();
        var emptyPages = new List<int>();
        var nearEmptyPages = new List<int>();
        var pageBlocks = new List<ExtractedBlock>();

        foreach (var page in pages)
        {
            var lines = page.Text.Split('\n').Select(l => l.Trim()).Where(l => l.Length > 0).ToList();
            var kept = new List<string>();
            var removedHere = new List<string>();

            for (int i = 0; i < lines.Count; i++)
            {
                bool isEdge = i < EdgeLineCount || i >= lines.Count - EdgeLineCount;
                bool drop = isEdge &&
                            (repeated.Contains(EdgeKey(lines[i])) || IsBarePageNumber(lines[i], page.Number));
                if (drop)
                {
                    removedHere.Add(lines[i]);
                    if (removedSamples.Count < 10 && !removedSamples.Contains(lines[i]))
                        removedSamples.Add(lines[i]);
                }
                else kept.Add(lines[i]);
            }

            string text = string.Join("\n", kept);
            if (text.Length == 0)
            {
                emptyPages.Add(page.Number);
                continue;
            }

            var block = new ExtractedBlock { Type = "page", Text = text, PageNumber = page.Number };
            if (removedHere.Count > 0) block.Set("removedHeaderFooter", string.Join(" || ", removedHere));
            if (WordCountOf(text) < NearEmptyPageWords)
            {
                block.Set("nearEmpty", "true");
                nearEmptyPages.Add(page.Number);
            }
            block.Set("endsMidSentence", EndsMidSentence(text) ? "true" : "false");
            block.Set("startsLowercase", StartsLowercase(text) ? "true" : "false");
            pageBlocks.Add(block);
        }

        // Continuation hints: a page that ends mid-sentence followed by a page starting in lowercase.
        for (int i = 1; i < pageBlocks.Count; i++)
        {
            var prev = pageBlocks[i - 1];
            var cur = pageBlocks[i];
            if (prev.PageNumber + 1 == cur.PageNumber &&
                prev.Metadata!["endsMidSentence"] == "true" &&
                cur.Metadata!["startsLowercase"] == "true")
            {
                prev.Set("continuesOnNextPage", "true");
                cur.Set("continuesFromPreviousPage", "true");
            }
        }

        doc.Blocks.AddRange(pageBlocks);

        if (removedSamples.Count > 0)
            doc.Metadata["pdfRepeatedLinesRemoved"] = string.Join(" || ", removedSamples);

        double coverage = baselineTokens == 0 ? 100.0 : 100.0 * matchedTokens / baselineTokens;
        doc.Metadata["pdfTextCoveragePercent"] = coverage.ToString("0.0", CultureInfo.InvariantCulture);

        if (pages.Count > 0 && emptyPages.Count == pages.Count)
            doc.Warnings.Add("No extractable text in any page. The PDF is probably scanned; OCR is required.");
        else if (emptyPages.Count > 0)
            doc.Warnings.Add($"Pages with no extractable text (blank or image-only): {string.Join(", ", emptyPages)}.");
        if (nearEmptyPages.Count > 0)
            doc.Warnings.Add(
                $"Pages with fewer than {NearEmptyPageWords} words (usually a sentence split across pages): " +
                $"{string.Join(", ", nearEmptyPages)}. Treat pages as source references, not chunk units.");
        if (coverage < 97.0)
            doc.Warnings.Add(
                $"Content-order extraction contains only {coverage:0.0}% of the words found by page.Text. Review the PDF.");
    }

    static HashSet<string> DetectRepeatedEdgeLines(List<PdfPageData> pages)
    {
        var result = new HashSet<string>();
        if (pages.Count < 3) return result;

        var seenOnPages = new Dictionary<string, HashSet<int>>();
        foreach (var page in pages)
        {
            var lines = page.Text.Split('\n').Select(l => l.Trim()).Where(l => l.Length > 0).ToList();
            var edge = lines.Take(EdgeLineCount).Concat(lines.TakeLast(EdgeLineCount)).Distinct();
            foreach (var line in edge)
            {
                string key = EdgeKey(line);
                if (key.Length < 5 || key.Length > 120) continue;
                if (!seenOnPages.TryGetValue(key, out var set))
                    seenOnPages[key] = set = new HashSet<int>();
                set.Add(page.Number);
            }
        }

        int minPages = Math.Max(3, (int)Math.Ceiling(pages.Count * RepeatedLineMinShare));
        foreach (var kv in seenOnPages)
            if (kv.Value.Count >= minPages) result.Add(kv.Key);
        return result;
    }

    static string EdgeKey(string line)
    {
        string t = Regex.Replace(line.Trim().ToLowerInvariant(), @"\s+", " ");
        t = Regex.Replace(t, @"\bp\s?a\s?g\s?e\b", "page");   // "P a g e" -> "page"
        t = Regex.Replace(t, @"\d+", "#");                      // page numbers vary, so mask digits
        return t;
    }

    static bool IsBarePageNumber(string line, int pageNumber) =>
        int.TryParse(line, NumberStyles.None, CultureInfo.InvariantCulture, out int n) && n == pageNumber;

    static bool EndsMidSentence(string text)
    {
        char last = text.TrimEnd()[^1];
        return ".!?;\"'\u201D\u2019)".IndexOf(last) < 0;
    }

    static bool StartsLowercase(string text)
    {
        char first = text.TrimStart()[0];
        return char.IsLetter(first) && char.IsLower(first);
    }

    static (long total, long matched) TokenCoverage(string baseline, string candidate)
    {
        var a = TokenCounts(baseline);
        var b = TokenCounts(candidate);
        long total = 0, matched = 0;
        foreach (var kv in a)
        {
            total += kv.Value;
            matched += Math.Min(kv.Value, b.TryGetValue(kv.Key, out int c) ? c : 0);
        }
        return (total, matched);
    }

    static Dictionary<string, int> TokenCounts(string text)
    {
        var counts = new Dictionary<string, int>();
        foreach (Match m in Regex.Matches(text.ToLowerInvariant(), @"[\p{L}\p{N}]+"))
            counts[m.Value] = counts.TryGetValue(m.Value, out int n) ? n + 1 : 1;
        return counts;
    }

    // ==================================================================
    // WORD (.docx)  headings by outline level/style chain, tables as rows
    // ==================================================================
    sealed class WordContext
    {
        public ExtractedDocument Doc { get; set; } = null!;
        public Dictionary<string, W.Style> Styles { get; } = new();
        public List<string> HeadingStack { get; } = new();
        public int TableCounter { get; set; }
        public bool NestedTableSeen { get; set; }
    }

    static void ExtractWord(string filePath, ExtractedDocument doc)
    {
        doc.Extractor = "Open XML SDK (WordprocessingDocument)";

        using var word = WordprocessingDocument.Open(filePath, false);
        var main = word.MainDocumentPart ?? throw new InvalidDataException("DOCX has no main document part.");
        var body = main.Document?.Body;
        if (body == null)
        {
            doc.Warnings.Add("The DOCX body is empty.");
            return;
        }

        var ctx = new WordContext { Doc = doc };
        var styleRoot = main.StyleDefinitionsPart?.Styles;
        if (styleRoot != null)
        {
            foreach (var style in styleRoot.Elements<W.Style>())
            {
                string? id = style.StyleId?.Value;
                if (!string.IsNullOrEmpty(id)) ctx.Styles[id] = style;
            }
        }

        ProcessWordElements(body.ChildElements, ctx);

        // Headers/footers are not part of the body; keep them as document metadata.
        string headerText = string.Join(" || ", main.HeaderParts
            .Select(h => h.Header?.InnerText?.Trim() ?? "").Where(s => s.Length > 0).Distinct());
        string footerText = string.Join(" || ", main.FooterParts
            .Select(f => f.Footer?.InnerText?.Trim() ?? "").Where(s => s.Length > 0).Distinct());
        if (headerText.Length > 0) doc.Metadata["wordHeaderText"] = headerText;
        if (footerText.Length > 0) doc.Metadata["wordFooterText"] = footerText;
        doc.Metadata["pageNumbers"] = "not available for DOCX";

        if (ctx.NestedTableSeen)
            doc.Warnings.Add("Nested tables were found; only the outer cell text was extracted.");
        if (body.Descendants<W.TextBoxContent>().Any())
            doc.Warnings.Add("Text boxes were found; their text is not extracted.");
    }

    static void ProcessWordElements(IEnumerable<OpenXmlElement> elements, WordContext ctx)
    {
        foreach (var element in elements)
        {
            if (element is W.Paragraph paragraph) ProcessWordParagraph(paragraph, ctx);
            else if (element is W.Table table) ProcessWordTable(table, ctx);
            else if (element is W.SdtBlock sdt && sdt.SdtContentBlock != null)
                ProcessWordElements(sdt.SdtContentBlock.ChildElements, ctx);
        }
    }

    static void ProcessWordParagraph(W.Paragraph paragraph, WordContext ctx)
    {
        string text = WordParagraphText(paragraph);
        if (text.Length == 0) return;

        var (level, isTitle) = ResolveWordHeading(paragraph, ctx.Styles);
        var block = new ExtractedBlock { Text = text };

        if (isTitle)
        {
            block.Type = "title";
            block.HeadingLevel = 1;
            block.Heading = text;
            block.HeadingPath = new List<string> { text };
        }
        else if (level.HasValue && text.Length <= 300)
        {
            int lvl = Math.Min(level.Value, 9);
            while (ctx.HeadingStack.Count >= lvl)
                ctx.HeadingStack.RemoveAt(ctx.HeadingStack.Count - 1);
            ctx.HeadingStack.Add(text);

            block.Type = "heading";
            block.HeadingLevel = lvl;
            block.Heading = text;
            block.HeadingPath = new List<string>(ctx.HeadingStack);
        }
        else
        {
            var numbering = paragraph.ParagraphProperties?.NumberingProperties;
            if (numbering != null)
            {
                block.Type = "listItem";
                block.Set("listLevel", (numbering.NumberingLevelReference?.Val?.Value ?? 0).ToString());
                block.Set("numberingId", (numbering.NumberingId?.Val?.Value ?? 0).ToString());
            }
            else block.Type = "paragraph";
            AttachWordHeading(block, ctx);
        }

        ctx.Doc.Blocks.Add(block);
    }

    static void ProcessWordTable(W.Table table, WordContext ctx)
    {
        int tableIndex = ++ctx.TableCounter;
        var rows = new List<string[]>();

        foreach (var row in table.Elements<W.TableRow>())
        {
            if (row.Descendants<W.Table>().Any()) ctx.NestedTableSeen = true;
            rows.Add(row.Elements<W.TableCell>().Select(WordCellText).ToArray());
        }

        AddTableBlocks(ctx.Doc, rows, tableIndex, block => AttachWordHeading(block, ctx));
    }

    static void AttachWordHeading(ExtractedBlock block, WordContext ctx)
    {
        if (ctx.HeadingStack.Count == 0) return;
        block.Heading = ctx.HeadingStack[^1];
        block.HeadingPath = new List<string>(ctx.HeadingStack);
    }

    // Builds text from runs, honouring tabs and line breaks (InnerText glues them together).
    static string WordParagraphText(W.Paragraph paragraph)
    {
        var sb = new StringBuilder();
        foreach (var node in paragraph.Descendants())
        {
            if (node.Ancestors().Any(a => a.LocalName == "Fallback")) continue; // skip duplicated fallback content
            switch (node)
            {
                case W.Text t: sb.Append(t.Text); break;
                case W.TabChar: sb.Append(' '); break;
                case W.Break: sb.Append('\n'); break;
                case W.CarriageReturn: sb.Append('\n'); break;
                case W.NoBreakHyphen: sb.Append('-'); break;
            }
        }
        return sb.ToString().Trim();
    }

    static string WordCellText(W.TableCell cell)
    {
        var parts = cell.Elements<W.Paragraph>()
            .Select(WordParagraphText)
            .SelectMany(t => t.Split('\n'))
            .Select(t => t.Trim())
            .Where(t => t.Length > 0);
        return string.Join(" / ", parts);
    }

    static (int? Level, bool IsTitle) ResolveWordHeading(W.Paragraph paragraph, Dictionary<string, W.Style> styles)
    {
        int? direct = paragraph.ParagraphProperties?.OutlineLevel?.Val?.Value;
        if (direct.HasValue && direct.Value >= 0 && direct.Value < 9) return (direct.Value + 1, false);

        string? styleId = paragraph.ParagraphProperties?.ParagraphStyleId?.Val?.Value;
        for (int depth = 0; depth < 10 && !string.IsNullOrEmpty(styleId); depth++)
        {
            string name = styleId!;
            W.Style? style = null;
            if (styles.TryGetValue(styleId!, out var found))
            {
                style = found;
                name = found.StyleName?.Val?.Value ?? styleId!;
            }

            if (name.Equals("Title", StringComparison.OrdinalIgnoreCase)) return (null, true);
            var m = Regex.Match(name, @"^heading\s*([1-9])$", RegexOptions.IgnoreCase);
            if (m.Success) return (int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture), false);

            if (style == null) break;
            int? styleOutline = style.StyleParagraphProperties?.OutlineLevel?.Val?.Value;
            if (styleOutline.HasValue && styleOutline.Value >= 0 && styleOutline.Value < 9)
                return (styleOutline.Value + 1, false);

            styleId = style.BasedOn?.Val?.Value;
        }
        return (null, false);
    }

    // ==================================================================
    // SPREADSHEETS (.csv .xls .xlsx) via ExcelDataReader
    // ==================================================================
    static void ExtractSpreadsheet(string filePath, string ext, ExtractedDocument doc)
    {
        doc.Extractor = "ExcelDataReader";
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);

        using var stream = File.OpenRead(filePath);
        var config = new ExcelReaderConfiguration
        {
            FallbackEncoding = Encoding.UTF8,
            AutodetectSeparators = new[] { ',', ';', '\t', '|' }
        };

        using IExcelDataReader reader = ext switch
        {
            ".csv" => ExcelReaderFactory.CreateCsvReader(stream, config),
            ".xls" => ExcelReaderFactory.CreateBinaryReader(stream, config),
            _ => ExcelReaderFactory.CreateOpenXmlReader(stream, config)
        };

        int sheetCount = 0;
        var hiddenSheets = new List<string>();

        do
        {
            string sheetName = ext == ".csv" ? Path.GetFileNameWithoutExtension(filePath) : reader.Name;
            string? visibility = ext == ".csv" ? null : reader.VisibleState;
            if (!string.IsNullOrEmpty(visibility) && !visibility.Equals("visible", StringComparison.OrdinalIgnoreCase))
            {
                hiddenSheets.Add(sheetName);
                continue;   // do-while: jumps to the NextResult() condition
            }

            sheetCount++;
            int rowNumber = 0;
            int blocksBefore = doc.Blocks.Count;
            string? section = null;
            string[]? header = null;

            while (reader.Read())
            {
                rowNumber++;

                var cells = new string[reader.FieldCount];
                for (int i = 0; i < cells.Length; i++) cells[i] = FormatCell(reader.GetValue(i));

                var filled = cells.Select((v, i) => (Col: i, Val: v)).Where(x => x.Val.Length > 0).ToList();
                if (filled.Count == 0) continue;

                // One filled cell = a title, section heading or note; the next table starts fresh.
                if (filled.Count == 1)
                {
                    string text = filled[0].Val;
                    bool looksLikeHeading = text.Length <= 80 && !text.EndsWith('.');
                    var textBlock = new ExtractedBlock
                    {
                        Type = looksLikeHeading ? "heading" : "paragraph",
                        Text = text,
                        SheetName = sheetName,
                        RowNumber = rowNumber
                    };
                    if (looksLikeHeading)
                    {
                        section = text;
                        textBlock.HeadingLevel = 1;
                        textBlock.Heading = text;
                    }
                    else textBlock.Heading = section;
                    textBlock.HeadingPath = SheetPath(sheetName, section);
                    doc.Blocks.Add(textBlock);
                    header = null;
                    continue;
                }

                // First multi-cell, all-text row after a section/start = header row.
                if (header == null && LooksLikeHeader(filled))
                {
                    header = BuildHeader(cells);
                    continue;
                }

                var fields = new Dictionary<string, string>();
                var parts = new List<string>();
                foreach (var (col, val) in filled)
                {
                    string key = header != null && col < header.Length && header[col].Length > 0
                        ? header[col]
                        : GetColumnName(col + 1);
                    if (fields.ContainsKey(key)) key = $"{key}_{col + 1}";
                    fields[key] = val;
                    parts.Add($"{key}: {val}");
                }

                doc.Blocks.Add(new ExtractedBlock
                {
                    Type = "record",
                    Text = string.Join(" | ", parts),
                    SheetName = sheetName,
                    RowNumber = rowNumber,
                    Heading = section,
                    HeadingPath = SheetPath(sheetName, section),
                    Fields = fields
                });
            }

            if (doc.Blocks.Count == blocksBefore)
                doc.Warnings.Add($"Sheet '{sheetName}' has no data.");
        }
        while (reader.NextResult());

        doc.Metadata["sheetCount"] = sheetCount.ToString();
        if (hiddenSheets.Count > 0)
        {
            doc.Metadata["hiddenSheetsSkipped"] = string.Join(", ", hiddenSheets);
            doc.Warnings.Add($"Hidden sheets were skipped: {string.Join(", ", hiddenSheets)}.");
        }
        doc.Metadata["spreadsheetNotes"] =
            "Cached formula results only. Merged cells, hidden rows/columns and cell formatting are not interpreted.";
    }

    static List<string> SheetPath(string sheet, string? section) =>
        string.IsNullOrEmpty(section) ? new List<string> { sheet } : new List<string> { sheet, section };

    static bool LooksLikeHeader(List<(int Col, string Val)> filled)
    {
        if (filled.Count < 2) return false;
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var (_, val) in filled)
        {
            if (val.Length > 80 || IsNumeric(val) || !seen.Add(val)) return false;
        }
        return true;
    }

    static string[] BuildHeader(string[] cells)
    {
        var header = new string[cells.Length];
        var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        for (int i = 0; i < cells.Length; i++)
        {
            string name = cells[i];
            if (name.Length > 0 && !used.Add(name)) name = $"{name}_{i + 1}";
            header[i] = name;
        }
        return header;
    }

    static bool IsNumeric(string value) =>
        decimal.TryParse(value, NumberStyles.Any, CultureInfo.InvariantCulture, out _);

    static string FormatCell(object? value)
    {
        string text = value switch
        {
            null => "",
            DateTime dt => dt.TimeOfDay == TimeSpan.Zero ? dt.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)
                                                         : dt.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture),
            bool b => b ? "true" : "false",
            double d => d == Math.Floor(d) && Math.Abs(d) < 1e15
                ? ((long)d).ToString(CultureInfo.InvariantCulture)
                : d.ToString("R", CultureInfo.InvariantCulture),
            IFormattable f => f.ToString(null, CultureInfo.InvariantCulture),
            _ => value.ToString() ?? ""
        };
        return Regex.Replace(text, @"\s+", " ").Trim();
    }

    static string GetColumnName(int columnNumber)
    {
        var result = new StringBuilder();
        while (columnNumber > 0)
        {
            columnNumber--;
            result.Insert(0, (char)('A' + columnNumber % 26));
            columnNumber /= 26;
        }
        return result.ToString();
    }

    // ==================================================================
    // POWERPOINT (.pptx)  titles, text shapes, tables, notes, no footers
    // ==================================================================
    sealed class SlideItem
    {
        public string Kind { get; set; } = "";          // title | subtitle | text | table
        public string Text { get; set; } = "";
        public List<string[]>? Rows { get; set; }
        public bool TitleFromHeuristic { get; set; }
    }

    sealed class SlideData
    {
        public int Number { get; set; }
        public bool Hidden { get; set; }
        public List<SlideItem> Items { get; } = new();
        public List<string> Notes { get; } = new();
        public List<string> SkippedPlaceholders { get; } = new();
    }

    static void ExtractPowerPoint(string filePath, ExtractedDocument doc)
    {
        doc.Extractor = "Open XML SDK (PresentationDocument)";

        using var ppt = PresentationDocument.Open(filePath, false);
        var presentationPart = ppt.PresentationPart ?? throw new InvalidDataException("PPTX has no presentation part.");
        var slideIds = presentationPart.Presentation?.SlideIdList?.Elements<P.SlideId>().ToList()
                       ?? new List<P.SlideId>();

        var slides = new List<SlideData>();
        int number = 0;
        foreach (var slideId in slideIds)
        {
            number++;
            string? relationshipId = slideId.RelationshipId?.Value;
            if (string.IsNullOrEmpty(relationshipId)) continue;
            var slidePart = (SlidePart)presentationPart.GetPartById(relationshipId);
            slides.Add(CollectSlide(slidePart, number));
        }

        // Text repeated on most slides (footer text boxes) is boilerplate, not content.
        var seenOnSlides = new Dictionary<string, HashSet<int>>();
        foreach (var slide in slides)
            foreach (var item in slide.Items.Where(i => i.Kind == "text" && i.Text.Length <= 150))
            {
                string key = PptxKey(item.Text);
                if (!seenOnSlides.TryGetValue(key, out var set)) seenOnSlides[key] = set = new HashSet<int>();
                set.Add(slide.Number);
            }

        var repeated = new HashSet<string>();
        if (slides.Count >= 3)
        {
            int minSlides = Math.Max(3, (int)Math.Ceiling(slides.Count * 0.6));
            foreach (var kv in seenOnSlides)
                if (kv.Value.Count >= minSlides) repeated.Add(kv.Key);
        }

        var removedSamples = new List<string>();
        int hiddenCount = 0;
        var tableCounter = 0;

        foreach (var slide in slides)
        {
            if (slide.Hidden) hiddenCount++;

            slide.Items.RemoveAll(item =>
            {
                if (item.Kind != "text") return false;
                bool isSlideNumber = Regex.IsMatch(item.Text, @"^\d{1,3}$") &&
                                     int.Parse(item.Text, CultureInfo.InvariantCulture) == slide.Number;
                bool isRepeated = repeated.Contains(PptxKey(item.Text));
                if ((isSlideNumber || isRepeated) && removedSamples.Count < 10 && !removedSamples.Contains(item.Text))
                    removedSamples.Add(item.Text);
                return isSlideNumber || isRepeated;
            });

            // No title placeholder? Promote a short first text line, and say so.
            if (!slide.Items.Any(i => i.Kind == "title"))
            {
                var candidate = slide.Items.FirstOrDefault(i =>
                    i.Kind == "text" && !i.Text.Contains('\n') && i.Text.Length <= 100 &&
                    WordCountOf(i.Text) <= 12 && !i.Text.EndsWith('.'));
                if (candidate != null)
                {
                    candidate.Kind = "title";
                    candidate.TitleFromHeuristic = true;
                }
            }

            string? title = slide.Items.FirstOrDefault(i => i.Kind == "title")?.Text;

            void Decorate(ExtractedBlock block)
            {
                block.SlideNumber = slide.Number;
                if (slide.Hidden) block.Set("hiddenSlide", "true");
                if (title != null)
                {
                    block.Heading = title;
                    block.HeadingPath = new List<string> { title };
                }
            }

            foreach (var item in slide.Items)
            {
                if (item.Kind == "table")
                {
                    AddTableBlocks(doc, item.Rows ?? new List<string[]>(), ++tableCounter, Decorate);
                    continue;
                }

                var block = new ExtractedBlock
                {
                    Text = item.Text,
                    Type = item.Kind switch { "title" => "title", "subtitle" => "subtitle", _ => "slideText" }
                };
                Decorate(block);
                if (item.Kind == "title")
                {
                    block.HeadingLevel = 1;
                    block.Heading = item.Text;
                    if (item.TitleFromHeuristic) block.Set("titleSource", "heuristic (no title placeholder)");
                }
                doc.Blocks.Add(block);
            }

            foreach (string note in slide.Notes)
            {
                var noteBlock = new ExtractedBlock { Type = "speakerNotes", Text = note };
                Decorate(noteBlock);
                doc.Blocks.Add(noteBlock);
            }
        }

        doc.Metadata["slideCount"] = slides.Count.ToString();
        if (removedSamples.Count > 0) doc.Metadata["pptxRepeatedTextRemoved"] = string.Join(" || ", removedSamples);
        var placeholders = slides.SelectMany(s => s.SkippedPlaceholders).Distinct().Take(10).ToList();
        if (placeholders.Count > 0) doc.Metadata["pptxFooterPlaceholders"] = string.Join(" || ", placeholders);
        if (hiddenCount > 0) doc.Warnings.Add($"{hiddenCount} hidden slide(s) were included and flagged hiddenSlide=true.");
        doc.Warnings.Add("Slide shape order is the file's z-order, which may differ from visual reading order. Images and charts are not interpreted.");
    }

    static SlideData CollectSlide(SlidePart slidePart, int number)
    {
        var data = new SlideData { Number = number, Hidden = slidePart.Slide?.Show?.Value == false };

        var tree = slidePart.Slide?.CommonSlideData?.ShapeTree;
        if (tree != null) WalkSlideShapes(tree.ChildElements, data);

        var notes = slidePart.NotesSlidePart?.NotesSlide;
        if (notes != null)
        {
            foreach (var shape in notes.Descendants<P.Shape>())
            {
                if (PlaceholderKind(shape) != "body") continue;
                string text = ShapeText(shape);
                if (text.Length > 0) data.Notes.Add(text);
            }
        }
        return data;
    }

    static void WalkSlideShapes(IEnumerable<OpenXmlElement> elements, SlideData data)
    {
        foreach (var element in elements)
        {
            switch (element)
            {
                case P.Shape shape:
                    {
                        string kind = PlaceholderKind(shape);
                        string text = ShapeText(shape);
                        if (text.Length == 0) break;
                        if (kind is "footer" or "slideNumber" or "date" or "header")
                        {
                            data.SkippedPlaceholders.Add(text);
                            break;
                        }
                        data.Items.Add(new SlideItem
                        {
                            Kind = kind == "title" ? "title" : kind == "subtitle" ? "subtitle" : "text",
                            Text = text
                        });
                        break;
                    }
                case P.GroupShape group:
                    WalkSlideShapes(group.ChildElements, data);
                    break;
                case P.GraphicFrame frame:
                    {
                        foreach (var table in frame.Descendants<A.Table>())
                        {
                            var rows = table.Elements<A.TableRow>()
                                .Select(r => r.Elements<A.TableCell>().Select(PptxCellText).ToArray())
                                .ToList();
                            data.Items.Add(new SlideItem { Kind = "table", Rows = rows });
                        }
                        break;
                    }
            }
        }
    }

    static string PlaceholderKind(P.Shape shape)
    {
        string? type = shape.NonVisualShapeProperties?.ApplicationNonVisualDrawingProperties?
            .GetFirstChild<P.PlaceholderShape>()?.Type?.InnerText;
        return type switch
        {
            "title" or "ctrTitle" => "title",
            "subTitle" => "subtitle",
            "ftr" => "footer",
            "sldNum" => "slideNumber",
            "dt" => "date",
            "hdr" => "header",
            "body" => "body",
            _ => ""
        };
    }

    static string ShapeText(P.Shape shape)
    {
        var lines = new List<string>();
        var paragraphs = shape.TextBody?.Elements<A.Paragraph>() ?? Enumerable.Empty<A.Paragraph>();
        foreach (var paragraph in paragraphs)
        {
            string line = DrawingParagraphText(paragraph);
            if (line.Length > 0) lines.Add(line);
        }
        return string.Join("\n", lines);
    }

    static string DrawingParagraphText(A.Paragraph paragraph)
    {
        var sb = new StringBuilder();
        foreach (var node in paragraph.Descendants())
        {
            if (node is A.Text t) sb.Append(t.Text);
            else if (node is A.Break) sb.Append('\n');
        }
        return sb.ToString().Trim();
    }

    static string PptxCellText(A.TableCell cell) =>
        string.Join(" / ", cell.Descendants<A.Paragraph>().Select(DrawingParagraphText).Where(t => t.Length > 0));

    static string PptxKey(string text) =>
        Regex.Replace(Regex.Replace(text.Trim().ToLowerInvariant(), @"\s+", " "), @"\d+", "#");

    // ==================================================================
    // SHARED TABLE LOGIC (Word + PowerPoint)
    // ==================================================================
    static void AddTableBlocks(ExtractedDocument doc, List<string[]> rows, int tableIndex, Action<ExtractedBlock> decorate)
    {
        string[]? headers = null;

        for (int r = 0; r < rows.Count; r++)
        {
            string[] cells = rows[r];
            var filled = cells.Select((v, i) => (Col: i, Val: v)).Where(x => x.Val.Length > 0).ToList();
            if (filled.Count == 0) continue;

            var block = new ExtractedBlock();
            decorate(block);
            block.Set("tableIndex", tableIndex.ToString());
            block.Set("tableRow", (r + 1).ToString());

            if (r == 0 && rows.Count >= 2 && filled.Count >= 2)
            {
                headers = cells;
                block.Type = "tableHeader";
                block.Text = string.Join(" | ", filled.Select(x => x.Val));
            }
            else if (headers != null && cells.Length == headers.Length && filled.Count >= 2)
            {
                block.Type = "tableRow";
                var fields = new Dictionary<string, string>();
                var parts = new List<string>();
                foreach (var (col, val) in filled)
                {
                    string key = headers[col].Length > 0 ? headers[col] : $"Column{col + 1}";
                    if (fields.ContainsKey(key)) key = $"{key}_{col + 1}";
                    fields[key] = val;
                    parts.Add($"{key}: {val}");
                }
                block.Fields = fields;
                block.Text = string.Join(" | ", parts);
            }
            else
            {
                block.Type = "tableRow";
                block.Text = string.Join(" | ", filled.Select(x => x.Val));
            }

            doc.Blocks.Add(block);
        }
    }

    // ==================================================================
    // TEXT / MARKDOWN  (line numbers are metadata, not text)
    // ==================================================================
    static void ExtractText(string filePath, string ext, ExtractedDocument doc)
    {
        doc.Extractor = "System.IO (UTF-8 with BOM detection)";

        string[] lines = File.ReadAllLines(filePath);
        var (isCode, language) = DetectCode(lines);
        doc.Metadata["contentType"] = isCode ? "sourceCode" : "text";
        if (isCode) doc.Metadata["languageGuess"] = language + " (heuristic)";
        doc.Metadata["lineCount"] = lines.Length.ToString();

        bool markdown = ext == ".md";
        var headingStack = new List<string>();
        var current = new List<string>();
        int startLine = 0;

        void Flush()
        {
            if (current.Count == 0) return;
            for (int offset = 0; offset < current.Count; offset += MaxLinesPerTextBlock)
            {
                var slice = current.Skip(offset).Take(MaxLinesPerTextBlock).ToList();
                var block = new ExtractedBlock
                {
                    Type = isCode ? "codeBlock" : "paragraph",
                    Text = string.Join("\n", slice),
                    StartLine = startLine + offset,
                    EndLine = startLine + offset + slice.Count - 1
                };
                if (isCode) block.Set("languageGuess", language);
                if (headingStack.Count > 0)
                {
                    block.Heading = headingStack[^1];
                    block.HeadingPath = new List<string>(headingStack);
                }
                doc.Blocks.Add(block);
            }
            current.Clear();
        }

        for (int i = 0; i < lines.Length; i++)
        {
            string line = lines[i];
            if (string.IsNullOrWhiteSpace(line))
            {
                Flush();
                continue;
            }

            if (markdown)
            {
                var m = Regex.Match(line, @"^(#{1,6})\s+(.+?)\s*#*\s*$");
                if (m.Success)
                {
                    Flush();
                    int level = m.Groups[1].Length;
                    while (headingStack.Count >= level) headingStack.RemoveAt(headingStack.Count - 1);
                    string headingText = m.Groups[2].Value.Trim();
                    headingStack.Add(headingText);
                    doc.Blocks.Add(new ExtractedBlock
                    {
                        Type = "heading",
                        Text = headingText,
                        HeadingLevel = level,
                        Heading = headingText,
                        HeadingPath = new List<string>(headingStack),
                        StartLine = i + 1,
                        EndLine = i + 1
                    });
                    continue;
                }
            }

            if (current.Count == 0) startLine = i + 1;
            current.Add(line.TrimEnd());
        }
        Flush();
    }

    static (bool IsCode, string Language) DetectCode(string[] lines)
    {
        var sample = lines.Where(l => l.Trim().Length > 0).Take(2000).ToList();
        if (sample.Count < 5) return (false, "");

        int codeLike = sample.Count(l => Regex.IsMatch(l,
            @"[{};]\s*$|^\s*(import|export|using|namespace|class|interface|public|private|def|function|const|let|var|return|#include)\b"));
        if ((double)codeLike / sample.Count < 0.30) return (false, "");

        string joined = string.Join("\n", sample);
        string language = "unknown";
        if (Regex.IsMatch(joined, @"\b(export\s+(interface|type|const)|import\s+type)\b|=>")) language = "typescript/javascript";
        else if (Regex.IsMatch(joined, @"\busing\s+System|\bnamespace\s+\w+")) language = "csharp";
        else if (Regex.IsMatch(joined, @"\bdef\s+\w+\s*\(")) language = "python";
        return (true, language);
    }

    // ==================================================================
    // XML  (records for repeated elements, indexed XPath, no xmlns noise)
    // ==================================================================
    static void ExtractXml(string filePath, ExtractedDocument doc)
    {
        doc.Extractor = "System.Xml.Linq (DTD ignored, no external resolver)";

        var settings = new XmlReaderSettings
        {
            DtdProcessing = DtdProcessing.Ignore,
            XmlResolver = null,
            IgnoreComments = true,
            IgnoreProcessingInstructions = true
        };

        XDocument xml;
        using (var reader = XmlReader.Create(filePath, settings))
            xml = XDocument.Load(reader);

        var root = xml.Root ?? throw new InvalidDataException("The XML file has no root element.");
        doc.Metadata["rootElement"] = root.Name.LocalName;

        var namespaces = root.DescendantsAndSelf().Select(e => e.Name.NamespaceName)
            .Where(n => n.Length > 0).Distinct().ToList();
        if (namespaces.Count > 0) doc.Metadata["xmlNamespaces"] = string.Join(" || ", namespaces);

        var records = FindXmlRecords(root);
        var recordSet = new HashSet<XElement>(records);

        // Everything outside the repeated records (root attributes, headers, singletons).
        var contextLines = new List<string>();
        var contextFields = new Dictionary<string, string>();
        FlattenXml(root, root.Name.LocalName, recordSet, contextLines, contextFields);
        if (contextLines.Count > 0)
        {
            doc.Blocks.Add(new ExtractedBlock
            {
                Type = records.Count > 0 ? "xmlContext" : "xmlDocument",
                Text = string.Join("\n", contextLines),
                XmlPath = AbsoluteXmlPath(root),
                Fields = contextFields
            });
        }

        foreach (var record in records)
        {
            var lines = new List<string>();
            var fields = new Dictionary<string, string>();
            FlattenXml(record, "", new HashSet<XElement>(), lines, fields);
            if (lines.Count == 0) continue;

            var block = new ExtractedBlock
            {
                Type = "record",
                Text = string.Join("\n", lines),
                XmlPath = AbsoluteXmlPath(record),
                Fields = fields
            };
            block.Set("xmlElement", record.Name.LocalName);
            doc.Blocks.Add(block);
        }

        doc.Metadata["xmlRecordCount"] = records.Count.ToString();
    }

    static List<XElement> FindXmlRecords(XElement root)
    {
        var result = new List<XElement>();

        void Walk(XElement element)
        {
            foreach (var group in element.Elements().GroupBy(c => c.Name))
            {
                var list = group.ToList();
                if (list.Count >= 2 && list.Any(c => c.HasElements)) result.AddRange(list);
                else foreach (var child in list) Walk(child);
            }
        }

        Walk(root);
        return result;
    }

    static void FlattenXml(XElement element, string path, HashSet<XElement> skip,
        List<string> lines, Dictionary<string, string> fields)
    {
        foreach (var attribute in element.Attributes().Where(a => !a.IsNamespaceDeclaration))
            AddXmlLine(lines, fields, JoinXmlPath(path, "@" + attribute.Name.LocalName), attribute.Value);

        string text = string.Concat(element.Nodes().OfType<XText>().Select(t => t.Value));
        text = Regex.Replace(text, @"\s+", " ").Trim();
        if (text.Length > 0) AddXmlLine(lines, fields, path.Length == 0 ? "(text)" : path, text);

        var totals = element.Elements().GroupBy(e => e.Name).ToDictionary(g => g.Key, g => g.Count());
        var seen = new Dictionary<XName, int>();
        foreach (var child in element.Elements())
        {
            seen[child.Name] = seen.TryGetValue(child.Name, out int n) ? n + 1 : 1;
            if (skip.Contains(child)) continue;

            string segment = totals[child.Name] > 1
                ? $"{child.Name.LocalName}[{seen[child.Name]}]"
                : child.Name.LocalName;
            FlattenXml(child, JoinXmlPath(path, segment), skip, lines, fields);
        }
    }

    static void AddXmlLine(List<string> lines, Dictionary<string, string> fields, string key, string value)
    {
        string unique = key;
        for (int i = 2; fields.ContainsKey(unique); i++) unique = $"{key}#{i}";
        fields[unique] = value;
        lines.Add($"{unique}: {value}");
    }

    static string JoinXmlPath(string path, string segment) => path.Length == 0 ? segment : path + "/" + segment;

    static string AbsoluteXmlPath(XElement element)
    {
        var segments = new List<string>();
        for (XElement? current = element; current != null; current = current.Parent)
        {
            XElement? parent = current.Parent;
            int position = parent == null
                ? 1
                : parent.Elements(current.Name).TakeWhile(x => x != current).Count() + 1;
            segments.Add($"{current.Name.LocalName}[{position}]");
        }
        segments.Reverse();
        return "/" + string.Join("/", segments);
    }

    // ==================================================================
    // SAFETY, IDENTITY AND FINALIZING
    // ==================================================================
    static void ValidateFile(string filePath, string ext)
    {
        var info = new FileInfo(filePath);
        if (info.Length == 0) throw new InvalidDataException("The file is empty.");
        if (info.Length > MaxFileSizeBytes)
            throw new InvalidDataException($"The file is larger than {MaxFileSizeBytes / (1024 * 1024)} MB.");

        var head = new byte[8];
        using (var stream = File.OpenRead(filePath)) _ = stream.Read(head, 0, head.Length);

        bool isPdf = head[0] == 0x25 && head[1] == 0x50 && head[2] == 0x44 && head[3] == 0x46;       // %PDF
        bool isZip = head[0] == 0x50 && head[1] == 0x4B;                                              // PK (OOXML)
        bool isOle = head[0] == 0xD0 && head[1] == 0xCF && head[2] == 0x11 && head[3] == 0xE0;        // legacy/encrypted Office

        switch (ext)
        {
            case ".pdf" when !isPdf:
                throw new InvalidDataException("The file does not start with %PDF; it is not a valid PDF.");
            case ".docx" or ".pptx" or ".xlsx":
                if (isOle)
                    throw new InvalidDataException(
                        "This Office file is password-protected or in a legacy binary format. " +
                        "Remove the password or re-save it as an unprotected OOXML file.");
                if (!isZip)
                    throw new InvalidDataException($"The file is not a valid {ext} package.");
                break;
            case ".xls" when !isOle:
                throw new InvalidDataException(isZip
                    ? "This file is a modern workbook with a .xls extension. Rename it to .xlsx."
                    : "The file is not a valid .xls workbook.");
        }
    }

    static string HashFile(string filePath)
    {
        using var stream = File.OpenRead(filePath);
        return Convert.ToHexString(SHA256.HashData(stream)).ToLowerInvariant();
    }

    static void FinalizeDocument(ExtractedDocument doc)
    {
        string prefix = doc.DocumentId[..8];

        doc.Blocks.RemoveAll(b => string.IsNullOrWhiteSpace(b.Text));
        for (int i = 0; i < doc.Blocks.Count; i++)
        {
            var block = doc.Blocks[i];
            block.Order = i + 1;
            block.BlockId = $"{prefix}-B{i + 1:D4}";
            block.Text = CleanExtractedText(block.Text);
            block.WordCount = WordCountOf(block.Text);
        }

        if (doc.Blocks.Count == 0)
            doc.Warnings.Add("No text could be extracted from this file.");

        if (doc.Blocks.Any(b => b.Text.Contains('\uFFFD')))
            doc.Warnings.Add("Replacement characters (U+FFFD) were found: the file may use a non-UTF-8 encoding.");

        int duplicates = doc.Blocks.Where(b => b.Text.Length >= 40)
            .GroupBy(b => b.Text).Count(g => g.Count() > 1);
        if (duplicates > 0)
            doc.Warnings.Add($"{duplicates} block text(s) occur more than once (possible repeated boilerplate).");
    }

    // Minimal normalisation only: line endings and invisible control characters.
    static string CleanExtractedText(string text)
    {
        var sb = new StringBuilder(text.Length);
        foreach (char c in NormalizeNewlines(text))
        {
            if (c == '\n' || c == '\t') sb.Append(c);
            else if (char.IsControl(c) || c == '\uFEFF' || c == '\u200B') continue;
            else sb.Append(c);
        }
        return sb.ToString().Trim();
    }

    static string NormalizeNewlines(string text) =>
        text.Replace("\r\n", "\n").Replace('\r', '\n');

    static int WordCountOf(string text) => Regex.Matches(text, @"\S+").Count;

    // ==================================================================
    // LAYERS 2 AND 3: shared patterns and text helpers, then Cleaning() and Structuring()
    // ==================================================================
    static readonly Regex RxLeaderDots = new(@"\.{4,}", RegexOptions.Compiled);
    static readonly Regex RxHyphenEnd = new(@"[A-Za-z]-$", RegexOptions.Compiled);
    static readonly Regex RxWordBeforeHyphen = new(@"\p{L}+-$", RegexOptions.Compiled);
    static readonly Regex RxLeadingWord = new(@"^\p{L}+", RegexOptions.Compiled);
    static readonly Regex RxVocabToken = new(@"[^\W\d_]+(?:-[^\W\d_]+)*", RegexOptions.Compiled);

    // Structural line patterns (generic: numbered clauses, sections, coded headings)
    static readonly Regex RxSectionPrefix = new(
        @"^(?:SECTION|ARTICLE|PART|CHAPTER|SCHEDULE|ANNEXURE|ANNEX|APPENDIX|Annexure|Annex|Appendix|Chapter|Article)\s*[-–—]?\s*(?:\d{1,3}[A-Z]?|[IVXLC]{1,6}|[A-Z])(?![A-Za-z0-9])\.?(?<rest>.*)$",
        RegexOptions.Compiled);
    static readonly Regex RxCoded = new(
        @"^(?:[A-Z]{2,6}\.?\s?\d{1,3}[A-Z]?\.?|\d{1,2}\s?[A-Z]:)\s+[A-Z][A-Z0-9 \-–—/&(),'’.:]{3,}$",
        RegexOptions.Compiled);
    static readonly Regex RxDecimal = new(
        @"^(?<num>\d{1,2}(?:\.\d{1,2}){1,3})\.?\s+(?<title>[A-Z].{2,78})$", RegexOptions.Compiled);
    static readonly Regex RxNumDot = new(@"^(?<n>(?!0)\d{1,3})\.\s+\S", RegexOptions.Compiled);
    static readonly Regex RxNumDotOnly = new(@"^(?<n>(?!0)\d{1,3})\.$", RegexOptions.Compiled);
    static readonly Regex RxNumParen = new(@"^\((?<n>(?!0)\d{1,3})\)(?:\s+\S|$)", RegexOptions.Compiled);
    static readonly Regex RxNumRParen = new(@"^(?<n>(?!0)\d{1,3})\)\s+\S", RegexOptions.Compiled);
    // A trailing mixed-case note on an otherwise ALL-CAPS title: "... INSURANCE POLICY (Business Premises)"
    static readonly Regex RxTrailingNote = new(@"\s*\([^)]{1,40}\)\s*$", RegexOptions.Compiled);
    static readonly Regex RxSub = new(
        @"^(?:\(?[A-Za-z]\)|\(?(?:i{1,3}|iv|vi{0,3}|ix|x)\)|(?:i{1,3}|iv|vi{0,3}|ix|x)\.|[A-Z]\.(?=\s+[A-Z]))\s+\S",
        RegexOptions.Compiled);
    static readonly Regex RxBullet = new(
        @"^(?:[•●▪◦\u2022\uF0B7]|o(?=\s+[A-Z])|[-*](?=\s+\S))\s+\S", RegexOptions.Compiled);
    static readonly Regex RxTableish = new(
        @"(?:^|\s|\.{3,})(?:\d{1,3}(?:,\d{3})*(?:\.\d+)?%|Nil)\s*$", RegexOptions.Compiled);
    static readonly Regex RxIdentToken = new(@"^(?=\w*\d)(?=\w*[A-Za-z])\w{6,}$", RegexOptions.Compiled);
    static readonly Regex RxCapsChars = new(@"^[A-Z0-9 \-–—/&():'’]+$", RegexOptions.Compiled);
    static readonly Regex RxTitleChars = new(@"^[A-Za-z0-9 &\-:'’/]+$", RegexOptions.Compiled);
    static readonly Regex RxNoteLead = new(@"^N\.?B\.?\b", RegexOptions.Compiled);
    static readonly Regex RxFuncEnd = new(
        @"(?:^|\s)(?:of|and|the|for|to|in|on|a|an|or|by|with|at|as|than|that|which|is|are|be|any)$",
        RegexOptions.Compiled | RegexOptions.IgnoreCase);
    static readonly Regex RxIdentifierInText = new(
        @"\b(?=[A-Za-z0-9\-]*\d)(?=[A-Za-z0-9\-]*[A-Za-z])[A-Za-z0-9\-]{8,}\b", RegexOptions.Compiled);

    static readonly HashSet<string> TitleStopWords = new(StringComparer.OrdinalIgnoreCase)
        { "of", "and", "the", "for", "to", "in", "on", "a", "an", "or", "by", "with", "at" };

    static string NormalizeChars(string text, ref int fixes)
    {
        var sb = new StringBuilder(text.Length);
        foreach (char c in text)
        {
            switch (c)
            {
                case '\u00A0': case '\u2007': case '\u202F': sb.Append(' '); fixes++; break;
                case '\u00AD': case '\u200B': case '\uFEFF': fixes++; break;
                case '\u2028': case '\u2029': sb.Append('\n'); fixes++; break;
                case '\uFB00': sb.Append("ff"); fixes++; break;
                case '\uFB01': sb.Append("fi"); fixes++; break;
                case '\uFB02': sb.Append("fl"); fixes++; break;
                case '\uFB03': sb.Append("ffi"); fixes++; break;
                case '\uFB04': sb.Append("ffl"); fixes++; break;
                default: sb.Append(c); break;
            }
        }
        return sb.ToString();
    }

    static string NormalizeChars(string text)
    {
        int ignored = 0;
        return NormalizeChars(text, ref ignored);
    }

    static string CollapseSpaces(string line) => Regex.Replace(line, @"[ \t]+", " ").Trim();

    static string? Tidy(string? value) => value == null ? null : CollapseSpaces(NormalizeChars(value));

    // Letters and digits only, in order. Cleaning/structuring may move whitespace and hyphens,
    // but this stream must stay identical, otherwise a block is reverted.
    static string AlnumStream(string text)
    {
        var sb = new StringBuilder(text.Length);
        foreach (char c in NormalizeChars(text))
            if (char.IsLetterOrDigit(c)) sb.Append(c);
        return sb.ToString();
    }

    static HashSet<string> BuildVocabulary(IEnumerable<string> texts)
    {
        var vocab = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (string text in texts)
            foreach (Match m in RxVocabToken.Matches(text))
                if (!m.Value.Contains('-')) vocab.Add(m.Value);
        return vocab;
    }

    static int Percentile90(List<int> values, int fallback = 80)
    {
        if (values.Count == 0) return fallback;
        values.Sort();
        return values[(int)(0.9 * (values.Count - 1))];
    }

    static ExtractedBlock CloneBlock(ExtractedBlock b) => new()
    {
        Order = b.Order,
        BlockId = b.BlockId,
        Type = b.Type,
        Text = b.Text,
        RawText = b.RawText,
        WordCount = b.WordCount,
        PageNumber = b.PageNumber,
        PageEnd = b.PageEnd,
        SlideNumber = b.SlideNumber,
        SheetName = b.SheetName,
        RowNumber = b.RowNumber,
        StartLine = b.StartLine,
        EndLine = b.EndLine,
        XmlPath = b.XmlPath,
        HeadingLevel = b.HeadingLevel,
        Heading = b.Heading,
        HeadingPath = b.HeadingPath == null ? null : new List<string>(b.HeadingPath),
        Fields = b.Fields == null ? null : new Dictionary<string, string>(b.Fields),
        Metadata = b.Metadata == null ? null : new Dictionary<string, string>(b.Metadata)
    };

    static ExtractedDocument CloneShell(ExtractedDocument s) => new()
    {
        DocumentId = s.DocumentId,
        FileName = s.FileName,
        FileType = s.FileType,
        FileSizeBytes = s.FileSizeBytes,
        Extractor = s.Extractor,
        ExtractedAtUtc = s.ExtractedAtUtc,
        Metadata = new Dictionary<string, string>(s.Metadata),
        Warnings = new List<string>(s.Warnings)
    };

    static int GetIntMetadata(ExtractedBlock b, string key, int fallback)
    {
        if (b.Metadata != null && b.Metadata.TryGetValue(key, out string? text) &&
            int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out int value))
            return value;
        return fallback;
    }

    // ------------------------------------------------------------------
    // Line classification (used by both cleaning and structuring)
    // ------------------------------------------------------------------
    static bool IsSectionHeading(string line, out bool hasTitle)
    {
        hasTitle = false;
        Match m = RxSectionPrefix.Match(line);
        if (!m.Success) return false;

        string rest = m.Groups["rest"].Value.Trim();
        if (rest.Length == 0) return true;

        if (rest[0] == '-' || rest[0] == '–' || rest[0] == '—' || rest[0] == ':')
        {
            string title = rest.TrimStart('-', '–', '—', ':', ' ');
            if (title.Length > 0 && !char.IsLower(title[0]))
            {
                hasTitle = true;
                return true;
            }
            return false;
        }

        // "Section 5 Termination" style. Prose such as "Section I of the Policy" is rejected
        // because the remainder starts in lower case.
        if (char.IsUpper(rest[0]) && rest.Length <= 80 && ".,;".IndexOf(rest[^1]) < 0 &&
            rest.Split(' ', StringSplitOptions.RemoveEmptyEntries).Length <= 10)
        {
            hasTitle = true;
            return true;
        }
        return false;
    }

    static int DecimalHeadingLevel(string line)
    {
        Match m = RxDecimal.Match(line.Trim());
        if (!m.Success) return 0;

        string title = m.Groups["title"].Value;
        if (".,;".IndexOf(title[^1]) >= 0) return 0;
        if (title.Split(' ', StringSplitOptions.RemoveEmptyEntries).Length > 12) return 0;
        if (RxTableish.IsMatch(title)) return 0;

        int dots = m.Groups["num"].Value.Count(c => c == '.');
        return Math.Min(1 + dots, 4);
    }

    static bool IsAllCapsHeading(string line)
    {
        string s = line.Trim();
        string core = RxTrailingNote.Replace(s, "");
        if (core.Length >= 3 && core.Count(char.IsLetter) >= 3 && !core.Any(char.IsLower)) s = core;
        if (s.Length < 3 || s.Length > 90) return false;
        if (s.Any(char.IsLower)) return false;
        if (s.Count(char.IsLetter) < 3) return false;
        if (",;.-–—".IndexOf(s[^1]) >= 0) return false;   // wrapped sentence, not a title
        if (s.Contains(',')) return false;
        if (!RxCapsChars.IsMatch(s)) return false;
        if (RxNoteLead.IsMatch(s)) return false;

        string[] tokens = s.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        if (tokens.Length > 10) return false;
        if (tokens.Any(t => RxIdentToken.IsMatch(t.Trim(':')))) return false;   // UIN / policy numbers
        return true;
    }

    static bool IsTitleCaseHeading(string line, bool previousAllowsHeading, string? nextLine, int p90)
    {
        string s = line.Trim();
        if (!previousAllowsHeading || nextLine == null) return false;
        if (s.Length < 3 || s.Length > 50) return false;
        if (".,;!?-\u2013\u2014".IndexOf(s[^1]) >= 0) return false;   // wrapped text, not a title
        if (!char.IsUpper(s[0])) return false;
        if (!RxTitleChars.IsMatch(s)) return false;

        string[] words = s.TrimEnd(':').Split(' ', StringSplitOptions.RemoveEmptyEntries);
        if (words.Length == 0 || words.Length > 6) return false;
        if (TitleStopWords.Contains(words[^1])) return false;            // "Some Districts of" is a cut-off line
        if (words.Any(w => RxIdentToken.IsMatch(w))) return false;

        var content = words.Where(w => !TitleStopWords.Contains(w)).ToList();
        if (content.Count == 0) return false;
        int capitalised = content.Count(w => char.IsUpper(w[0]) || char.IsDigit(w[0]));
        if ((double)capitalised / content.Count < 0.5) return false;

        string n = nextLine.Trim();
        if (n.Length == 0 || !(char.IsUpper(n[0]) || char.IsDigit(n[0]) || n[0] == '(')) return false;

        // A real heading is followed by body text or by structure. A short fragment after a short
        // fragment is a table cell broken over lines ("Uttar" / "Pradesh").
        return s.EndsWith(':') || n.Length >= 0.4 * p90 || IsStructural(n);
    }

    static bool IsStructural(string line)
    {
        string s = line.Trim();
        return IsSectionHeading(s, out _) || RxCoded.IsMatch(s) || DecimalHeadingLevel(s) > 0 ||
               RxNumDot.IsMatch(s) || RxNumDotOnly.IsMatch(s) || RxNumParen.IsMatch(s) || RxNumRParen.IsMatch(s) ||
               RxSub.IsMatch(s) || RxBullet.IsMatch(s) || IsAllCapsHeading(s);
    }

    static bool LooksShortTitle(string line)
    {
        string s = line.Trim();
        string[] words = s.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        return words.Length > 0 && words.Length <= 5 && char.IsUpper(s[0]) &&
               ".,;!?".IndexOf(s[^1]) < 0 && s.IndexOfAny(new[] { '(', ')', '%' }) < 0;
    }

    // A heading normally follows a finished sentence. A line that stops in the middle of a sentence
    // (comma, hyphen, "of", "and", a table value) cannot be followed by a heading.
    static bool PreviousLineAllowsHeading(string? previous, int p90)
    {
        if (previous == null) return true;
        string a = previous.TrimEnd();
        if (a.Length == 0) return true;

        char last = a[^1];
        if (".:;!?".IndexOf(last) >= 0) return true;
        if (",-–—".IndexOf(last) >= 0) return false;
        if (RxTableish.IsMatch(a)) return false;
        if (RxFuncEnd.IsMatch(a)) return false;
        return a.Length < 0.6 * p90;
    }

    // Should the next physical line be glued to the current one? Conservative: when unsure, keep the break.
    static bool ShouldJoin(string previous, int previousLastLength, string next, int p90)
    {
        string a = previous.TrimEnd();
        string b = next.TrimStart();
        if (a.Length == 0 || b.Length == 0) return false;
        if (IsStructural(b)) return false;

        // "non-" + "disclosure", "HOLD-" + "UP"
        if (RxHyphenEnd.IsMatch(a) && char.IsLetter(b[0])) return true;

        // A sentence cannot start in lower case, so this is a continuation.
        if (char.IsLower(b[0])) return ":;".IndexOf(a[^1]) < 0;

        // Upper-case start: join only when the previous physical line reached the right margin
        // without finishing a sentence.
        if (".:;!?".IndexOf(a[^1]) >= 0) return false;
        if (RxTableish.IsMatch(a)) return false;
        if (previousLastLength < 0.85 * p90) return false;
        if (LooksShortTitle(b)) return false;
        return true;
    }

    // Line-break hyphen: keep it unless removing it produces a word that the document itself uses.
    static string JoinLines(string previous, string next, HashSet<string> vocab)
    {
        string a = previous.TrimEnd();
        string b = next.TrimStart();

        if (RxHyphenEnd.IsMatch(a) && b.Length > 0 && char.IsLetter(b[0]))
        {
            if (char.IsLower(b[0]))
            {
                Match left = RxWordBeforeHyphen.Match(a);
                Match right = RxLeadingWord.Match(b);
                if (left.Success && right.Success)
                {
                    string merged = left.Value[..^1] + right.Value;
                    return vocab.Contains(merged) ? a[..^1] + b : a + b;
                }
            }
            return a + b;
        }
        return a + " " + b;
    }

    sealed record WrapLine(string Text, int LastLength);

    static List<WrapLine> Unwrap(List<string> lines, HashSet<string> vocab, int p90, ref int joins)
    {
        var result = new List<WrapLine>();
        string current = lines[0];
        int currentLast = lines[0].Length;

        for (int i = 1; i < lines.Count; i++)
        {
            if (ShouldJoin(current, currentLast, lines[i], p90))
            {
                current = JoinLines(current, lines[i], vocab);
                currentLast = lines[i].Length;
                joins++;
            }
            else
            {
                result.Add(new WrapLine(current, currentLast));
                current = lines[i];
                currentLast = lines[i].Length;
            }
        }
        result.Add(new WrapLine(current, currentLast));
        return result;
    }

    static bool IsUnwrappable(ExtractedDocument d, ExtractedBlock b) =>
        b.Type == "page" ||
        ((d.FileType == ".txt" || d.FileType == ".md") && b.Type == "paragraph");

    // ==================================================================
    // LAYER 2: CLEANING
    // Rules: never change a letter or a digit. Only characters, spacing, line wraps and hyphen
    //        breaks move. Every block is verified, and reverted if its letters/digits changed.
    // ==================================================================
    static ExtractedDocument Cleaning(ExtractedDocument source)
    {
        var doc = CloneShell(source);
        int charFixes = 0, changed = 0, reverted = 0, joins = 0;

        var vocab = BuildVocabulary(source.Blocks.Select(b => b.Text));

        var lengths = new List<int>();
        foreach (var candidate in source.Blocks.Where(b => IsUnwrappable(source, b)))
            foreach (string physicalLine in NormalizeChars(candidate.Text).Split('\n'))
            {
                string collapsed = CollapseSpaces(physicalLine);
                if (collapsed.Length >= 25) lengths.Add(collapsed.Length);
            }
        int p90 = Percentile90(lengths);

        foreach (var original in source.Blocks)
        {
            ExtractedBlock block = CloneBlock(original);
            string raw = original.Text;
            string text;

            if (original.Type == "codeBlock")
            {
                text = raw;   // indentation is meaning in code
            }
            else
            {
                string normalized = RxLeaderDots.Replace(NormalizeChars(raw, ref charFixes), "...");
                var lines = normalized.Split('\n').Select(CollapseSpaces).Where(l => l.Length > 0).ToList();

                if (IsUnwrappable(source, original) && lines.Count > 0)
                {
                    var wrapped = Unwrap(lines, vocab, p90, ref joins);
                    lines = wrapped.Select(w => w.Text).ToList();
                    block.Set("tailLength", wrapped[^1].LastLength.ToString(CultureInfo.InvariantCulture));
                }
                text = string.Join("\n", lines);

                if (AlnumStream(raw) != AlnumStream(text))
                {
                    text = raw;
                    reverted++;
                }
            }

            if (!string.Equals(text, raw, StringComparison.Ordinal))
            {
                block.RawText = raw;
                changed++;
            }
            block.Text = text;
            block.WordCount = WordCountOf(text);

            block.Heading = Tidy(original.Heading);
            if (original.HeadingPath != null)
                block.HeadingPath = original.HeadingPath.Select(h => Tidy(h) ?? "").ToList();
            if (original.Fields != null)
                block.Fields = original.Fields.ToDictionary(kv => kv.Key, kv => Tidy(kv.Value) ?? "");

            doc.Blocks.Add(block);
        }

        doc.Metadata["lineLengthP90"] = p90.ToString(CultureInfo.InvariantCulture);
        doc.Metadata["cleaningCharFixes"] = charFixes.ToString(CultureInfo.InvariantCulture);
        doc.Metadata["cleaningBlocksChanged"] = changed.ToString(CultureInfo.InvariantCulture);
        doc.Metadata["cleaningLineJoins"] = joins.ToString(CultureInfo.InvariantCulture);
        doc.Metadata["cleaningBlocksReverted"] = reverted.ToString(CultureInfo.InvariantCulture);

        if (reverted > 0)
            doc.Warnings.Add($"{reverted} block(s) were left exactly as extracted because cleaning would have changed their letters or digits.");

        ReportRepeatedIdentifiers(doc);
        return doc;
    }

    // Report only: identifier-like tokens that repeat across many blocks are usually header/footer text
    // glued into the content. They are not removed automatically because they could be real data.
    static void ReportRepeatedIdentifiers(ExtractedDocument doc)
    {
        var prose = doc.Blocks
            .Where(b => b.Type == "page" || b.Type == "paragraph" || b.Type == "listItem" || b.Type == "slideText")
            .ToList();
        if (prose.Count < 3) return;

        var counts = new Dictionary<string, int>();
        foreach (var block in prose)
            foreach (string token in RxIdentifierInText.Matches(block.Text).Select(m => m.Value).Distinct())
                counts[token] = counts.TryGetValue(token, out int n) ? n + 1 : 1;

        var top = counts.Where(kv => kv.Value >= 3).OrderByDescending(kv => kv.Value).Take(5).ToList();
        if (top.Count == 0) return;

        string list = string.Join(" || ", top.Select(kv => $"{kv.Key} ({kv.Value} blocks)"));
        doc.Metadata["repeatedIdentifierTokens"] = list;
        doc.Warnings.Add(
            "Identifier-like tokens repeat across blocks, which usually means header/footer text sits inside the content. " +
            "They were not removed automatically: " + list);
    }

    // ==================================================================
    // LAYER 3: STRUCTURING
    // PDF: pages become headings, numbered clauses and paragraphs, joined across page breaks, each
    //      keeping its page range. Other formats already carry structure from the extractor.
    // ==================================================================
    sealed class DocLine
    {
        public string Text = "";
        public int PageStart;
        public int PageEnd;
        public int LastLength;
        public List<string> SourceIds = new();
    }

    sealed class Draft
    {
        public string Kind = "";                     // heading | clause | paragraph
        public int Level;
        public int PageStart;
        public int PageEnd;
        public string? Marker;
        public int Number;
        public string? Style;
        public int SubItems;
        public List<string> Lines = new();
        public List<string> Path = new();
        public List<string> SourceIds = new();

        public void Add(DocLine line)
        {
            Lines.Add(line.Text);
            if (line.PageEnd > PageEnd) PageEnd = line.PageEnd;
            foreach (string id in line.SourceIds) AddSource(id);
        }

        public void AddSource(string id)
        {
            if (!SourceIds.Contains(id)) SourceIds.Add(id);
        }
    }

    static ExtractedDocument Structuring(ExtractedDocument source)
    {
        var doc = CloneShell(source);

        var pageBlocks = source.Blocks.Where(b => b.Type == "page").ToList();
        if (source.FileType != ".pdf" || pageBlocks.Count == 0)
        {
            doc.Blocks.AddRange(source.Blocks.Select(CloneBlock));
            doc.Metadata["structuring"] = source.FileType == ".pdf"
                ? "skipped: the PDF has no text pages"
                : "pass-through: this format already carries structure from the extractor";
            return doc;
        }

        int p90 = int.TryParse(source.Metadata.GetValueOrDefault("lineLengthP90"),
            NumberStyles.None, CultureInfo.InvariantCulture, out int parsedP90) ? parsedP90 : 80;
        var vocab = BuildVocabulary(pageBlocks.Select(b => b.Text));

        // 1. Lines with their page and source block
        var physical = new List<DocLine>();
        foreach (var pageBlock in pageBlocks)
        {
            int page = pageBlock.PageNumber ?? 0;
            var texts = pageBlock.Text.Split('\n').Select(t => t.Trim()).Where(t => t.Length > 0).ToList();
            int tail = GetIntMetadata(pageBlock, "tailLength", -1);

            for (int i = 0; i < texts.Count; i++)
            {
                var line = new DocLine
                {
                    Text = texts[i],
                    PageStart = page,
                    PageEnd = page,
                    LastLength = (i == texts.Count - 1 && tail >= 0) ? tail : texts[i].Length
                };
                line.SourceIds.Add(pageBlock.BlockId);
                physical.Add(line);
            }
        }

        // 2. Stitch sentences that run over a page break
        var docLines = new List<DocLine>();
        int stitched = 0;
        foreach (var line in physical)
        {
            if (docLines.Count > 0)
            {
                DocLine previous = docLines[^1];
                // Never glue a sentence onto the last value of a table that ends the previous page
                // ("... 50%" + "depreciation for the purpose of ..." would read as "50% depreciation").
                if (previous.PageEnd != line.PageStart &&
                    !RxTableish.IsMatch(previous.Text.TrimEnd()) &&
                    ShouldJoin(previous.Text, previous.LastLength, line.Text, p90))
                {
                    previous.Text = JoinLines(previous.Text, line.Text, vocab);
                    previous.PageEnd = line.PageEnd;
                    previous.LastLength = line.LastLength;
                    foreach (string id in line.SourceIds)
                        if (!previous.SourceIds.Contains(id)) previous.SourceIds.Add(id);
                    stitched++;
                    continue;
                }
            }
            docLines.Add(line);
        }

        // 3. Headings, numbered clauses, paragraphs
        var stack = new List<(int Level, string Text)>();
        var counters = new int[3];                     // 0: "1."   1: "(1)"   2: "1)"   (outer clause numbering)
        var nestedLast = new int[3];                   // last number of a nested list restarted inside a clause
        var drafts = new List<Draft>();
        Draft? current = null;
        bool previousWasHeading = false;
        bool previousWasTitleHeading = false;          // a title-case heading must not allow a second one right after it

        void Flush()
        {
            if (current != null)
            {
                drafts.Add(current);
                current = null;
            }
        }

        List<string> PathNow() => stack.Select(x => x.Text).ToList();

        void Push(int level, string text)
        {
            stack.RemoveAll(x => x.Level >= level);
            stack.Add((level, text));
            Array.Clear(counters);                     // numbering restarts under every new heading
            Array.Clear(nestedLast);
        }

        void AddHeading(int level, string text, int fromIndex, int toIndex)
        {
            Flush();
            Push(level, text);
            var heading = new Draft
            {
                Kind = "heading",
                Level = level,
                PageStart = docLines[fromIndex].PageStart,
                PageEnd = docLines[toIndex].PageEnd,
                Path = PathNow()
            };
            heading.Lines.Add(text);
            for (int k = fromIndex; k <= toIndex; k++)
                foreach (string id in docLines[k].SourceIds) heading.AddSource(id);
            drafts.Add(heading);
        }

        Draft NewDraft(string kind, DocLine line)
        {
            var draft = new Draft { Kind = kind, PageStart = line.PageStart, PageEnd = line.PageEnd, Path = PathNow() };
            draft.Add(line);
            return draft;
        }

        int index = 0;
        while (index < docLines.Count)
        {
            DocLine line = docLines[index];
            string s = line.Text.Trim();
            string? nextText = index + 1 < docLines.Count ? docLines[index + 1].Text : null;
            bool previousAllows = (previousWasHeading && !previousWasTitleHeading) ||
                                  PreviousLineAllowsHeading(index > 0 ? docLines[index - 1].Text : null, p90);
            previousWasTitleHeading = false;

            // SECTION / ARTICLE / PART / ANNEXURE ... (title may sit on the next lines)
            bool isSection = IsSectionHeading(s, out bool sectionHasTitle);
            if (isSection)
            {
                string sectionText = s;
                int lastLineIndex = index;
                if (!sectionHasTitle)
                {
                    int absorbed = 0;
                    while (absorbed < 2 && lastLineIndex + 1 < docLines.Count)
                    {
                        string following = docLines[lastLineIndex + 1].Text.Trim();
                        bool capsTitle = IsAllCapsHeading(following) && !RxCoded.IsMatch(following) &&
                                         !IsSectionHeading(following, out _);
                        bool parenthetical = following.Length >= 3 && following.Length <= 80 &&
                                             following[0] == '(' && following[^1] == ')';
                        if (!capsTitle && !parenthetical) break;
                        sectionText += " " + following;
                        lastLineIndex++;
                        absorbed++;
                    }
                }
                AddHeading(1, sectionText, index, lastLineIndex);
                previousWasHeading = true;
                index = lastLineIndex + 1;
                continue;
            }

            // Coded clause headings such as "IMT.20. REDUCTION IN ..." or "10A: PHYSICAL LOSS"
            if (RxCoded.IsMatch(s))
            {
                AddHeading(2, s, index, index);
                previousWasHeading = true;
                index++;
                continue;
            }

            // Decimal headings such as "2.1 Cleaning" or "2.2.1 Sequence rule"
            int decimalLevel = DecimalHeadingLevel(s);
            if (decimalLevel > 0)
            {
                AddHeading(decimalLevel, s, index, index);
                previousWasHeading = true;
                index++;
                continue;
            }

            // ALL-CAPS headings (consecutive ones are one wrapped title)
            if (previousAllows && IsAllCapsHeading(s) && !RxNumDot.IsMatch(s))
            {
                string capsText = s;
                int lastCapsIndex = index;
                while (lastCapsIndex + 1 < docLines.Count)
                {
                    string following = docLines[lastCapsIndex + 1].Text.Trim();
                    if (!IsAllCapsHeading(following) || RxCoded.IsMatch(following) ||
                        IsSectionHeading(following, out _)) break;
                    capsText += " " + following;
                    lastCapsIndex++;
                }
                AddHeading(1, capsText, index, lastCapsIndex);
                previousWasHeading = true;
                index = lastCapsIndex + 1;
                continue;
            }

            // Numbered clause markers.
            // A number is an outer clause when it follows the previous one in this heading scope. A "1."
            // that appears after the sequence has started, and the 2., 3. ... that follow it, are a nested
            // list inside the current clause (e.g. "18. GRIEVANCE ..." followed by "1. Website", "2. Toll free").
            int candidate = -1;
            int number = 0;
            Match marker = RxNumDot.Match(s);
            if (!marker.Success) marker = RxNumDotOnly.Match(s);
            if (marker.Success) candidate = 0;
            else
            {
                marker = RxNumParen.Match(s);
                if (marker.Success) candidate = 1;
                else
                {
                    marker = RxNumRParen.Match(s);
                    if (marker.Success) candidate = 2;
                }
            }

            int style = -1;
            bool nestedItem = false;
            if (candidate >= 0)
            {
                number = int.Parse(marker.Groups["n"].Value, CultureInfo.InvariantCulture);
                int lastOuter = counters[candidate];
                int lastNested = nestedLast[candidate];
                bool plausibleOuter = (lastOuter == 0 && number <= 50) ||
                                      (number > lastOuter && number <= lastOuter + 10);

                if (number == lastOuter + 1) style = candidate;                              // next clause in sequence
                else if (lastNested > 0 && number == lastNested + 1) nestedItem = true;     // continues a nested list
                else if (number == 1 && lastOuter >= 1) nestedItem = true;                  // nested list starts
                else if (plausibleOuter) style = candidate;                                  // first clause, or a small gap
            }

            if (nestedItem)
            {
                nestedLast[candidate] = number;
                if (current == null) current = NewDraft("paragraph", line);
                else current.Add(line);
                current.SubItems++;
                previousWasHeading = false;
                index++;
                continue;
            }

            if (style >= 0)
            {
                Flush();
                counters[style] = number;
                nestedLast[style] = 0;
                current = NewDraft("clause", line);
                current.Number = number;
                current.Style = style == 0 ? "1." : style == 1 ? "(1)" : "1)";
                current.Marker = s.Split(' ')[0];
                previousWasHeading = false;
                index++;
                continue;
            }

            // Sub-items (a) (i) A. bullets stay inside the clause that owns them
            if (RxSub.IsMatch(s) || RxBullet.IsMatch(s))
            {
                if (current == null) current = NewDraft("paragraph", line);
                else current.Add(line);
                current.SubItems++;
                previousWasHeading = false;
                index++;
                continue;
            }

            // Title-case headings: "Preamble", "Scope of Cover", "Amount Payable:"
            if (IsTitleCaseHeading(s, previousAllows, nextText, p90))
            {
                AddHeading(2, s.TrimEnd(':').Trim(), index, index);
                previousWasHeading = true;
                previousWasTitleHeading = true;
                index++;
                continue;
            }

            // Everything else is body text
            if (current == null) current = NewDraft("paragraph", line);
            else current.Add(line);
            previousWasHeading = false;
            index++;
        }
        Flush();

        // 4. Drafts -> blocks
        string prefix = source.DocumentId[..8];
        int headings = 0, clauses = 0, paragraphs = 0, oversized = 0;

        foreach (var draft in drafts)
        {
            var block = new ExtractedBlock
            {
                Type = draft.Kind,
                Text = draft.Kind == "heading" ? draft.Lines[0] : string.Join("\n", draft.Lines),
                PageNumber = draft.PageStart,
                PageEnd = draft.PageEnd > draft.PageStart ? (int?)draft.PageEnd : null,
                Heading = draft.Path.Count > 0 ? draft.Path[^1] : null,
                HeadingPath = draft.Path.Count > 0 ? draft.Path : null
            };
            block.Set("sourceBlockIds", string.Join(",", draft.SourceIds));
            block.Set("lineCount", draft.Lines.Count.ToString(CultureInfo.InvariantCulture));

            if (draft.Kind == "heading")
            {
                block.HeadingLevel = draft.Level;
                headings++;
            }
            else
            {
                if (draft.Kind == "clause")
                {
                    block.Set("clauseMarker", draft.Marker ?? "");
                    block.Set("clauseNumber", draft.Number.ToString(CultureInfo.InvariantCulture));
                    block.Set("clauseStyle", draft.Style ?? "");
                    clauses++;
                }
                else paragraphs++;

                if (draft.SubItems > 0) block.Set("subItems", draft.SubItems.ToString(CultureInfo.InvariantCulture));
                if (draft.Lines.Count(l => RxTableish.IsMatch(l)) >= 3) block.Set("containsTable", "true");
            }

            doc.Blocks.Add(block);
        }

        // 5. Safety net: structuring may only regroup text, never change a letter or digit
        string before = AlnumStream(string.Concat(pageBlocks.Select(b => b.Text)));
        string after = AlnumStream(string.Concat(doc.Blocks.Select(b => b.Text)));
        if (before != after)
        {
            var fallback = CloneShell(source);
            fallback.Blocks.AddRange(source.Blocks.Select(CloneBlock));
            fallback.Warnings.Add("Structuring changed the text content, so it was discarded and the cleaned pages were kept.");
            fallback.Metadata["structuring"] = "discarded (content check failed)";
            return fallback;
        }

        for (int i = 0; i < doc.Blocks.Count; i++)
        {
            var block = doc.Blocks[i];
            block.Order = i + 1;
            block.BlockId = $"{prefix}-S{i + 1:D4}";
            block.WordCount = WordCountOf(block.Text);
            if (block.Type != "heading" && block.WordCount > 450) oversized++;
        }

        doc.Metadata["structuring"] = "headings, numbered clauses and paragraphs";
        doc.Metadata["structureHeadings"] = headings.ToString(CultureInfo.InvariantCulture);
        doc.Metadata["structureClauses"] = clauses.ToString(CultureInfo.InvariantCulture);
        doc.Metadata["structureParagraphs"] = paragraphs.ToString(CultureInfo.InvariantCulture);
        doc.Metadata["pageBreakStitches"] = stitched.ToString(CultureInfo.InvariantCulture);
        doc.Metadata["blocksOver450Words"] = oversized.ToString(CultureInfo.InvariantCulture);

        if (headings == 0)
            doc.Warnings.Add("No headings were detected. Chunks will carry no heading path.");
        if (clauses == 0)
            doc.Warnings.Add("No numbered clauses were detected. Text is grouped as paragraphs only.");
        if (oversized > 0)
            doc.Warnings.Add($"{oversized} block(s) exceed 450 words; the chunker should split them at sentence boundaries.");
        doc.Warnings.Add(
            "Structure comes from text patterns (numbering, capitals, sequence). Review the outline for missed or false headings.");

        return doc;
    }

    static string BuildOutline(ExtractedDocument d)
    {
        var sb = new StringBuilder();
        sb.AppendLine($"{d.FileName}  ({d.Blocks.Count} blocks)");
        sb.AppendLine(new string('-', 70));

        foreach (var block in d.Blocks)
        {
            int depth = block.Type == "heading" ? Math.Max(0, (block.HeadingLevel ?? 1) - 1)
                                                : block.HeadingPath?.Count ?? 0;
            string indent = new string(' ', depth * 2);
            string location = Location(block);

            if (block.Type == "heading")
                sb.AppendLine($"{indent}# {Truncate(block.Text, 100)}  {location}");
            else
                sb.AppendLine($"{indent}  - {block.Type,-9} {Truncate(block.Text.Replace('\n', ' '), 110)}  {location}  [{block.WordCount} words]");
        }
        return sb.ToString();
    }

    static void PrintCleaningReport(ExtractedDocument cleaned, long milliseconds)
    {
        string Read(string key) => cleaned.Metadata.GetValueOrDefault(key) ?? "0";

        Console.WriteLine();
        Console.WriteLine("========== LAYER 2: CLEANING ==========");
        Console.WriteLine($"Blocks changed   : {Read("cleaningBlocksChanged")} of {cleaned.Blocks.Count}");
        Console.WriteLine($"Line wraps joined: {Read("cleaningLineJoins")}");
        Console.WriteLine($"Characters fixed : {Read("cleaningCharFixes")} (non-breaking spaces, soft hyphens, ligatures)");
        Console.WriteLine($"Blocks reverted  : {Read("cleaningBlocksReverted")} (changed letters/digits, kept as extracted)");
        Console.WriteLine($"Line width p90   : {Read("lineLengthP90")} characters   Time: {milliseconds:N0} ms");
        if (cleaned.Metadata.TryGetValue("repeatedIdentifierTokens", out string? suspects))
            Console.WriteLine($"Repeated tokens  : {Truncate(suspects, 200)}");
    }

    // ==================================================================
    // LAYER 4: CHUNKING
    //
    // One dispatcher, five chunkers. The chunker is chosen by what a block IS (its type),
    // not by the file extension, because one PDF can hold clauses, tables and plain text.
    //
    //   prose  -> ChunkProse    clauses, paragraphs, list items, XML/text blocks
    //   record -> ChunkRecords  spreadsheet rows and XML records
    //   table  -> ChunkTable    Word tables (rows never split, header kept with the chunk)
    //   slide  -> ChunkSlide    PowerPoint: title + body + notes of one slide
    //   code   -> ChunkCode     source code in .txt, cut at top-level declarations
    //
    // Rules for every chunker
    //   * a chunk is made of WHOLE blocks; a block is cut only when it is larger than MaxWords,
    //     and then only at a line or sentence boundary
    //   * text is never rewritten and never duplicated between chunks
    //   * headings are not chunks: their text travels in HeadingPath and in EmbeddingText
    //   * Text is the original, for display and citation. EmbeddingText is what Layer 6 will embed.
    // ==================================================================
    static ChunkSet Chunking(ExtractedDocument structured, ChunkSettings cfg)
    {
        cfg.Validate();

        // 1. Walk the blocks and group neighbours that belong together into runs.
        var chunks = new List<TextChunk>();
        var run = new List<ExtractedBlock>();
        var carriedTitles = new List<ExtractedBlock>();     // a document title joins the first paragraph that follows
        string runKind = "", runKey = "";

        void CloseRun()
        {
            if (run.Count == 0) return;
            chunks.AddRange(ChunkRun(runKind, run, cfg));
            run = new List<ExtractedBlock>();
        }

        foreach (ExtractedBlock block in structured.Blocks)
        {
            string kind = ChunkKindOf(block);
            if (kind == "heading") continue;   // not a chunk: its text is in the HeadingPath of everything below it

            if (block.Type == "title" && !block.SlideNumber.HasValue)
            {
                carriedTitles.Add(block);
                continue;
            }

            string key = ChunkRunKey(kind, block);
            if (run.Count > 0 && (kind != runKind || key != runKey)) CloseRun();

            runKind = kind;
            runKey = key;
            if (kind == "prose" && carriedTitles.Count > 0)
            {
                run.AddRange(carriedTitles);
                carriedTitles.Clear();
            }
            run.Add(block);
        }
        CloseRun();

        if (carriedTitles.Count > 0)   // a title with nothing after it (or only non-prose content)
        {
            runKind = "prose";
            run.AddRange(carriedTitles);
            CloseRun();
        }

        // 2. Identity and embedding text.
        string prefix = structured.DocumentId[..8];
        for (int i = 0; i < chunks.Count; i++)
        {
            TextChunk c = chunks[i];
            c.Order = i + 1;
            c.ChunkId = $"{prefix}-C{i + 1:D4}";
            c.DocumentId = structured.DocumentId;
            c.FileName = structured.FileName;
            c.FileType = structured.FileType;
            c.EmbeddingText = BuildEmbeddingText(c);
        }

        var set = new ChunkSet
        {
            DocumentId = structured.DocumentId,
            FileName = structured.FileName,
            FileType = structured.FileType,
            CreatedAtUtc = DateTime.UtcNow,
            Settings = cfg,
            Chunks = chunks,
            Stats = BuildChunkStats(chunks, cfg)
        };

        // 3. Safety checks. The chunker may only regroup text: nothing lost, nothing added.
        List<ExtractedBlock> content = structured.Blocks.Where(b => ChunkKindOf(b) != "heading").ToList();
        string expected = AlnumStream(string.Concat(content.Select(b => b.Text)));
        string actual = AlnumStream(string.Concat(chunks.Select(c => c.Text)));
        set.Stats.ContentCheckPassed = expected == actual;

        var covered = new HashSet<string>(chunks.SelectMany(c => c.SourceBlockIds));
        set.Stats.UncoveredBlocks = content.Count(b => !covered.Contains(b.BlockId));

        // 4. Warnings a person should read.
        List<string> warnings = set.Warnings;
        if (chunks.Count == 0)
            warnings.Add("No chunks were produced: the document has no text content.");
        if (!set.Stats.ContentCheckPassed)
            warnings.Add("CHECK FAILED: letters and digits in the chunks differ from the structured blocks. Do not index this output.");
        if (set.Stats.UncoveredBlocks > 0)
            warnings.Add($"{set.Stats.UncoveredBlocks} block(s) are not part of any chunk.");

        var pathTexts = new HashSet<string>(chunks.SelectMany(c => c.HeadingPath ?? new List<string>()));
        List<string> orphanHeadings = structured.Blocks
            .Where(b => ChunkKindOf(b) == "heading" && !pathTexts.Contains(b.Text))
            .Select(b => Truncate(b.Text, 50))
            .ToList();
        if (orphanHeadings.Count > 0)
            warnings.Add($"{orphanHeadings.Count} heading(s) have no text under them and appear in no chunk: {string.Join("; ", orphanHeadings.Take(5))}.");

        if (set.Stats.ChunksOverMaxWords > 0)
            warnings.Add($"{set.Stats.ChunksOverMaxWords} chunk(s) exceed {cfg.MaxWords} words because one line or record could not be split further.");

        int proseChunks = chunks.Count(c => c.Strategy == "clause" || c.Strategy == "paragraph");
        int smallProse = chunks.Count(c => (c.Strategy == "clause" || c.Strategy == "paragraph") && c.WordCount < cfg.MinWords);
        if (proseChunks >= 5 && smallProse * 100 / proseChunks >= 30)
            warnings.Add($"{smallProse} of {proseChunks} text chunks are under {cfg.MinWords} words; the document is made of many short, separate blocks.");

        foreach (string w in structured.Warnings)
            if (!warnings.Contains(w)) warnings.Add(w);

        return set;
    }

    // What kind of chunker handles this block?
    static string ChunkKindOf(ExtractedBlock b)
    {
        if (b.SlideNumber.HasValue) return "slide";
        if (b.Type == "heading") return "heading";
        if (b.Type == "record") return "record";
        if (b.Type == "tableHeader" || b.Type == "tableRow") return "table";
        if (b.Type == "codeBlock") return "code";
        return "prose";
    }

    // Neighbouring blocks form one run only when this key is equal (same section, same sheet, same table, same slide).
    static string ChunkRunKey(string kind, ExtractedBlock b)
    {
        string path = string.Join(" > ", b.HeadingPath ?? new List<string>());
        return kind switch
        {
            "slide" => $"{b.SlideNumber}",
            "record" => $"{b.SheetName}|{path}|{MetaOf(b, "xmlElement")}",
            "table" => $"{MetaOf(b, "tableIndex")}|{path}",
            "code" => "code",
            _ => $"{b.SheetName}|{path}"
        };
    }

    static List<TextChunk> ChunkRun(string kind, List<ExtractedBlock> blocks, ChunkSettings cfg) => kind switch
    {
        "slide" => ChunkSlide(blocks, cfg),
        "record" => ChunkRecords(blocks, cfg),
        "table" => ChunkTable(blocks, cfg),
        "code" => ChunkCode(blocks, cfg),
        _ => ChunkProse(blocks, cfg)
    };

    static string MetaOf(ExtractedBlock b, string key) =>
        b.Metadata != null && b.Metadata.TryGetValue(key, out string? value) ? value : "";

    // ------------------------------------------------------------------
    // Shared building blocks
    // ------------------------------------------------------------------
    // A ChunkPiece is the unit that gets packed: a whole block, or one part of a block that was too large.
    sealed class ChunkPiece
    {
        public string Text = "";
        public int Words;
        public List<ExtractedBlock> Blocks { get; } = new();
        public int? LineStart;
        public int? LineEnd;
        public int PartIndex = 1;
        public int PartCount = 1;
    }

    static List<ChunkPiece> MakePieces(ExtractedBlock block, ChunkSettings cfg)
    {
        int words = WordCountOf(block.Text);
        if (words <= cfg.MaxWords)
        {
            var whole = new ChunkPiece { Text = block.Text, Words = words };
            whole.Blocks.Add(block);
            return new List<ChunkPiece> { whole };
        }

        List<string> parts = SplitOversized(block.Text, cfg.TargetWords, cfg.MaxWords, cfg.MinWords);
        var pieces = new List<ChunkPiece>();
        for (int i = 0; i < parts.Count; i++)
        {
            var piece = new ChunkPiece { Text = parts[i], Words = WordCountOf(parts[i]), PartIndex = i + 1, PartCount = parts.Count };
            piece.Blocks.Add(block);
            pieces.Add(piece);
        }
        return pieces;
    }

    // Sentence ends, but not after "Rs." "No." "Ltd." "Shri" or a single initial ("N. Sankaran", "i.e.").
    static readonly Regex RxSentenceBreak = new(
        @"(?<!\b(?:Rs|No|Nos|Ltd|Pvt|Co|Mr|Mrs|Ms|Dr|Smt|Shri|Sr|Jr|St|Sec|Art|vs|etc)\.)(?<!\b[A-Za-z]\.)(?<=[.!?;])\s+(?=[A-Z0-9(\u201C""'])",
        RegexOptions.Compiled);

    // Cut a text that is larger than MaxWords: first at line breaks, then at sentence ends, and only as
    // a last resort every TargetWords words. Parts are packed up to TargetWords; a tiny tail joins the part before it.
    static List<string> SplitOversized(string text, int target, int max, int min)
    {
        var units = new List<(string Text, string Separator)>();
        string[] lines = text.Split('\n');
        for (int li = 0; li < lines.Length; li++)
        {
            string line = lines[li].Trim();
            if (line.Length == 0) continue;

            string lineSeparator = units.Count == 0 ? "" : "\n";
            if (WordCountOf(line) <= max)
            {
                units.Add((line, lineSeparator));
                continue;
            }

            bool firstOfLine = true;
            foreach (string sentence in RxSentenceBreak.Split(line))
            {
                string s = sentence.Trim();
                if (s.Length == 0) continue;

                string separator = firstOfLine ? lineSeparator : " ";
                firstOfLine = false;

                if (WordCountOf(s) <= max)
                {
                    units.Add((s, separator));
                    continue;
                }

                string[] words = s.Split(' ', StringSplitOptions.RemoveEmptyEntries);
                for (int w = 0; w < words.Length; w += target)
                    units.Add((string.Join(' ', words.Skip(w).Take(target)), w == 0 ? separator : " "));
            }
        }

        var parts = new List<string>();
        var sb = new StringBuilder();
        int count = 0;
        foreach (var (unitText, separator) in units)
        {
            int w = WordCountOf(unitText);
            if (count > 0 && count + w > target)
            {
                parts.Add(sb.ToString());
                sb.Clear();
                count = 0;
            }
            if (count > 0) sb.Append(separator);
            sb.Append(unitText);
            count += w;
        }
        if (count > 0) parts.Add(sb.ToString());

        if (parts.Count > 1)
        {
            int tail = WordCountOf(parts[^1]);
            if (tail < min && WordCountOf(parts[^2]) + tail <= max)
            {
                parts[^2] = parts[^2] + "\n" + parts[^1];
                parts.RemoveAt(parts.Count - 1);
            }
        }
        return parts;
    }

    // Greedy packing in document order. A piece joins the open group while the group stays within
    // `target`; a group below `min` may grow up to `max`. A tiny last group joins the one before it.
    static List<List<ChunkPiece>> PackPieces(List<ChunkPiece> pieces, int target, int min, int max)
    {
        var groups = new List<List<ChunkPiece>>();
        var current = new List<ChunkPiece>();
        int words = 0;

        foreach (ChunkPiece piece in pieces)
        {
            bool fits = current.Count == 0 ||
                        words + piece.Words <= target ||
                        (words < min && words + piece.Words <= max);
            if (!fits)
            {
                groups.Add(current);
                current = new List<ChunkPiece>();
                words = 0;
            }
            current.Add(piece);
            words += piece.Words;
        }
        if (current.Count > 0) groups.Add(current);

        if (groups.Count > 1)
        {
            int lastWords = groups[^1].Sum(p => p.Words);
            int previousWords = groups[^2].Sum(p => p.Words);
            if (lastWords < min && previousWords + lastWords <= max)
            {
                groups[^2].AddRange(groups[^1]);
                groups.RemoveAt(groups.Count - 1);
            }
        }
        return groups;
    }

    // Builds a chunk from a group of pieces and copies the source location from the blocks it contains.
    static TextChunk NewChunk(string strategy, List<ChunkPiece> group)
    {
        List<ExtractedBlock> blocks = group.SelectMany(p => p.Blocks).Distinct().ToList();
        ExtractedBlock first = blocks.FirstOrDefault(b => b.Type != "title") ?? blocks[0];   // the section comes from real content

        var chunk = new TextChunk
        {
            Strategy = strategy,
            Text = string.Join("\n", group.Select(p => p.Text)),
            SourceBlockIds = blocks.Select(b => b.BlockId).ToList(),
            HeadingPath = first.HeadingPath != null ? new List<string>(first.HeadingPath) : null,
            SlideNumber = first.SlideNumber,
            SheetName = first.SheetName,
            XmlPath = first.XmlPath
        };
        chunk.WordCount = WordCountOf(chunk.Text);

        List<ExtractedBlock> withPages = blocks.Where(b => b.PageNumber.HasValue).ToList();
        if (withPages.Count > 0)
        {
            chunk.PageStart = withPages.Min(b => b.PageNumber!.Value);
            chunk.PageEnd = withPages.Max(b => b.PageEnd ?? b.PageNumber!.Value);
        }

        List<ExtractedBlock> withRows = blocks.Where(b => b.RowNumber.HasValue).ToList();
        if (withRows.Count > 0)
        {
            chunk.RowStart = withRows.Min(b => b.RowNumber!.Value);
            chunk.RowEnd = withRows.Max(b => b.RowNumber!.Value);
        }

        List<int> lineStarts = group.Where(p => p.LineStart.HasValue).Select(p => p.LineStart!.Value).ToList();
        List<int> lineEnds = group.Where(p => p.LineEnd.HasValue).Select(p => p.LineEnd!.Value).ToList();
        if (lineStarts.Count == 0)
        {
            lineStarts = blocks.Where(b => b.StartLine.HasValue).Select(b => b.StartLine!.Value).ToList();
            lineEnds = blocks.Where(b => b.EndLine.HasValue).Select(b => b.EndLine!.Value).ToList();
        }
        if (lineStarts.Count > 0 && lineEnds.Count > 0)
        {
            chunk.LineStart = lineStarts.Min();
            chunk.LineEnd = lineEnds.Max();
        }

        if (group.Any(p => p.PartCount > 1))
        {
            chunk.Set("splitFromOversizedBlock", "true");
            if (group.Count == 1) chunk.Set("part", $"{group[0].PartIndex} of {group[0].PartCount}");
        }
        if (blocks.Any(b => MetaOf(b, "containsTable") == "true")) chunk.Set("containsTable", "true");

        return chunk;
    }

    // The text that Layer 6 will embed: where the chunk lives, then the chunk itself.
    static string BuildEmbeddingText(TextChunk c)
    {
        var sb = new StringBuilder();
        sb.Append("Document: ").Append(c.FileName).Append('\n');
        if (c.HeadingPath != null && c.HeadingPath.Count > 0)
            sb.Append("Section: ").Append(string.Join(" > ", c.HeadingPath)).Append('\n');
        if (!string.IsNullOrWhiteSpace(c.ContextHeader))
            sb.Append("Context: ").Append(c.ContextHeader).Append('\n');

        string? tableHeader = c.Metadata != null && c.Metadata.TryGetValue("tableHeader", out string? th) ? th : null;
        if (tableHeader != null && !c.Text.StartsWith(tableHeader, StringComparison.Ordinal))
            sb.Append("Table columns: ").Append(tableHeader).Append('\n');

        sb.Append(c.Text);
        return sb.ToString();
    }

    static ChunkStats BuildChunkStats(List<TextChunk> chunks, ChunkSettings cfg)
    {
        var stats = new ChunkStats { ChunkCount = chunks.Count };
        if (chunks.Count == 0) return stats;

        List<int> words = chunks.Select(c => c.WordCount).ToList();
        stats.TotalWords = words.Sum();
        stats.AverageWords = (int)Math.Round(words.Average());
        stats.SmallestChunkWords = words.Min();
        stats.LargestChunkWords = words.Max();
        stats.ChunksOverMaxWords = words.Count(w => w > cfg.MaxWords);
        stats.ByStrategy = chunks.GroupBy(c => c.Strategy)
            .OrderByDescending(g => g.Count())
            .ToDictionary(g => g.Key, g => g.Count());
        return stats;
    }

    // ------------------------------------------------------------------
    // Chunker 1: PROSE (clauses, paragraphs, list items)
    // Whole clauses are packed under one heading path. Clauses are never glued across headings.
    // ------------------------------------------------------------------
    static List<TextChunk> ChunkProse(List<ExtractedBlock> blocks, ChunkSettings cfg)
    {
        var pieces = new List<ChunkPiece>();
        foreach (ExtractedBlock block in blocks)
            pieces.AddRange(MakePieces(block, cfg));

        var chunks = new List<TextChunk>();
        foreach (List<ChunkPiece> group in PackPieces(pieces, cfg.TargetWords, cfg.MinWords, cfg.MaxWords))
        {
            bool hasClause = group.Any(p => p.Blocks[0].Type == "clause");
            TextChunk chunk = NewChunk(hasClause ? "clause" : "paragraph", group);

            List<string> markers = group.Select(p => p.Blocks[0])
                .Where(b => b.Type == "clause")
                .Select(b => MetaOf(b, "clauseMarker"))
                .Where(m => m.Length > 0)
                .Distinct()
                .ToList();
            if (markers.Count > 0)
                chunk.Set("clauses", markers.Count == 1 ? markers[0] : $"{markers[0]} to {markers[^1]}");

            chunks.Add(chunk);
        }
        return chunks;
    }

    // ------------------------------------------------------------------
    // Chunker 2: RECORDS (spreadsheet rows, XML records)
    // Up to RecordsPerChunk related records per chunk; a record is never split unless it is larger than MaxWords.
    // Field values stay as structured data in `Records`, so exact lookups do not depend on the embedding.
    // ------------------------------------------------------------------
    static List<TextChunk> ChunkRecords(List<ExtractedBlock> blocks, ChunkSettings cfg)
    {
        var chunks = new List<TextChunk>();
        var current = new List<ExtractedBlock>();
        int words = 0;

        void Flush()
        {
            if (current.Count == 0) return;
            chunks.Add(RecordChunk(current));
            current = new List<ExtractedBlock>();
            words = 0;
        }

        foreach (ExtractedBlock block in blocks)
        {
            int w = WordCountOf(block.Text);
            if (w > cfg.MaxWords)
            {
                Flush();
                chunks.AddRange(SplitRecord(block, cfg));
                continue;
            }

            if (current.Count > 0 && (current.Count >= cfg.RecordsPerChunk || words + w > cfg.TargetWords)) Flush();
            current.Add(block);
            words += w;
        }
        Flush();
        return chunks;
    }

    static RecordRef ToRecordRef(ExtractedBlock b) => new() { RowNumber = b.RowNumber, XmlPath = b.XmlPath, Fields = b.Fields };

    static TextChunk RecordChunk(List<ExtractedBlock> records)
    {
        var group = new List<ChunkPiece>();
        foreach (ExtractedBlock record in records)
        {
            var piece = new ChunkPiece { Text = record.Text, Words = WordCountOf(record.Text) };
            piece.Blocks.Add(record);
            group.Add(piece);
        }

        TextChunk chunk = NewChunk("record", group);
        chunk.Records = records.Select(ToRecordRef).ToList();
        if (records.Count > 1)
        {
            chunk.Set("recordCount", records.Count.ToString(CultureInfo.InvariantCulture));
            string? lastPath = records[^1].XmlPath;
            if (lastPath != null) chunk.Set("lastXmlPath", lastPath);
        }
        return chunk;
    }

    static List<TextChunk> SplitRecord(ExtractedBlock record, ChunkSettings cfg)
    {
        List<string> parts = SplitOversized(record.Text, cfg.TargetWords, cfg.MaxWords, cfg.MinWords);
        var chunks = new List<TextChunk>();
        for (int i = 0; i < parts.Count; i++)
        {
            var piece = new ChunkPiece { Text = parts[i], Words = WordCountOf(parts[i]), PartIndex = i + 1, PartCount = parts.Count };
            piece.Blocks.Add(record);

            TextChunk chunk = NewChunk("record", new List<ChunkPiece> { piece });
            chunk.Records = new List<RecordRef> { ToRecordRef(record) };
            chunks.Add(chunk);
        }
        return chunks;
    }

    // ------------------------------------------------------------------
    // Chunker 3: TABLES (Word)
    // Rows are never split. Every chunk keeps the column header: in its text when it is the first one,
    // in its EmbeddingText and metadata when it is a continuation.
    // ------------------------------------------------------------------
    static List<TextChunk> ChunkTable(List<ExtractedBlock> blocks, ChunkSettings cfg)
    {
        string header = blocks.Where(b => b.Type == "tableHeader").Select(b => b.Text).FirstOrDefault() ?? "";

        var pieces = new List<ChunkPiece>();
        foreach (ExtractedBlock block in blocks)
            pieces.AddRange(MakePieces(block, cfg));

        var chunks = new List<TextChunk>();
        foreach (List<ChunkPiece> group in PackPieces(pieces, cfg.TargetWords, 0, cfg.MaxWords))
        {
            TextChunk chunk = NewChunk("table", group);
            List<ExtractedBlock> rows = group.SelectMany(p => p.Blocks).Distinct().ToList();

            if (header.Length > 0) chunk.Set("tableHeader", header);
            chunk.Set("tableIndex", MetaOf(blocks[0], "tableIndex"));

            List<string> rowNumbers = rows.Select(b => MetaOf(b, "tableRow")).Where(r => r.Length > 0).ToList();
            if (rowNumbers.Count > 0)
                chunk.Set("tableRows", rowNumbers.Count == 1 ? rowNumbers[0] : $"{rowNumbers[0]}-{rowNumbers[^1]}");

            List<RecordRef> withFields = rows.Where(b => b.Fields != null).Select(ToRecordRef).ToList();
            if (withFields.Count > 0) chunk.Records = withFields;

            chunks.Add(chunk);
        }
        return chunks;
    }

    // ------------------------------------------------------------------
    // Chunker 4: SLIDES (PowerPoint)
    // One slide = one chunk (title, text, table rows and speaker notes together) while it fits in MaxWords.
    // ------------------------------------------------------------------
    static List<TextChunk> ChunkSlide(List<ExtractedBlock> blocks, ChunkSettings cfg)
    {
        var pieces = new List<ChunkPiece>();
        foreach (ExtractedBlock block in blocks)
            pieces.AddRange(MakePieces(block, cfg));

        var chunks = new List<TextChunk>();
        foreach (List<ChunkPiece> group in PackPieces(pieces, cfg.MaxWords, cfg.MinWords, cfg.MaxWords))
        {
            TextChunk chunk = NewChunk("slide", group);
            List<ExtractedBlock> members = group.SelectMany(p => p.Blocks).Distinct().ToList();
            if (members.Any(b => b.Type == "speakerNotes")) chunk.Set("hasSpeakerNotes", "true");
            if (members.Any(b => MetaOf(b, "hiddenSlide") == "true")) chunk.Set("hiddenSlide", "true");
            chunks.Add(chunk);
        }
        return chunks;
    }

    // ------------------------------------------------------------------
    // Chunker 5: CODE (.txt files that contain source code)
    // A new segment starts at a top-level declaration (outside any braces), together with the comments or
    // decorators written directly above it. Segments are packed up to TargetWords; line numbers are kept.
    // ------------------------------------------------------------------
    static readonly Regex RxCodeDeclaration = new(
        @"^(?:export|import|from|class|interface|enum|struct|record|namespace|function|async|def|public|private|protected|internal|static|const|let|var|type|using|package|func|fn)\b",
        RegexOptions.Compiled);
    static readonly Regex RxCodeStartsPreamble = new(@"^(?://|/\*|#|@|\[)", RegexOptions.Compiled);
    static readonly Regex RxCodeCommentLike = new(@"^\s*(?://|/\*|\*|#|@|\[)", RegexOptions.Compiled);
    static readonly Regex RxCodeStrings = new(@"""(?:\\.|[^""\\])*""|'(?:\\.|[^'\\])*'|`[^`]*`", RegexOptions.Compiled);

    static int BraceDelta(string line)
    {
        string stripped = RxCodeStrings.Replace(line, "");
        int delta = 0;
        foreach (char c in stripped)
        {
            if (c == '{') delta++;
            else if (c == '}') delta--;
        }
        return delta;
    }

    static List<TextChunk> ChunkCode(List<ExtractedBlock> blocks, ChunkSettings cfg)
    {
        var lines = new List<(string Text, int No, ExtractedBlock Block)>();
        foreach (ExtractedBlock block in blocks)
        {
            string[] parts = block.Text.Split('\n');
            int start = block.StartLine ?? 1;
            for (int i = 0; i < parts.Length; i++)
                lines.Add((parts[i], start + i, block));
        }

        var segments = new List<ChunkPiece>();
        var segment = new List<(string Text, int No, ExtractedBlock Block)>();
        int depth = 0;

        void CloseSegment()
        {
            if (segment.Count == 0) return;
            segments.AddRange(SegmentPieces(segment, cfg));
            segment = new List<(string Text, int No, ExtractedBlock Block)>();
        }

        foreach (var line in lines)
        {
            bool startsNewUnit = depth <= 0 &&
                                 (RxCodeDeclaration.IsMatch(line.Text) || RxCodeStartsPreamble.IsMatch(line.Text));
            bool segmentIsOnlyComments = segment.All(l => l.Text.Trim().Length == 0 || RxCodeCommentLike.IsMatch(l.Text));
            if (startsNewUnit && segment.Count > 0 && !segmentIsOnlyComments) CloseSegment();

            segment.Add(line);
            depth += BraceDelta(line.Text);
        }
        CloseSegment();

        string language = MetaOf(blocks[0], "languageGuess");
        var chunks = new List<TextChunk>();
        foreach (List<ChunkPiece> group in PackPieces(segments, cfg.TargetWords, cfg.MinWords, cfg.MaxWords))
        {
            TextChunk chunk = NewChunk("code", group);
            if (language.Length > 0) chunk.Set("languageGuess", language);
            chunks.Add(chunk);
        }
        return chunks;
    }

    // One declaration becomes one piece; a declaration larger than MaxWords is cut between lines.
    static List<ChunkPiece> SegmentPieces(List<(string Text, int No, ExtractedBlock Block)> segment, ChunkSettings cfg)
    {
        var result = new List<ChunkPiece>();
        var part = new List<(string Text, int No, ExtractedBlock Block)>();
        int words = 0;

        void Emit()
        {
            if (part.Count == 0) return;
            var piece = new ChunkPiece
            {
                Text = string.Join("\n", part.Select(l => l.Text)),
                LineStart = part[0].No,
                LineEnd = part[^1].No
            };
            piece.Words = WordCountOf(piece.Text);
            foreach (ExtractedBlock b in part.Select(l => l.Block).Distinct()) piece.Blocks.Add(b);
            result.Add(piece);
            part = new List<(string Text, int No, ExtractedBlock Block)>();
            words = 0;
        }

        int total = segment.Sum(l => WordCountOf(l.Text));
        if (total <= cfg.MaxWords)
        {
            part.AddRange(segment);
            Emit();
            return result;
        }

        foreach (var line in segment)
        {
            int w = WordCountOf(line.Text);
            if (part.Count > 0 && words + w > cfg.TargetWords) Emit();
            part.Add(line);
            words += w;
        }
        Emit();

        for (int i = 0; i < result.Count; i++)
        {
            result[i].PartIndex = i + 1;
            result[i].PartCount = result.Count;
        }
        return result;
    }

    // ==================================================================
    // LAYER 5: CONTEXT HEADERS  (optional; UseContextHeaders = true in Main)
    //
    // The chat model writes ONE short sentence per chunk that says where the chunk sits in the document.
    // It goes into EmbeddingText only. The chunk Text is never touched.
    // Guards: the reply must be short, and it may not contain a number that is not in the source.
    // Results are cached per chunk content, and the number of calls is capped.
    // ==================================================================
    const string ContextHeaderSystemPrompt =
        "You write one short context sentence (at most 35 words) that situates a document excerpt, so that a search engine can find it. " +
        "Use only facts that appear in the document name, the section path or the excerpt. " +
        "Never add numbers, amounts, dates or names that are not in them. Do not repeat the excerpt. Return only the sentence.";

    static async Task ContextHeaders(ChunkSet set, ModelClient? models, AppSettings settings)
    {
        if (models == null || !settings.Models.ChatConfigured)
        {
            set.Warnings.Add("Context headers were requested but the chat model is not configured; chunks keep plain headings.");
            return;
        }

        var cache = new Dictionary<string, string?>();
        int calls = 0, added = 0, rejected = 0, consecutiveFailures = 0;

        foreach (TextChunk chunk in set.Chunks)
        {
            string key = Sha256Hex(chunk.FileName + "|" + string.Join(">", chunk.HeadingPath ?? new List<string>()) + "|" + chunk.Text);

            if (cache.TryGetValue(key, out string? cached))
            {
                if (cached != null)
                {
                    chunk.ContextHeader = cached;
                    chunk.EmbeddingText = BuildEmbeddingText(chunk);
                    added++;
                }
                continue;
            }

            if (calls >= settings.MaxContextHeaderCalls)
            {
                set.Warnings.Add($"Context headers stopped after {calls} model calls (MaxContextHeaderCalls). The remaining chunks have plain headings.");
                break;
            }

            calls++;
            try
            {
                string reply = await models.ChatAsync(ContextHeaderSystemPrompt, BuildContextHeaderRequest(chunk));
                string? header = ValidateContextHeader(reply, chunk);
                cache[key] = header;
                consecutiveFailures = 0;

                if (header == null)
                {
                    rejected++;
                    continue;
                }

                chunk.ContextHeader = header;
                chunk.EmbeddingText = BuildEmbeddingText(chunk);
                added++;
            }
            catch (Exception ex)
            {
                consecutiveFailures++;
                if (consecutiveFailures >= 3)
                {
                    set.Warnings.Add($"Context headers stopped after repeated model errors: {ex.Message}");
                    break;
                }
            }
        }

        set.Stats.ContextHeadersAdded = added;
        set.Stats.ContextHeadersRejected = rejected;
    }

    static string BuildContextHeaderRequest(TextChunk chunk)
    {
        string path = chunk.HeadingPath != null && chunk.HeadingPath.Count > 0 ? string.Join(" > ", chunk.HeadingPath) : "(none)";
        return $"Document: {chunk.FileName}\nSection: {path}\n\nExcerpt:\n{Truncate(chunk.Text, 4000)}";
    }

    static string? ValidateContextHeader(string reply, TextChunk chunk)
    {
        string header = Regex.Replace(reply.Trim().Trim('"'), @"\s+", " ");
        if (header.Length == 0 || WordCountOf(header) > 60) return null;

        string source = chunk.FileName + " " + string.Join(" ", chunk.HeadingPath ?? new List<string>()) + " " + chunk.Text;
        foreach (Match m in Regex.Matches(header, @"\d[\d,./-]*"))
        {
            string number = m.Value.TrimEnd('.', ',', '-', '/');
            if (!source.Contains(number, StringComparison.Ordinal)) return null;   // invented figure
        }
        return header;
    }

    static string Sha256Hex(string value) =>
        Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(value)));

    // ------------------------------------------------------------------
    // Chunk output (console report and readable listing)
    // ------------------------------------------------------------------
    static string ChunkLocation(TextChunk c)
    {
        var parts = new List<string>();
        if (c.PageStart.HasValue)
            parts.Add(c.PageEnd.HasValue && c.PageEnd != c.PageStart ? $"pages {c.PageStart}-{c.PageEnd}" : $"page {c.PageStart}");
        if (c.SlideNumber.HasValue) parts.Add($"slide {c.SlideNumber}");
        if (c.SheetName != null) parts.Add($"sheet '{c.SheetName}'");
        if (c.RowStart.HasValue)
            parts.Add(c.RowEnd.HasValue && c.RowEnd != c.RowStart ? $"rows {c.RowStart}-{c.RowEnd}" : $"row {c.RowStart}");
        if (c.LineStart.HasValue) parts.Add($"lines {c.LineStart}-{c.LineEnd}");
        if (c.XmlPath != null) parts.Add(c.XmlPath);
        return parts.Count == 0 ? "no location" : string.Join(", ", parts);
    }

    static string BuildChunkListing(ChunkSet set)
    {
        var sb = new StringBuilder();
        sb.AppendLine($"{set.FileName}  ({set.Chunks.Count} chunks)");
        sb.AppendLine(new string('=', 78));

        foreach (TextChunk c in set.Chunks)
        {
            sb.AppendLine();
            sb.AppendLine($"[{c.ChunkId}] {c.Strategy} | {c.WordCount} words | {ChunkLocation(c)}");
            if (c.HeadingPath != null && c.HeadingPath.Count > 0)
                sb.AppendLine($"Section: {string.Join(" > ", c.HeadingPath)}");
            if (!string.IsNullOrWhiteSpace(c.ContextHeader))
                sb.AppendLine($"Context: {c.ContextHeader}");
            sb.AppendLine(new string('-', 78));
            sb.AppendLine(c.Text);
        }
        return sb.ToString();
    }

    static void PrintChunkReport(ChunkSet set, List<LayerTiming> times, List<string> savedFiles)
    {
        ChunkStats s = set.Stats;

        Console.WriteLine();
        foreach (LayerTiming t in times)
            Console.WriteLine($"  Layer {t.Layer} {t.Milliseconds,7:N0} ms   {t.Note}");

        Console.WriteLine();
        Console.WriteLine("========== RESULT: CHUNKS ==========");
        Console.WriteLine($"Chunks      : {s.ChunkCount:N0}   Words: {s.TotalWords:N0}   Average: {s.AverageWords}   Smallest: {s.SmallestChunkWords}   Largest: {s.LargestChunkWords}");
        if (s.ByStrategy.Count > 0)
            Console.WriteLine("By strategy : " + string.Join(", ", s.ByStrategy.Select(kv => $"{kv.Key} {kv.Value}")));
        Console.WriteLine($"Checks      : content preserved = {(s.ContentCheckPassed ? "YES" : "NO")}, blocks not in any chunk = {s.UncoveredBlocks}");

        if (set.Warnings.Count > 0)
        {
            Console.WriteLine("\nWarnings:");
            foreach (string warning in set.Warnings) Console.WriteLine($"  ! {warning}");
        }

        Console.WriteLine("\nFirst chunks:");
        foreach (TextChunk c in set.Chunks.Take(6))
        {
            Console.WriteLine($"  [{c.ChunkId}] {c.Strategy,-9} {c.WordCount,4} words  {ChunkLocation(c)}");
            if (c.HeadingPath != null && c.HeadingPath.Count > 0)
                Console.WriteLine($"      Section: {Truncate(string.Join(" > ", c.HeadingPath), 110)}");
            Console.WriteLine($"      {Truncate(c.Text.Replace('\n', ' '), 160)}");
        }

        Console.WriteLine("\nSaved:");
        foreach (string file in savedFiles) Console.WriteLine($"  {file}");
    }

    // ==================================================================
    // OUTPUT  (JSON, files, console summaries)
    // ==================================================================
    static readonly JsonSerializerOptions JsonOptions = new()
    {
        WriteIndented = true,
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping,   // no \u0027 noise
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull
    };

    static string ToJson<T>(T value) => JsonSerializer.Serialize(value, JsonOptions);

    // Writes into a "rag_output" folder beside the source file (so a folder run never re-reads its own output).
    static string SaveFile(string sourcePath, string suffix, string content)
    {
        string name = Path.GetFileNameWithoutExtension(sourcePath) + suffix;
        string sourceFolder = Path.GetDirectoryName(Path.GetFullPath(sourcePath)) ?? Environment.CurrentDirectory;
        try
        {
            return WriteOutput(Path.Combine(sourceFolder, "rag_output"), name, content);
        }
        catch (UnauthorizedAccessException)
        {
            return WriteOutput(Path.Combine(Environment.CurrentDirectory, "rag_output"), name, content);
        }
    }

    static string WriteOutput(string folder, string name, string content)
    {
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, name);
        File.WriteAllText(path, content, new UTF8Encoding(false));
        return path;
    }

    static void PrintSummary(ExtractedDocument d, long milliseconds, string title)
    {
        Console.WriteLine();
        Console.WriteLine($"========== {title} ==========");
        Console.WriteLine($"File        : {d.FileName} ({d.FileSizeBytes:N0} bytes)");
        Console.WriteLine($"Document ID : {d.DocumentId[..16]}...");
        Console.WriteLine($"Extractor   : {d.Extractor}");
        Console.WriteLine($"Blocks      : {d.Blocks.Count:N0}   Words: {d.Blocks.Sum(b => b.WordCount):N0}   Time: {milliseconds:N0} ms");

        foreach (var group in d.Blocks.GroupBy(b => b.Type).OrderByDescending(g => g.Count()))
            Console.WriteLine($"  {group.Key,-14}{group.Count():N0}");

        if (d.Metadata.Count > 0)
        {
            Console.WriteLine("\nDocument metadata:");
            foreach (var kv in d.Metadata) Console.WriteLine($"  {kv.Key}: {Truncate(kv.Value, 200)}");
        }

        if (d.Warnings.Count > 0)
        {
            Console.WriteLine("\nWarnings:");
            foreach (string warning in d.Warnings) Console.WriteLine($"  ! {warning}");
        }

        Console.WriteLine("\nPreview (first 5 blocks):");
        foreach (var block in d.Blocks.Take(5))
        {
            Console.WriteLine($"  [{block.BlockId}] {block.Type} {Location(block)}");
            Console.WriteLine($"      {Truncate(block.Text.Replace('\n', ' '), 240)}");
        }
    }

    static string Location(ExtractedBlock b)
    {
        var parts = new List<string>();
        if (b.PageNumber.HasValue)
            parts.Add(b.PageEnd.HasValue && b.PageEnd != b.PageNumber ? $"pages {b.PageNumber}-{b.PageEnd}" : $"page {b.PageNumber}");
        if (b.SlideNumber.HasValue) parts.Add($"slide {b.SlideNumber}");
        if (b.SheetName != null) parts.Add($"sheet '{b.SheetName}'");
        if (b.RowNumber.HasValue) parts.Add($"row {b.RowNumber}");
        if (b.StartLine.HasValue) parts.Add($"lines {b.StartLine}-{b.EndLine}");
        if (b.XmlPath != null) parts.Add(b.XmlPath);
        if (b.Heading != null && b.Type != "heading" && b.Type != "title") parts.Add($"under \"{Truncate(b.Heading, 40)}\"");
        return parts.Count == 0 ? "" : "(" + string.Join(", ", parts) + ")";
    }

    static string Truncate(string text, int max) => text.Length <= max ? text : text[..max] + "...";

    // ==================================================================
    // MODELS
    // ==================================================================
    sealed record PdfPageData(int Number, string Text);
}

public sealed class ExtractedDocument
{
    public string DocumentId { get; set; } = "";
    public string FileName { get; set; } = "";
    public string FileType { get; set; } = "";
    public long FileSizeBytes { get; set; }
    public string Extractor { get; set; } = "";
    public DateTime ExtractedAtUtc { get; set; }
    public Dictionary<string, string> Metadata { get; set; } = new();
    public List<string> Warnings { get; set; } = new();
    public List<ExtractedBlock> Blocks { get; set; } = new();
}

public sealed class ExtractedBlock
{
    public int Order { get; set; }
    public string BlockId { get; set; } = "";
    public string Type { get; set; } = "";          // page | title | heading | paragraph | listItem | tableHeader | tableRow | record | slideText | speakerNotes | codeBlock | xmlContext ...
    public string Text { get; set; } = "";
    public string? RawText { get; set; }            // only set when cleaning changed the text
    public int WordCount { get; set; }

    // Source location (only the ones that apply to the file type are filled)
    public int? PageNumber { get; set; }            // first page
    public int? PageEnd { get; set; }               // last page when a block spans pages
    public int? SlideNumber { get; set; }
    public string? SheetName { get; set; }
    public int? RowNumber { get; set; }
    public int? StartLine { get; set; }
    public int? EndLine { get; set; }
    public string? XmlPath { get; set; }

    // Structure
    public int? HeadingLevel { get; set; }
    public string? Heading { get; set; }
    public List<string>? HeadingPath { get; set; }

    // Structured values (spreadsheet rows, table rows, XML records) for metadata filtering
    public Dictionary<string, string>? Fields { get; set; }
    public Dictionary<string, string>? Metadata { get; set; }

    public void Set(string key, string value) =>
        (Metadata ??= new Dictionary<string, string>())[key] = value;
}

// ======================================================================
// MODEL CLIENT  (chat + embedding through your gateway; configured in Main)
//    Same request shape as your samples: JSON body, X-Caller-ID header, HTTP/1.1.
//    Nothing here is called unless a feature needs it (menu T, or Layer 5).
// ======================================================================
public sealed class ModelClient : IDisposable
{
    private readonly HttpClient _http;
    private readonly ModelSettings _settings;

    public ModelClient(ModelSettings settings)
    {
        _settings = settings;

        var handler = new HttpClientHandler();
        if (settings.TrustAnyCertificate)
            handler.ServerCertificateCustomValidationCallback = HttpClientHandler.DangerousAcceptAnyServerCertificateValidator;

        _http = new HttpClient(handler) { Timeout = TimeSpan.FromSeconds(settings.TimeoutSeconds) };
    }

    // Chat completion: system + user message in, the assistant text out.
    public async Task<string> ChatAsync(string system, string user, CancellationToken ct = default)
    {
        if (!_settings.ChatConfigured)
            throw new InvalidOperationException("The chat URL is not configured (Main() or RAG_CHAT_URL).");

        var payload = new
        {
            model = _settings.ChatModel,
            messages = new[]
            {
                new { role = "system", content = system },
                new { role = "user", content = user }
            },
            max_completion_tokens = _settings.MaxCompletionTokens
        };

        string body = await PostJsonAsync(_settings.ChatUrl, payload, ct);
        using JsonDocument document = JsonDocument.Parse(body);
        string? content = document.RootElement
            .GetProperty("choices")[0]
            .GetProperty("message")
            .GetProperty("content")
            .GetString();
        return content?.Trim() ?? "";
    }

    // Embedding: one text in, one vector out.
    public async Task<float[]> EmbedAsync(string input, CancellationToken ct = default)
    {
        if (!_settings.EmbeddingConfigured)
            throw new InvalidOperationException("The embedding URL is not configured (Main() or RAG_EMBEDDING_URL).");

        var payload = new { model = _settings.EmbeddingModel, input };

        string body = await PostJsonAsync(_settings.EmbeddingUrl, payload, ct);
        using JsonDocument document = JsonDocument.Parse(body);

        if (!document.RootElement.TryGetProperty("data", out JsonElement data) ||
            data.GetArrayLength() == 0 ||
            !data[0].TryGetProperty("embedding", out JsonElement embedding))
            throw new InvalidDataException("The embedding response does not contain data[0].embedding.");

        return embedding.EnumerateArray().Select(x => x.GetSingle()).ToArray();
    }

    // POST with a few retries for timeouts, HTTP 429 and HTTP 5xx.
    private async Task<string> PostJsonAsync(string url, object payload, CancellationToken ct)
    {
        string json = JsonSerializer.Serialize(payload);

        for (int attempt = 0; ; attempt++)
        {
            using var request = new HttpRequestMessage(HttpMethod.Post, url);
            request.Version = HttpVersion.Version11;
            request.VersionPolicy = HttpVersionPolicy.RequestVersionExact;
            request.Headers.TryAddWithoutValidation("X-Caller-ID", _settings.CallerId);
            request.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("application/json"));
            request.Content = new StringContent(json, Encoding.UTF8, "application/json");

            try
            {
                using HttpResponseMessage response = await _http.SendAsync(request, ct);
                string text = await response.Content.ReadAsStringAsync(ct);
                if (response.IsSuccessStatusCode) return text;

                int code = (int)response.StatusCode;
                bool retryable = code == 429 || code >= 500;
                if (!retryable || attempt >= _settings.MaxRetries)
                    throw new HttpRequestException($"HTTP {code}: {Short(text)}", null, response.StatusCode);
            }
            catch (TaskCanceledException) when (!ct.IsCancellationRequested)
            {
                if (attempt >= _settings.MaxRetries)
                    throw new TimeoutException($"The model request timed out after {_settings.TimeoutSeconds} seconds.");
            }
            catch (HttpRequestException ex) when (ex.StatusCode == null && attempt < _settings.MaxRetries)
            {
                // network error before any response: try again
            }

            await Task.Delay(TimeSpan.FromSeconds(Math.Pow(2, attempt)), ct);
        }
    }

    private static string Short(string text) => text.Length <= 300 ? text : text[..300] + "...";

    public void Dispose() => _http.Dispose();
}

// ======================================================================
// SETTINGS  (built in Main; ModelSettings is never written to any output file)
// ======================================================================
public sealed class AppSettings
{
    public ModelSettings Models { get; set; } = new();
    public ChunkSettings Chunking { get; set; } = new();
    public bool UseContextHeaders { get; set; }
    public int MaxContextHeaderCalls { get; set; } = 300;
    public bool SaveIntermediateFiles { get; set; } = true;
    public bool Verbose { get; set; }
}

public sealed class ModelSettings
{
    public string ChatUrl { get; set; } = "";
    public string ChatModel { get; set; } = "";
    public string EmbeddingUrl { get; set; } = "";
    public string EmbeddingModel { get; set; } = "";
    public string CallerId { get; set; } = "";
    public bool TrustAnyCertificate { get; set; }
    public int TimeoutSeconds { get; set; } = 120;
    public int MaxCompletionTokens { get; set; } = 4000;
    public int MaxRetries { get; set; } = 2;

    public bool ChatConfigured => IsHttpUrl(ChatUrl);
    public bool EmbeddingConfigured => IsHttpUrl(EmbeddingUrl);

    private static bool IsHttpUrl(string value) =>
        Uri.TryCreate(value, UriKind.Absolute, out Uri? uri) &&
        (uri.Scheme == Uri.UriSchemeHttp || uri.Scheme == Uri.UriSchemeHttps);
}

public sealed class ChunkSettings
{
    public int TargetWords { get; set; } = 300;
    public int MinWords { get; set; } = 60;
    public int MaxWords { get; set; } = 450;
    public int RecordsPerChunk { get; set; } = 10;

    public void Validate()
    {
        if (MinWords < 1 || TargetWords <= MinWords || MaxWords < TargetWords)
            throw new ArgumentException("Chunk sizes must satisfy 1 <= MinWords < TargetWords <= MaxWords.");
        if (RecordsPerChunk < 1)
            throw new ArgumentException("RecordsPerChunk must be at least 1.");
    }
}

// ======================================================================
// CHUNK OUTPUT MODEL  (this is what the .chunks.json file contains,
//     and what the embedding / index / database steps will read next)
// ======================================================================
public sealed record LayerTiming(string Layer, long Milliseconds, string Note);

public sealed class ChunkSet
{
    public string DocumentId { get; set; } = "";
    public string FileName { get; set; } = "";
    public string FileType { get; set; } = "";
    public DateTime CreatedAtUtc { get; set; }
    public ChunkSettings Settings { get; set; } = new();
    public ChunkStats Stats { get; set; } = new();
    public List<string> Warnings { get; set; } = new();
    public List<TextChunk> Chunks { get; set; } = new();
}

public sealed class ChunkStats
{
    public int ChunkCount { get; set; }
    public int TotalWords { get; set; }
    public int AverageWords { get; set; }
    public int SmallestChunkWords { get; set; }
    public int LargestChunkWords { get; set; }
    public int ChunksOverMaxWords { get; set; }
    public Dictionary<string, int> ByStrategy { get; set; } = new();
    public bool ContentCheckPassed { get; set; } = true;
    public int UncoveredBlocks { get; set; }
    public int ContextHeadersAdded { get; set; }
    public int ContextHeadersRejected { get; set; }
}

public sealed class TextChunk
{
    // identity
    public string ChunkId { get; set; } = "";
    public int Order { get; set; }
    public string DocumentId { get; set; } = "";
    public string FileName { get; set; } = "";
    public string FileType { get; set; } = "";

    // content
    public string Strategy { get; set; } = "";          // clause | paragraph | record | table | slide | code
    public string Text { get; set; } = "";              // the original text: show it, cite it
    public string EmbeddingText { get; set; } = "";     // document + section (+ context) + text: embed this
    public string? ContextHeader { get; set; }          // optional Layer 5 sentence
    public int WordCount { get; set; }

    // where it sits
    public List<string>? HeadingPath { get; set; }
    public int? PageStart { get; set; }
    public int? PageEnd { get; set; }
    public int? SlideNumber { get; set; }
    public string? SheetName { get; set; }
    public int? RowStart { get; set; }
    public int? RowEnd { get; set; }
    public int? LineStart { get; set; }
    public int? LineEnd { get; set; }
    public string? XmlPath { get; set; }

    // traceability and filters
    public List<string> SourceBlockIds { get; set; } = new();
    public List<RecordRef>? Records { get; set; }       // spreadsheet / XML / table rows with their field values
    public Dictionary<string, string>? Metadata { get; set; }

    public void Set(string key, string value) =>
        (Metadata ??= new Dictionary<string, string>())[key] = value;
}

public sealed class RecordRef
{
    public int? RowNumber { get; set; }
    public string? XmlPath { get; set; }
    public Dictionary<string, string>? Fields { get; set; }
}
