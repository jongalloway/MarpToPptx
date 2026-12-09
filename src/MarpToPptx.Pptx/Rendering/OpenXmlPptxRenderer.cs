using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Office2010.PowerPoint;
using DiagramForge;
using DiagramForge.Abstractions;
using MarpToPptx.Core.Authoring;
using MarpToPptx.Core.Layout;
using MarpToPptx.Core.Models;
using MarpToPptx.Core.Themes;
using DiagramForge.Models;
using System.Globalization;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using System.Xml.Linq;
using A = DocumentFormat.OpenXml.Drawing;
using Dgm = DocumentFormat.OpenXml.Drawing.Diagrams;
using IOPath = System.IO.Path;
using P = DocumentFormat.OpenXml.Presentation;

namespace MarpToPptx.Pptx.Rendering;

public sealed class OpenXmlPptxRenderer
{
    private const long SlideWidthEmu = 12192000L;
    private const long SlideHeightEmu = 6858000L;
    private const int LayoutScale = 12700;
    private const string DefaultTableStyleId = "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}";
    private const string SvgBlipExtensionUri = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}";
    private const double DiagramErrorLabelVerticalGap = 4;
    private const double DiagramErrorLabelHeight = 20;

    // Slide-level extLst metadata constants for the re-entrant update mode.
    private const string SlideMetadataExtUri = "urn:marptopptx:slide-metadata";
    private const string SlideMetadataNamespace = "urn:marptopptx:metadata";
    private const string SlideMetadataPrefix = "m2p";
    private const string SlideMetadataSchemaVersion = "2";

    private static readonly byte[] MediaPlaceholderImage = Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAusB9WnV9a4AAAAASUVORK5CYII=");
    private static readonly DiagramRenderer _diagramRenderer = new();

    private readonly LayoutEngine _layoutEngine = new();

    public void Render(SlideDeck deck, string outputPath, PptxRenderOptions? options = null)
    {
        options ??= new PptxRenderOptions();

        var outputDirectory = IOPath.GetDirectoryName(outputPath);
        if (!string.IsNullOrWhiteSpace(outputDirectory))
        {
            Directory.CreateDirectory(outputDirectory);
        }

        using var remoteAssets = options.AllowRemoteAssets
            ? new RemoteAssetResolver(options.RemoteAssetHandler)
            : null;

        var existingDeckPath = options.ExistingDeckPath;
        if (!string.IsNullOrWhiteSpace(existingDeckPath) && !File.Exists(existingDeckPath))
        {
            throw new FileNotFoundException("Existing deck file was not found.", existingDeckPath);
        }

        var isUpdateMode = !string.IsNullOrWhiteSpace(existingDeckPath);
        var slideMetadata = BuildRenderedSlideMetadata(deck, options.TemplatePath);

        if (isUpdateMode)
        {
            // Copy the existing deck to the output path if they differ, then update in place.
            if (!string.Equals(existingDeckPath, outputPath, StringComparison.OrdinalIgnoreCase))
            {
                File.Copy(existingDeckPath!, outputPath, overwrite: true);
            }

            using var document = PresentationDocument.Open(outputPath, isEditable: true);
            UpdateExistingPresentation(document, deck, slideMetadata, options, remoteAssets, outputPath);
        }
        else
        {
            using (var document = OpenPresentation(outputPath, options.TemplatePath))
            {
                var presentationPart = document.PresentationPart ?? document.AddPresentationPart();
                if (string.IsNullOrEmpty(options.TemplatePath))
                {
                    EnsureRelationshipId(document, presentationPart, "rId1");
                }
                var allLayouts = EnsurePresentationScaffold(presentationPart);
                var templateSlides = GetSlidesInPresentationOrder(presentationPart);

                // Pre-clone all template slide parts before ClearSlides runs.
                // In some SDK environments (e.g., DocumentFormat.OpenXml 3.x on .NET 10),
                // removing a slide's <p:sldId> XML reference automatically destroys the
                // SlidePart and ALL its sub-parts (images, layouts, etc.). By pre-cloning
                // each template slide into a new SlidePart first, we add an extra OPC
                // relationship from the pre-clone to every sub-part, keeping those sub-parts
                // alive even after the original SlidePart is destroyed.
                var preClonedTemplateSlides = templateSlides.Count > 0
                    ? templateSlides.Select(sp => PreCloneTemplateSlidePart(presentationPart, sp)).ToArray()
                    : [];

                var templateSelector = new SlideTemplateSelector(allLayouts, preClonedTemplateSlides);

                ClearSlides(presentationPart);

                var language = deck.Language ?? "en-US";
                var slideNumber = 1;
                var imageFocusedOrdinal = 0;
                foreach (var slideModel in deck.Slides)
                {
                    var slideKind = SlideTemplateSelector.Classify(slideModel);
                    var selectedLayout = templateSelector.SelectLayout(slideModel, slideKind, deck.DefaultContentLayout, imageFocusedOrdinal);
                    var sp = AddSlide(presentationPart, selectedLayout.LayoutPart, slideModel, slideMetadata[slideNumber - 1], deck.Theme, options.SourceDirectory ?? GetSourceDirectory(deck.SourcePath), remoteAssets, selectedLayout.UseTemplateStyle, slideNumber, language, selectedLayout.TemplateSlide, deck.DiagramTheme);
                    AppendSlideId(presentationPart, sp);
                    if (slideKind == SlideKind.ImageFocused)
                    {
                        imageFocusedOrdinal++;
                    }

                    slideNumber++;
                }

                DeleteSlideParts(presentationPart, templateSlides);
                // Remove pre-cloned orphaned slides. Shared sub-parts (images, layouts) are
                // preserved because they are also referenced by the rendered slide parts.
                DeleteSlideParts(presentationPart, preClonedTemplateSlides);

                EnsureDocumentProperties(document, deck, options.TemplatePath);
                presentationPart.Presentation!.Save();
            }
        }

        NormalizePackage(outputPath);
    }

    private static string? GetSourceDirectory(string? sourcePath)
        => string.IsNullOrWhiteSpace(sourcePath) ? null : IOPath.GetDirectoryName(sourcePath);

    private static IReadOnlyList<SlideLayoutPart> GetPresentationLayouts(PresentationPart presentationPart)
        => presentationPart.SlideMasterParts
            .SelectMany(static master => master.SlideLayoutParts)
            .ToArray();

    /// <summary>
    /// Reconciles an existing MarpToPptx-generated deck against a new Marp source.
    /// <list type="bullet">
    ///   <item>Managed slides (those with MarpToPptx <c>extLst</c> metadata) are updated in place when their content hash has changed, or kept as-is when unchanged.</item>
    ///   <item>Managed slides with no matching Marp slide (removed from source) are deleted.</item>
    ///   <item>Unmanaged slides (no MarpToPptx metadata) are preserved in their original positions.</item>
    ///   <item>New Marp slides are appended after the existing content.</item>
    /// </list>
    /// </summary>
    private void UpdateExistingPresentation(PresentationDocument document, SlideDeck deck, IReadOnlyList<SlideMetadata> slideMetadata, PptxRenderOptions options, RemoteAssetResolver? remoteAssets, string outputPath)
    {
        var presentationPart = document.PresentationPart ?? document.AddPresentationPart();
        EnsurePresentationScaffold(presentationPart);

        IReadOnlyList<SlideLayoutPart> allLayouts;
        SlidePart[] preClonedTemplateSlides;
        PresentationDocument? templateDocument = null;

        if (!string.IsNullOrWhiteSpace(options.TemplatePath) &&
            !string.Equals(options.TemplatePath, outputPath, StringComparison.OrdinalIgnoreCase))
        {
            templateDocument = PresentationDocument.Open(options.TemplatePath, false);
            var templatePresentationPart = templateDocument.PresentationPart
                ?? throw new InvalidOperationException("The template presentation is missing a presentation part.");
            allLayouts = GetPresentationLayouts(templatePresentationPart);
            if (allLayouts.Count == 0)
            {
                throw new InvalidOperationException("The template presentation does not contain any slide layouts.");
            }

            var templateSlides = GetSlidesInPresentationOrder(templatePresentationPart);
            preClonedTemplateSlides = templateSlides.Count > 0
                ? templateSlides.Select(sp => PreCloneTemplateSlidePart(presentationPart, sp)).ToArray()
                : [];
        }
        else
        {
            allLayouts = GetPresentationLayouts(presentationPart);
            preClonedTemplateSlides = [];
        }

        var language = deck.Language ?? "en-US";
        var sourceDirectory = options.SourceDirectory ?? GetSourceDirectory(deck.SourcePath);

        // Read existing slides and their MarpToPptx metadata.
        var existingSlides = GetSlidesInPresentationOrder(presentationPart);
        var existingMeta = existingSlides.Select(ReadSlideMetadata).ToArray();

        var templateSelector = new SlideTemplateSelector(allLayouts, preClonedTemplateSlides);

        var managedSlidesById = new Dictionary<string, (SlidePart Part, SlideMetadata Metadata)>(StringComparer.OrdinalIgnoreCase);
        var managedSlideOrder = new List<string>();
        var leadingUnmanagedSlides = new List<SlidePart>();
        var unmanagedSlidesAfterManaged = new Dictionary<string, List<SlidePart>>(StringComparer.OrdinalIgnoreCase);
        string? lastManagedSlideId = null;

        for (var i = 0; i < existingSlides.Count; i++)
        {
            var slidePart = existingSlides[i];
            var metadata = existingMeta[i];

            if (metadata is null)
            {
                if (lastManagedSlideId is null)
                {
                    leadingUnmanagedSlides.Add(slidePart);
                }
                else
                {
                    if (!unmanagedSlidesAfterManaged.TryGetValue(lastManagedSlideId, out var attachedSlides))
                    {
                        attachedSlides = [];
                        unmanagedSlidesAfterManaged[lastManagedSlideId] = attachedSlides;
                    }

                    attachedSlides.Add(slidePart);
                }

                continue;
            }

            if (!managedSlidesById.ContainsKey(metadata.SlideId))
            {
                managedSlidesById[metadata.SlideId] = (slidePart, metadata);
                managedSlideOrder.Add(metadata.SlideId);
            }

            lastManagedSlideId = metadata.SlideId;
        }

        var newSlideParts = new List<SlidePart>(leadingUnmanagedSlides);
        var consumedUnmanagedAnchors = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var imageFocusedOrdinal = 0;

        for (var i = 0; i < deck.Slides.Count; i++)
        {
            var marpSlide = deck.Slides[i];
            var metadata = slideMetadata[i];
            var slideKind = SlideTemplateSelector.Classify(marpSlide);

            SlidePart nextSlidePart;
            if (managedSlidesById.TryGetValue(metadata.SlideId, out var existingManaged))
            {
                if (existingManaged.Metadata.Hash == metadata.Hash)
                {
                    nextSlidePart = existingManaged.Part;
                }
                else
                {
                    var selectedLayout = templateSelector.SelectLayout(marpSlide, slideKind, deck.DefaultContentLayout, imageFocusedOrdinal);
                    nextSlidePart = AddSlide(presentationPart, selectedLayout.LayoutPart, marpSlide, metadata, deck.Theme, sourceDirectory, remoteAssets, selectedLayout.UseTemplateStyle, i + 1, language, selectedLayout.TemplateSlide, deck.DiagramTheme);
                }
            }
            else
            {
                var selectedLayout = templateSelector.SelectLayout(marpSlide, slideKind, deck.DefaultContentLayout, imageFocusedOrdinal);
                nextSlidePart = AddSlide(presentationPart, selectedLayout.LayoutPart, marpSlide, metadata, deck.Theme, sourceDirectory, remoteAssets, selectedLayout.UseTemplateStyle, i + 1, language, selectedLayout.TemplateSlide, deck.DiagramTheme);
            }

            newSlideParts.Add(nextSlidePart);

            if (slideKind == SlideKind.ImageFocused)
            {
                imageFocusedOrdinal++;
            }

            if (unmanagedSlidesAfterManaged.TryGetValue(metadata.SlideId, out var attachedSlides))
            {
                newSlideParts.AddRange(attachedSlides);
                consumedUnmanagedAnchors.Add(metadata.SlideId);
            }
        }

        foreach (var managedSlideId in managedSlideOrder)
        {
            if (!consumedUnmanagedAnchors.Contains(managedSlideId) &&
                unmanagedSlidesAfterManaged.TryGetValue(managedSlideId, out var attachedSlides))
            {
                newSlideParts.AddRange(attachedSlides);
            }
        }

        // Delete orphaned and replaced slide parts (including their sub-parts).
        // Compute the set of parts we want to KEEP, then delete everything else.
        // This is more robust than tracking individual parts to delete because it
        // accounts for any parts added by AddSlide that are not in newSlideParts.
        var partsToKeep = new HashSet<SlidePart>(newSlideParts, ReferenceEqualityComparer.Instance);
        foreach (var sp in presentationPart.SlideParts.ToArray())
        {
            if (!partsToKeep.Contains(sp))
            {
                presentationPart.DeletePart(sp);
            }
        }

        // Rebuild the slide ID list in the new order.
        var slideIdList = presentationPart.Presentation!.SlideIdList ??= new P.SlideIdList();
        foreach (var slideId in slideIdList.Elements<P.SlideId>().ToList())
        {
            slideId.Remove();
        }

        foreach (var sp in newSlideParts)
        {
            AppendSlideId(presentationPart, sp);
        }

        EnsureSlideMasterIdsMatchParts(presentationPart);
        EnsureDocumentProperties(document, deck, options.TemplatePath);
        presentationPart.Presentation!.Save();
        templateDocument?.Dispose();
    }

    /// <summary>
    /// Builds the slide metadata that MarpToPptx writes into each managed slide.
    /// </summary>
    private static SlideMetadata[] BuildRenderedSlideMetadata(SlideDeck deck, string? templatePath)
    {
        var deckId = SlideIdentityGenerator.ComputeDeckId(deck);
        var computedIdentities = SlideIdentityGenerator.BuildSlideIdentities(deck);
        var templateRef = string.IsNullOrWhiteSpace(templatePath) ? null : IOPath.GetFileName(templatePath);
        var generatorVersion = typeof(OpenXmlPptxRenderer).Assembly.GetName().Version?.ToString() ?? "0.0.0";
        var metadata = new SlideMetadata[deck.Slides.Count];

        for (var i = 0; i < deck.Slides.Count; i++)
        {
            var slide = deck.Slides[i];
            var identity = computedIdentities[i];

            var layoutRef = !string.IsNullOrWhiteSpace(slide.Style.Layout)
                ? slide.Style.Layout
                : SlideTemplateSelector.Classify(slide) == SlideKind.Content
                    ? deck.DefaultContentLayout
                    : null;

            metadata[i] = new SlideMetadata(
                SchemaVersion: SlideMetadataSchemaVersion,
                DeckId: deckId,
                SlideId: identity.SlideId,
                Title: identity.Title,
                Hash: identity.Hash,
                SourceSlide: identity.SourceSlide,
                GeneratorVersion: generatorVersion,
                LayoutRef: layoutRef,
                TemplateRef: templateRef);
        }

        return metadata;
    }

    /// <summary>
    /// Upserts MarpToPptx slide metadata into the slide's <c>p:extLst</c>.
    /// Only the MarpToPptx-owned <c>p:ext</c> entry is touched; unknown extension
    /// children are left untouched.
    /// </summary>
    private static void WriteSlideMetadata(P.Slide slide, SlideMetadata metadata)
    {
        var extLst = slide.GetFirstChild<P.ExtensionListWithModification>();
        if (extLst is null)
        {
            extLst = new P.ExtensionListWithModification();
            slide.AppendChild(extLst);
        }

        // Remove any pre-existing MarpToPptx extension so we do a clean upsert.
        var existingExt = extLst.Elements<P.Extension>()
            .FirstOrDefault(e => e.Uri?.Value == SlideMetadataExtUri);
        existingExt?.Remove();

        // Build inner XML using XElement so values are properly XML-escaped.
        var ns = XNamespace.Get(SlideMetadataNamespace);
        var metaXml = new XElement(
            ns + "meta",
            new XAttribute("version", metadata.SchemaVersion),
            new XAttribute(XNamespace.Xmlns + SlideMetadataPrefix, SlideMetadataNamespace),
            new XElement(ns + "deckId", metadata.DeckId),
            new XElement(ns + "slideId", metadata.SlideId),
            new XElement(ns + "title", metadata.Title),
            new XElement(ns + "hash", metadata.Hash),
            new XElement(ns + "sourceSlide", metadata.SourceSlide),
            new XElement(ns + "generatorVersion", metadata.GeneratorVersion),
            metadata.LayoutRef is null ? null : new XElement(ns + "layoutRef", metadata.LayoutRef),
            metadata.TemplateRef is null ? null : new XElement(ns + "templateRef", metadata.TemplateRef))
            .ToString(SaveOptions.DisableFormatting);

        var ext = new P.Extension { Uri = SlideMetadataExtUri };
        ext.InnerXml = metaXml;
        extLst.AppendChild(ext);
    }

    /// <summary>
    /// Reads MarpToPptx slide metadata from the slide's <c>p:extLst</c>.
    /// Returns <c>null</c> when the slide has no MarpToPptx metadata (unmanaged slide).
    /// Uses raw XML parsing to avoid OpenXML SDK type-mapping issues with custom extension elements.
    /// </summary>
    private static SlideMetadata? ReadSlideMetadata(SlidePart slidePart)
    {
        var slide = slidePart.Slide;
        if (slide is null)
        {
            return null;
        }

        // Parse the slide's outer XML with XDocument for robust, type-independent access.
        // The SDK's typed API may not reliably reflect custom extension content in
        // deserialized in-memory elements (e.g., GetFirstChild<P.ExtensionListWithModification>
        // may return null for slides that were serialized/deserialized through the SDK).
        try
        {
            XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
            XNamespace m2p = SlideMetadataNamespace;

            var slideDoc = XDocument.Parse(slide.OuterXml);
            var ext = slideDoc.Descendants(p + "ext")
                .FirstOrDefault(e => (string?)e.Attribute("uri") == SlideMetadataExtUri);

            if (ext is null)
            {
                return null;
            }

            var meta = ext.Descendants(m2p + "meta").FirstOrDefault();
            if (meta is null)
            {
                return null;
            }

            var slideId = meta.Element(m2p + "slideId")?.Value;
            if (string.IsNullOrEmpty(slideId))
            {
                return null;
            }

            var schemaVersion = meta.Attribute("version")?.Value ?? "1";
            var deckId = meta.Element(m2p + "deckId")?.Value ?? string.Empty;
            var title = meta.Element(m2p + "title")?.Value ?? string.Empty;
            var hash = meta.Element(m2p + "hash")?.Value ?? string.Empty;
            var sourceSlide = meta.Element(m2p + "sourceSlide")?.Value ?? string.Empty;
            var generatorVersion = meta.Element(m2p + "generatorVersion")?.Value ?? string.Empty;
            var layoutRef = meta.Element(m2p + "layoutRef")?.Value;
            var templateRef = meta.Element(m2p + "templateRef")?.Value;
            return new SlideMetadata(schemaVersion, deckId, slideId, title, hash, sourceSlide, generatorVersion, layoutRef, templateRef);
        }
        catch (System.Xml.XmlException)
        {
            // Malformed slide XML: treat as unmanaged.
            return null;
        }
    }

    private static PresentationDocument OpenPresentation(string outputPath, string? templatePath)
    {
        if (!string.IsNullOrWhiteSpace(templatePath))
        {
            File.Copy(templatePath, outputPath, overwrite: true);
            return PresentationDocument.Open(outputPath, true);
        }

        if (File.Exists(outputPath))
        {
            File.Delete(outputPath);
        }

        return PresentationDocument.Create(outputPath, DocumentFormat.OpenXml.PresentationDocumentType.Presentation);
    }

    private static IReadOnlyList<SlideLayoutPart> EnsurePresentationScaffold(PresentationPart presentationPart)
    {
        if (presentationPart.Presentation is null)
        {
            presentationPart.Presentation = new P.Presentation();
        }

        var existingLayouts = presentationPart.SlideMasterParts
            .SelectMany(master => master.SlideLayoutParts)
            .ToList();
        if (existingLayouts.Count > 0)
        {
            EnsurePresentationMetadataParts(presentationPart);
            presentationPart.Presentation.SlideIdList ??= new P.SlideIdList();
            presentationPart.Presentation.SlideSize ??= new P.SlideSize { Cx = (int)SlideWidthEmu, Cy = (int)SlideHeightEmu, Type = P.SlideSizeValues.Screen16x9 };
            presentationPart.Presentation.NotesSize ??= new P.NotesSize { Cx = 6858000, Cy = 9144000 };
            return existingLayouts;
        }

        var slideMasterPart = presentationPart.AddNewPart<SlideMasterPart>("rId1");
        var contentLayoutPart = slideMasterPart.AddNewPart<SlideLayoutPart>("rId1");
        contentLayoutPart.SlideLayout = new P.SlideLayout(
            new P.CommonSlideData(new P.ShapeTree(
                CreateRootGroupShapeProperties(),
                new P.GroupShapeProperties(new A.TransformGroup(
                    new A.Offset { X = 0L, Y = 0L },
                    new A.Extents { Cx = 0L, Cy = 0L },
                    new A.ChildOffset { X = 0L, Y = 0L },
                    new A.ChildExtents { Cx = 0L, Cy = 0L })),
                CreatePlaceholderShape(2U, "Title 1", P.PlaceholderValues.Title),
                CreatePlaceholderShape(
                    3U,
                    "Text Placeholder 2",
                    P.PlaceholderValues.Body,
                    1U,
                    new Rect(66, 144, 828, 343)))),
            new P.ColorMapOverride(new A.MasterColorMapping()))
        {
            Type = P.SlideLayoutValues.Text,
        };

        var slideLayoutPart = slideMasterPart.AddNewPart<SlideLayoutPart>("rId2");
        slideLayoutPart.SlideLayout = new P.SlideLayout(
            new P.CommonSlideData(new P.ShapeTree(
                CreateRootGroupShapeProperties(),
                new P.GroupShapeProperties(new A.TransformGroup(
                    new A.Offset { X = 0L, Y = 0L },
                    new A.Extents { Cx = 0L, Cy = 0L },
                    new A.ChildOffset { X = 0L, Y = 0L },
                    new A.ChildExtents { Cx = 0L, Cy = 0L })))),
            new P.ColorMapOverride(new A.MasterColorMapping()))
        {
            Type = P.SlideLayoutValues.Blank,
            Preserve = true,
        };

        slideMasterPart.SlideMaster = new P.SlideMaster(
            new P.CommonSlideData(new P.ShapeTree(
                CreateRootGroupShapeProperties(),
                new P.GroupShapeProperties(new A.TransformGroup(
                    new A.Offset { X = 0L, Y = 0L },
                    new A.Extents { Cx = 0L, Cy = 0L },
                    new A.ChildOffset { X = 0L, Y = 0L },
                    new A.ChildExtents { Cx = 0L, Cy = 0L })),
                CreatePlaceholderShape(2U, "Title Placeholder 1", P.PlaceholderValues.Title))),
            new P.ColorMap
            {
                Background1 = A.ColorSchemeIndexValues.Light1,
                Text1 = A.ColorSchemeIndexValues.Dark1,
                Background2 = A.ColorSchemeIndexValues.Light2,
                Text2 = A.ColorSchemeIndexValues.Dark2,
                Accent1 = A.ColorSchemeIndexValues.Accent1,
                Accent2 = A.ColorSchemeIndexValues.Accent2,
                Accent3 = A.ColorSchemeIndexValues.Accent3,
                Accent4 = A.ColorSchemeIndexValues.Accent4,
                Accent5 = A.ColorSchemeIndexValues.Accent5,
                Accent6 = A.ColorSchemeIndexValues.Accent6,
                Hyperlink = A.ColorSchemeIndexValues.Hyperlink,
                FollowedHyperlink = A.ColorSchemeIndexValues.FollowedHyperlink,
            },
            new P.SlideLayoutIdList(),
            new P.TextStyles(new P.TitleStyle(), new P.BodyStyle(), new P.OtherStyle()));

        var themePart = presentationPart.AddNewPart<ThemePart>("rId6");
        themePart.Theme = CreateTheme();
        slideMasterPart.AddPart(themePart, "rId3");
        contentLayoutPart.AddPart(slideMasterPart, "rId1");
        slideLayoutPart.AddPart(slideMasterPart, "rId1");

        var slideMasterRelId = presentationPart.GetIdOfPart(slideMasterPart);
        var contentLayoutRelId = slideMasterPart.GetIdOfPart(contentLayoutPart);
        var blankLayoutRelId = slideMasterPart.GetIdOfPart(slideLayoutPart);
        slideMasterPart.SlideMaster.SlideLayoutIdList!.Append(new P.SlideLayoutId { Id = 2147483649U, RelationshipId = contentLayoutRelId });
        slideMasterPart.SlideMaster.SlideLayoutIdList!.Append(new P.SlideLayoutId { Id = 2147483650U, RelationshipId = blankLayoutRelId });
        slideMasterPart.SlideMaster.Save();
        contentLayoutPart.SlideLayout.Save();
        slideLayoutPart.SlideLayout.Save();

        EnsurePresentationMetadataParts(presentationPart);

        presentationPart.Presentation.SlideMasterIdList = new P.SlideMasterIdList(new P.SlideMasterId { Id = 2147483648U, RelationshipId = slideMasterRelId });
        presentationPart.Presentation.SlideIdList = new P.SlideIdList();
        presentationPart.Presentation.SlideSize = new P.SlideSize { Cx = (int)SlideWidthEmu, Cy = (int)SlideHeightEmu, Type = P.SlideSizeValues.Screen16x9 };
        presentationPart.Presentation.NotesSize = new P.NotesSize { Cx = 6858000, Cy = 9144000 };
        presentationPart.Presentation.DefaultTextStyle = new P.DefaultTextStyle();
        presentationPart.Presentation.Save();
        return [contentLayoutPart, slideLayoutPart];
    }

    private static void EnsurePresentationMetadataParts(PresentationPart presentationPart)
    {
        ThemePart themePart;
        if (presentationPart.ThemePart is not null)
        {
            themePart = presentationPart.ThemePart;
            themePart.Theme ??= CreateTheme();
        }
        else
        {
            themePart = presentationPart.SlideMasterParts.FirstOrDefault()?.ThemePart is { } existingTheme
                ? presentationPart.AddPart(existingTheme, "rId6")
                : presentationPart.AddNewPart<ThemePart>("rId6");

            themePart.Theme ??= CreateTheme();
        }

        foreach (var slideMasterPart in presentationPart.SlideMasterParts)
        {
            if (slideMasterPart.ThemePart is null)
            {
                slideMasterPart.AddPart(themePart, "rId3");
            }

            slideMasterPart.SlideMaster?.Save();
        }

        var presentationPropertiesPart = presentationPart.PresentationPropertiesPart ?? presentationPart.AddNewPart<PresentationPropertiesPart>("rId4");
        if (presentationPropertiesPart.PresentationProperties is null)
        {
            presentationPropertiesPart.PresentationProperties = new P.PresentationProperties();
        }

        presentationPropertiesPart.PresentationProperties.Save();

        var viewPropertiesPart = presentationPart.ViewPropertiesPart ?? presentationPart.AddNewPart<ViewPropertiesPart>("rId5");
        WriteXmlPart(viewPropertiesPart, CreateViewPropertiesDocument());

        var tableStylesPart = presentationPart.TableStylesPart ?? presentationPart.AddNewPart<TableStylesPart>("rId7");
        if (tableStylesPart.TableStyleList is null)
        {
            tableStylesPart.TableStyleList = new A.TableStyleList { Default = DefaultTableStyleId };
        }

        tableStylesPart.TableStyleList.Save();
    }

    private static void EnsureSlideMasterIdsMatchParts(PresentationPart presentationPart)
    {
        var presentation = presentationPart.Presentation ?? throw new InvalidOperationException("The presentation part is missing a presentation document.");
        var slideMasterIdList = presentation.SlideMasterIdList ??= new P.SlideMasterIdList();

        var existingByRelId = slideMasterIdList.Elements<P.SlideMasterId>()
            .Select(static id => id.RelationshipId?.Value)
            .Where(static relId => !string.IsNullOrWhiteSpace(relId))
            .ToDictionary(static relId => relId!, StringComparer.Ordinal);

        var nextMasterId = slideMasterIdList.Elements<P.SlideMasterId>()
            .Select(static id => id.Id?.Value ?? 2147483647U)
            .DefaultIfEmpty(2147483647U)
            .Max() + 1U;

        var allReferencedSlideMasters = presentationPart.SlideParts
            .Select(static slidePart => slidePart.SlideLayoutPart?.SlideMasterPart)
            .Where(static master => master is not null)
            .Distinct()
            .Cast<SlideMasterPart>()
            .Concat(presentationPart.SlideMasterParts)
            .Distinct()
            .ToArray();

        foreach (var slideMasterPart in allReferencedSlideMasters)
        {
            var relId = presentationPart.Parts
                .FirstOrDefault(part => ReferenceEquals(part.OpenXmlPart, slideMasterPart))
                .RelationshipId;

            if (string.IsNullOrWhiteSpace(relId))
            {
                relId = GetNextRelationshipId(presentationPart);
                presentationPart.AddPart(slideMasterPart, relId);
            }

            if (existingByRelId.ContainsKey(relId))
            {
                continue;
            }

            slideMasterIdList.Append(new P.SlideMasterId
            {
                Id = nextMasterId++,
                RelationshipId = relId,
            });

            existingByRelId[relId] = relId;
        }
    }

    private static void EnsureDocumentProperties(PresentationDocument document, SlideDeck deck, string? templatePath)
    {
        var now = DateTime.UtcNow;
        var corePropertiesPart = document.CoreFilePropertiesPart ?? document.AddCoreFilePropertiesPart();
        if (string.IsNullOrEmpty(templatePath))
        {
            EnsureRelationshipId(document, corePropertiesPart, "rId2");
        }
        WriteXmlPart(corePropertiesPart, CreateCorePropertiesDocument(deck, now));

        var appPropertiesPart = document.ExtendedFilePropertiesPart ?? document.AddExtendedFilePropertiesPart();
        if (string.IsNullOrEmpty(templatePath))
        {
            EnsureRelationshipId(document, appPropertiesPart, "rId3");
        }
        WriteXmlPart(appPropertiesPart, CreateExtendedPropertiesDocument(deck));
    }

    private static void ClearSlides(PresentationPart presentationPart)
    {
        var slideIdList = presentationPart.Presentation?.SlideIdList;
        if (slideIdList is null)
        {
            presentationPart.Presentation!.SlideIdList = new P.SlideIdList();

            foreach (var slidePart in presentationPart.SlideParts.ToList())
            {
                presentationPart.DeletePart(slidePart);
            }

            return;
        }

        // For each slide ID, delete the underlying SlidePart (and its dependent parts)
        // before removing the slide ID entry to avoid leaving orphaned parts in the package.
        foreach (var slideId in slideIdList.Elements<P.SlideId>().ToList())
        {
            var relId = slideId.RelationshipId?.Value;
            if (!string.IsNullOrEmpty(relId))
            {
                if (presentationPart.TryGetPartById(relId, out var part) && part is SlidePart slidePart)
                {
                    presentationPart.DeletePart(slidePart);
                }
            }

            slideId.Remove();
        }
    }

    private SlidePart AddSlide(PresentationPart presentationPart, SlideLayoutPart slideLayoutPart, MarpToPptx.Core.Models.Slide slideModel, SlideMetadata metadata, ThemeDefinition theme, string? sourceDirectory, RemoteAssetResolver? remoteAssets, bool useTemplateStyle, int slideNumber, string language, TemplateSlideReference? templateSlide = null, string? globalDiagramTheme = null)
    {
        SlidePart slidePart;
        P.ShapeTree shapeTree;
        if (templateSlide is null)
        {
            slidePart = presentationPart.AddNewPart<SlidePart>(GetNextRelationshipId(presentationPart));
            slidePart.AddPart(slideLayoutPart, "rId1");

            shapeTree = new P.ShapeTree(
                CreateRootGroupShapeProperties(),
                new P.GroupShapeProperties(new A.TransformGroup(
                    new A.Offset { X = 0L, Y = 0L },
                    new A.Extents { Cx = 0L, Cy = 0L },
                    new A.ChildOffset { X = 0L, Y = 0L },
                    new A.ChildExtents { Cx = 0L, Cy = 0L })));

            var slide = new P.Slide(
                new P.CommonSlideData(shapeTree),
                new P.ColorMapOverride(new A.MasterColorMapping()));

            slidePart.Slide = slide;
        }
        else
        {
            slidePart = CloneTemplateSlidePart(presentationPart, templateSlide.SlidePart);
            slidePart.Slide!.CommonSlideData ??= new P.CommonSlideData();
            shapeTree = slidePart.Slide.CommonSlideData.ShapeTree ??= new P.ShapeTree(
                CreateRootGroupShapeProperties(),
                new P.GroupShapeProperties(new A.TransformGroup(
                    new A.Offset { X = 0L, Y = 0L },
                    new A.Extents { Cx = 0L, Cy = 0L },
                    new A.ChildOffset { X = 0L, Y = 0L },
                    new A.ChildExtents { Cx = 0L, Cy = 0L })));
        }
        // Resolve class variant: when the slide has a className, look up overrides.
        ClassVariant? classVariant = null;
        if (!useTemplateStyle && !string.IsNullOrWhiteSpace(slideModel.Style.ClassName))
        {
            theme.ClassVariants.TryGetValue(slideModel.Style.ClassName!, out classVariant);
        }

        var effectiveTheme = useTemplateStyle
            ? BuildTemplateAwareTheme(ThemeDefinition.Default, slideLayoutPart)
            : theme.ApplyClassVariant(classVariant);
        effectiveTheme = ApplySlideTextColor(effectiveTheme, slideModel.Style.Color, useTemplateStyle);
        var context = new SlideRenderContext(slidePart, shapeTree, sourceDirectory, effectiveTheme, remoteAssets, useTemplateStyle, language, globalDiagramTheme);

        AddBackground(slideModel.Style, context);

        if (templateSlide is not null &&
            TryRenderIntoTemplateSlideTextShapes(context, slideModel, effectiveTheme))
        {
            if (!useTemplateStyle)
            {
                AddHeaderFooterAndPageNumber(context, slideModel.Style, effectiveTheme.Body, slideNumber);
            }
            ApplyTransition(slidePart.Slide, slideModel.Style.Transition);
            WriteSlideMetadata(slidePart.Slide, metadata);
            slidePart.Slide.Save();
            if (!string.IsNullOrWhiteSpace(slideModel.Notes))
            {
                AddNotesSlide(presentationPart, slidePart, slideModel.NoteSpans, slideModel.Notes!, effectiveTheme, language);
            }
            return slidePart;
        }

        // Placeholder-based rendering: when a named layout matched, write text content
        // into slide-level placeholder shapes that inherit geometry and text styling
        // from the template layout. Non-text elements fall back to standalone shapes.
        // If the layout lacks a title or body placeholder, that portion degrades to
        // the standard standalone-shape path. See doc/template-authoring-guidelines.md.
        if (useTemplateStyle &&
            TryRenderIntoTemplatePlaceholders(context, slideLayoutPart, slideModel, effectiveTheme))
        {
            AddHeaderFooterAndPageNumber(context, slideModel.Style, effectiveTheme.Body, slideNumber);
            ApplyTransition(slidePart.Slide, slideModel.Style.Transition);
            WriteSlideMetadata(slidePart.Slide, metadata);
            slidePart.Slide.Save();
            if (!string.IsNullOrWhiteSpace(slideModel.Notes))
            {
                AddNotesSlide(presentationPart, slidePart, slideModel.NoteSpans, slideModel.Notes!, effectiveTheme, language);
            }
            return slidePart;
        }

        // Read placeholder bounds from the selected layout. When the title placeholder
        // carries an explicit transform, use it for the first top-level heading so that
        // the slide respects the template's intended title position. When there is
        // exactly one non-heading element, and a usable body placeholder rect is
        // available (see canUseBodyRect), place that single body element inside the
        // body placeholder; otherwise, fall back to LayoutEngine positioning.
        var titleRect = SlideTemplateSelector.GetTitlePlaceholderRect(slideLayoutPart);
        var bodyRect = SlideTemplateSelector.GetBodyPlaceholderRect(slideLayoutPart);
        var nonHeadingCount = slideModel.Elements.Count(e => e is not HeadingElement);
        var hasHeading = slideModel.Elements.OfType<HeadingElement>().Any();

        // Only use the body rect when the title rect is also known, so that the two
        // placeholder regions are coordinated and won't overlap each other. If there
        // is no heading on the slide at all, the body rect is safe to apply on its own.
        var canUseBodyRect = bodyRect is not null &&
            (titleRect is not null || !hasHeading);

        var firstElement = slideModel.Elements.FirstOrDefault();
        var bodyStyle = effectiveTheme.Body;
        if (slideModel.Style.FontSize is { } bodyFontSizeHundredths)
        {
            bodyStyle = bodyStyle with { FontSize = bodyFontSizeHundredths / 100.0 };
        }

        var layoutTheme = effectiveTheme with { Body = bodyStyle };
        var plan = _layoutEngine.LayoutSlide(slideModel, layoutTheme);
        var smartArtHint = slideModel.Style.SmartArtHint;
        var smartArtRendered = false;
        foreach (var placed in plan.Elements)
        {
            // Resolve the frame: prefer template placeholder rect when available.
            var frame = placed.Element is HeadingElement ph &&
                ph.Level == 1 && ReferenceEquals(ph, firstElement) &&
                titleRect is not null
                ? titleRect
                : canUseBodyRect && placed.Element is not HeadingElement && nonHeadingCount == 1
                    ? bodyRect!
                    : placed.Frame;

            switch (placed.Element)
            {
                case HeadingElement heading:
                    AddTextShape(context, frame, heading.Spans, ResolveHeadingStyle(effectiveTheme, heading.Level), effectiveTheme.InlineCode, isTitle: heading.Level == 1 && ReferenceEquals(heading, firstElement));
                    break;
                case ParagraphElement paragraph:
                    AddTextShape(context, frame, paragraph.Spans, bodyStyle, effectiveTheme.InlineCode);
                    break;
                case BlockquoteElement blockquote:
                    AddBlockquote(context, frame, blockquote, bodyStyle);
                    break;
                case BulletListElement list:
                    if (!string.IsNullOrEmpty(smartArtHint) && !smartArtRendered)
                    {
                        smartArtRendered = true;
                        AddSmartArt(context, frame, list, smartArtHint);
                    }
                    else
                    {
                        AddBulletList(context, frame, list, bodyStyle);
                    }
                    break;
                case ImageElement image:
                    var imageXAlign = image.Alignment switch
                    {
                        "left" => 0.0,
                        "right" => 1.0,
                        _ => 0.5,
                    };
                    AddImage(context, frame, image.Source, image.AltText, image.Caption,
                        xAlign: imageXAlign, explicitWidth: image.ExplicitWidth, explicitHeight: image.ExplicitHeight, sizePercent: image.SizePercent);
                    break;
                case VideoElement video:
                    AddVideo(context, frame, video.Source, video.AltText);
                    break;
                case AudioElement audio:
                    AddAudio(context, frame, audio.Source, audio.AltText);
                    break;
                case CodeBlockElement code:
                    AddCodeBlock(context, frame, code, effectiveTheme.Code);
                    break;
                case MermaidDiagramElement mermaid:
                    AddDiagram(context, frame, mermaid.Source, "mermaid", effectiveTheme, effectiveTheme.Code);
                    break;
                case DiagramElement diagram:
                    AddDiagram(context, frame, diagram.Source, "diagram", effectiveTheme, effectiveTheme.Code);
                    break;
                case TableElement table:
                    AddTable(context, frame, table, bodyStyle);
                    break;
                default:
                    TraceUnsupportedSlideElement(placed.Element);
                    break;
            }
        }

        AddHeaderFooterAndPageNumber(context, slideModel.Style, bodyStyle, slideNumber);

        ApplyTransition(slidePart.Slide, slideModel.Style.Transition);
        WriteSlideMetadata(slidePart.Slide, metadata);
        slidePart.Slide.Save();

        if (!string.IsNullOrWhiteSpace(slideModel.Notes))
        {
            AddNotesSlide(presentationPart, slidePart, slideModel.NoteSpans, slideModel.Notes!, effectiveTheme, language);
        }

        return slidePart;
    }

    private static TextStyle ResolveHeadingStyle(ThemeDefinition theme, int level)
        => theme.GetHeadingStyle(level);

    private static ThemeDefinition ApplySlideTextColor(ThemeDefinition theme, string? color, bool useTemplateStyle)
    {
        if (useTemplateStyle || string.IsNullOrWhiteSpace(color))
        {
            return theme;
        }

        var headings = theme.Headings.ToDictionary(
            static pair => pair.Key,
            pair => pair.Value with { Color = color });

        return theme with
        {
            TextColor = color,
            Body = theme.Body with { Color = color },
            Code = theme.Code with { Color = color },
            InlineCode = theme.InlineCode with { Color = color },
            Headings = headings,
        };
    }

    /// <summary>
    /// Builds a <see cref="ThemeDefinition"/> whose text colors are derived from the
    /// template's OOXML color scheme instead of the Marp defaults. This ensures that
    /// standalone/residual shapes (headings, paragraphs, bullets) rendered outside
    /// placeholders use colors that contrast with the template's background.
    ///
    /// Strategy: read <c>dk1</c> (dark text) and <c>lt1</c> (light text) from the
    /// slide master's theme. Determine the slide background luminance; if dark, use
    /// <c>lt1</c> as the text color, otherwise use <c>dk1</c>.
    /// </summary>
    private static ThemeDefinition BuildTemplateAwareTheme(ThemeDefinition baseTheme, SlideLayoutPart slideLayoutPart)
    {
        var colorScheme = slideLayoutPart.SlideMasterPart?.ThemePart?.Theme
            ?.ThemeElements?.ColorScheme;
        if (colorScheme is null)
        {
            return baseTheme;
        }

        // Extract dk1 and lt1 from the template's color scheme.
        var dk1Hex = GetColorSchemeHex(colorScheme.Dark1Color);
        var lt1Hex = GetColorSchemeHex(colorScheme.Light1Color);
        if (dk1Hex is null && lt1Hex is null)
        {
            return baseTheme;
        }

        // Determine background color: check slide layout, then master, then dk2 heuristic.
        var bgColor = GetLayoutOrMasterBackground(slideLayoutPart)
            ?? GetColorSchemeHex(colorScheme.Dark2Color)
            ?? "FFFFFF";

        // Pick appropriate text color based on background luminance.
        var bgNorm = NormalizeColor(bgColor);
        var bgLuminance = ComputeLuminance(bgNorm);

        // Dark background → use lt1 (light text); light background → use dk1 (dark text).
        var textColor = bgLuminance < 128
            ? (lt1Hex ?? "FFFFFF")
            : (dk1Hex ?? "1F2937");

        var textColorPrefixed = "#" + textColor;

        // Take the template's accent colour (accent1, falling back to accent2) into the
        // effective theme so that table header rows, code-block borders and diagram themes
        // use the template's visual identity instead of MarpToPptx's default teal.
        var accentHex = GetColorSchemeHex(colorScheme.Accent1Color)
            ?? GetColorSchemeHex(colorScheme.Accent2Color);

        var headings = baseTheme.Headings.ToDictionary(
            static pair => pair.Key,
            pair => pair.Value with { Color = textColorPrefixed });

        return baseTheme with
        {
            TextColor = textColorPrefixed,
            AccentColor = accentHex is null ? baseTheme.AccentColor : "#" + accentHex,
            Body = baseTheme.Body with { Color = textColorPrefixed },
            InlineCode = baseTheme.InlineCode with { Color = textColorPrefixed },
            Code = ScaleCodeStyleForTemplate(baseTheme.Code, slideLayoutPart),
            Headings = headings,
        };
    }

    /// <summary>
    /// Extracts the hex color value from a color scheme element (dk1, lt1, dk2, etc.).
    /// </summary>
    private static string? GetColorSchemeHex(DocumentFormat.OpenXml.Drawing.Color2Type? color2)
    {
        if (color2 is null) return null;
        return color2.RgbColorModelHex?.Val?.Value
            ?? color2.SystemColor?.LastColor?.Value;
    }

    /// <summary>
    /// Scales the code text style's font size relative to the template's body text
    /// default size. Code is typically ~75% of body text size, capped at
    /// <see cref="MaxCodeFontSize"/>. This ensures code blocks grow proportionally
    /// when the template uses large body text (e.g. 32pt body → 24pt code).
    /// </summary>
    private static TextStyle ScaleCodeStyleForTemplate(TextStyle baseCode, SlideLayoutPart slideLayoutPart)
    {
        // Read body lvl1 default size from the slide master's bodyStyle.
        var bodyStyle = slideLayoutPart.SlideMasterPart?.SlideMaster?.TextStyles?.BodyStyle;
        var bodyLvl1 = bodyStyle?.Elements<A.Level1ParagraphProperties>().FirstOrDefault();
        var bodyDefRPr = bodyLvl1?.GetFirstChild<A.DefaultRunProperties>();
        var bodySzAttr = bodyDefRPr?.FontSize?.Value;
        if (bodySzAttr is null or <= 0) return baseCode;
        if (baseCode.FontSize >= MaxCodeFontSize) return baseCode;

        var bodyFontSizePt = bodySzAttr.Value / 100.0; // hundredths to points
        var scaledCodeSize = Math.Round(bodyFontSizePt * 0.75, 1);
        var clampedSize = Math.Clamp(scaledCodeSize, baseCode.FontSize, MaxCodeFontSize);

        return clampedSize > baseCode.FontSize
            ? baseCode with { FontSize = clampedSize }
            : baseCode;
    }

    /// <summary>
    /// Reads the background fill color from the slide layout or its master.
    /// Returns the hex color (no '#') or null if no solid fill is found.
    /// </summary>
    private static string? GetLayoutOrMasterBackground(SlideLayoutPart slideLayoutPart)
    {
        // Check layout background.
        var layoutBgPr = slideLayoutPart.SlideLayout?.CommonSlideData?.Background?.BackgroundProperties;
        if (layoutBgPr is not null)
        {
            var hex = GetSolidFillHex(layoutBgPr, slideLayoutPart);
            if (hex is not null) return hex;
        }

        // Check master background.
        var masterBgPr = slideLayoutPart.SlideMasterPart?.SlideMaster?.CommonSlideData?.Background?.BackgroundProperties;
        if (masterBgPr is not null)
        {
            var hex = GetSolidFillHex(masterBgPr, slideLayoutPart);
            if (hex is not null) return hex;
        }

        return null;
    }

    /// <summary>
    /// Reads the hex color from a solid fill child element. Handles both direct
    /// <c>srgbClr</c> hex values and <c>schemeClr</c> references (resolved via the
    /// template's color scheme).
    /// </summary>
    private static string? GetSolidFillHex(DocumentFormat.OpenXml.OpenXmlElement parent, SlideLayoutPart slideLayoutPart)
    {
        var fill = parent.GetFirstChild<A.SolidFill>();
        if (fill is null) return null;

        var directHex = fill.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value;
        if (directHex is not null) return directHex;

        var schemeClr = fill.GetFirstChild<A.SchemeColor>()?.Val?.Value;
        if (schemeClr is { } sc) return ResolveSchemeColor(slideLayoutPart, sc);

        return null;
    }

    /// <summary>
    /// Returns a six-character hex color override (no '#') when the layout placeholder's
    /// default text color (<c>lstStyle</c> → <c>defRPr</c> → <c>solidFill</c>) would
    /// have poor contrast against the slide background. Returns <c>null</c> when the
    /// inherited color is readable or when no determination can be made.
    /// </summary>
    private static string? GetPlaceholderColorOverrideIfNeeded(SlideLayoutPart slideLayoutPart, TemplatePlaceholder? placeholder)
    {
        if (placeholder is null) return null;

        // Find the layout shape matching this placeholder.
        var shapeTree = slideLayoutPart.SlideLayout?.CommonSlideData?.ShapeTree;
        if (shapeTree is null) return null;

        P.Shape? layoutShape = null;
        foreach (var shape in shapeTree.Elements<P.Shape>())
        {
            var ph = shape.NonVisualShapeProperties?
                .ApplicationNonVisualDrawingProperties?
                .GetFirstChild<P.PlaceholderShape>();
            if (ph is null) continue;

            if (PlaceholderMatches(ph, placeholder))
            {
                layoutShape = shape;
                break;
            }
        }

        if (layoutShape is null) return null;

        // Read the lstStyle default text color.
        var lvl1pPr = layoutShape.TextBody?.ListStyle
            ?.Elements<A.Level1ParagraphProperties>().FirstOrDefault();
        var defRPr = lvl1pPr?.GetFirstChild<A.DefaultRunProperties>();
        var textHex = defRPr?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value;

        // If the lstStyle uses a scheme color reference, resolve it.
        if (textHex is null)
        {
            var schemeClr = defRPr?.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.SchemeColor>()?.Val?.Value;
            if (schemeClr is { } resolvedSchemeClr)
            {
                textHex = ResolveSchemeColor(slideLayoutPart, resolvedSchemeClr);
            }
        }

        if (textHex is null) return null;

        // Determine the background color.
        var bgHex = GetLayoutOrMasterBackground(slideLayoutPart);
        if (bgHex is null)
        {
            // If no explicit background, try dk2 as a dark-theme heuristic.
            var colorScheme = slideLayoutPart.SlideMasterPart?.ThemePart?.Theme
                ?.ThemeElements?.ColorScheme;
            bgHex = GetColorSchemeHex(colorScheme?.Dark2Color) ?? "FFFFFF";
        }

        // Check if the text color has sufficient contrast with the background.
        var bgNorm = NormalizeColor(bgHex);
        var txtNorm = NormalizeColor(textHex);
        var bgLum = ComputeLuminance(bgNorm);
        var txtLum = ComputeLuminance(txtNorm);
        var contrast = Math.Abs(bgLum - txtLum);

        // If contrast is too low (both dark or both light), return a better color.
        if (contrast >= 80) return null;  // Sufficient contrast, no override needed.

        // Pick lt1 (light text) for dark backgrounds, dk1 (dark text) for light backgrounds.
        var colorScheme2 = slideLayoutPart.SlideMasterPart?.ThemePart?.Theme
            ?.ThemeElements?.ColorScheme;
        return bgLum < 128
            ? NormalizeColor(GetColorSchemeHex(colorScheme2?.Light1Color) ?? "FFFFFF")
            : NormalizeColor(GetColorSchemeHex(colorScheme2?.Dark1Color) ?? "1F2937");
    }

    private static bool PlaceholderMatches(P.PlaceholderShape placeholderShape, TemplatePlaceholder placeholder)
    {
        if (placeholder.Type is { } type)
        {
            return placeholder.Index is null
                ? placeholderShape.Type?.Value == type
                : placeholderShape.Type?.Value == type && placeholderShape.Index?.Value == placeholder.Index;
        }

        return placeholder.Index is not null && placeholderShape.Index?.Value == placeholder.Index;
    }

    /// <summary>
    /// Resolves a scheme color name (e.g. <c>bg1</c>, <c>tx1</c>) to a hex color
    /// by looking up the template's color scheme.
    /// </summary>
    private static string? ResolveSchemeColor(SlideLayoutPart slideLayoutPart, A.SchemeColorValues schemeColor)
    {
        var colorScheme = slideLayoutPart.SlideMasterPart?.ThemePart?.Theme
            ?.ThemeElements?.ColorScheme;
        if (colorScheme is null) return null;

        DocumentFormat.OpenXml.Drawing.Color2Type? color2 = null;
        if (schemeColor == A.SchemeColorValues.Dark1 || schemeColor == A.SchemeColorValues.Text1)
            color2 = colorScheme.Dark1Color;
        else if (schemeColor == A.SchemeColorValues.Light1 || schemeColor == A.SchemeColorValues.Background1)
            color2 = colorScheme.Light1Color;
        else if (schemeColor == A.SchemeColorValues.Dark2 || schemeColor == A.SchemeColorValues.Text2)
            color2 = colorScheme.Dark2Color;
        else if (schemeColor == A.SchemeColorValues.Light2 || schemeColor == A.SchemeColorValues.Background2)
            color2 = colorScheme.Light2Color;
        else if (schemeColor == A.SchemeColorValues.Accent1)
            color2 = colorScheme.Accent1Color;
        else if (schemeColor == A.SchemeColorValues.Accent2)
            color2 = colorScheme.Accent2Color;
        else if (schemeColor == A.SchemeColorValues.Accent3)
            color2 = colorScheme.Accent3Color;
        else if (schemeColor == A.SchemeColorValues.Accent4)
            color2 = colorScheme.Accent4Color;
        else if (schemeColor == A.SchemeColorValues.Accent5)
            color2 = colorScheme.Accent5Color;
        else if (schemeColor == A.SchemeColorValues.Accent6)
            color2 = colorScheme.Accent6Color;

        return GetColorSchemeHex(color2);
    }

    private static double ComputeLuminance(string sixCharHex)
    {
        var r = int.Parse(sixCharHex[..2], NumberStyles.HexNumber, CultureInfo.InvariantCulture);
        var g = int.Parse(sixCharHex[2..4], NumberStyles.HexNumber, CultureInfo.InvariantCulture);
        var b = int.Parse(sixCharHex[4..6], NumberStyles.HexNumber, CultureInfo.InvariantCulture);
        return (0.299 * r) + (0.587 * g) + (0.114 * b);
    }

    /// <summary>
    /// Applies a <see cref="P.Transition"/> element to the slide based on the supplied
    /// <see cref="SlideTransition"/> model. Any existing transition on a cloned template
    /// slide is replaced. When <paramref name="transition"/> is <c>null</c>, any
    /// existing transition element is removed so that template-cloned transitions do
    /// not bleed onto slides that do not request one.
    /// </summary>
    private static void ApplyTransition(P.Slide slide, SlideTransition? transition)
    {
        // Remove any existing transition element (e.g. from a cloned template slide).
        var existingTransition = slide.Elements<P.Transition>().FirstOrDefault();
        existingTransition?.Remove();

        if (transition is null)
        {
            return;
        }

        var element = BuildTransitionElement(transition);

        // Schema order: p:cSld, p:clrMapOvr?, p:transition?, p:timing?
        // Insert after ColorMapOverride when present, else after CommonSlideData.
        var insertAfter = (OpenXmlElement?)slide.Elements<P.ColorMapOverride>().LastOrDefault()
                          ?? slide.Elements<P.CommonSlideData>().LastOrDefault();
        if (insertAfter is not null)
        {
            insertAfter.InsertAfterSelf(element);
        }
        else
        {
            slide.Append(element);
        }
    }

    /// <summary>
    /// Builds a <see cref="P.Transition"/> element for the given <see cref="SlideTransition"/>.
    /// Returns a transition element whose child encodes the transition type. For unknown
    /// transition type values the element is returned with no child element, which renders
    /// as a default PowerPoint transition.
    /// </summary>
    private static P.Transition BuildTransitionElement(SlideTransition transition)
    {
        var pt = new P.Transition();

        if (transition.DurationMs.HasValue)
        {
            // Map the requested millisecond duration to the compatible spd attribute bands.
            // spd is the Office2007-compatible duration attribute; the newer p14:dur extension
            // attribute is not recognised by the base OpenXml schema validator.
            pt.Speed = transition.DurationMs.Value switch
            {
                <= 300 => P.TransitionSpeedValues.Fast,
                <= 700 => P.TransitionSpeedValues.Medium,
                _ => P.TransitionSpeedValues.Slow,
            };
        }

        OpenXmlElement? child = transition.Type.ToLowerInvariant() switch
        {
            "fade" => new P.FadeTransition(),
            "cut" => new P.CutTransition(),
            "push" => ApplySlideDirection(new P.PushTransition(), transition.Direction),
            "wipe" => ApplySlideDirection(new P.WipeTransition(), transition.Direction),
            "cover" => ApplyCoverPullDirection(new P.CoverTransition(), transition.Direction),
            "pull" => ApplyCoverPullDirection(new P.PullTransition(), transition.Direction),
            "random-bar" => BuildRandomBarTransition(transition.Direction),
            // Morph requires an mc:AlternateContent wrapper with a p16:morph element.
            // Emit fade as a compatible fallback until the full AlternateContent path is implemented.
            "morph" => new P.FadeTransition(),
            _ => null,
        };

        if (child is not null)
        {
            pt.Append(child);
        }

        return pt;
    }

    private static P.PushTransition ApplySlideDirection(P.PushTransition element, string? direction)
    {
        if (direction is not null)
        {
            element.Direction = MapSlideDirection(direction);
        }

        return element;
    }

    private static P.WipeTransition ApplySlideDirection(P.WipeTransition element, string? direction)
    {
        if (direction is not null)
        {
            element.Direction = MapSlideDirection(direction);
        }

        return element;
    }

    private static P.TransitionSlideDirectionValues MapSlideDirection(string direction)
        => direction.ToLowerInvariant() switch
        {
            "right" => P.TransitionSlideDirectionValues.Right,
            "up" => P.TransitionSlideDirectionValues.Up,
            "down" => P.TransitionSlideDirectionValues.Down,
            _ => P.TransitionSlideDirectionValues.Left,
        };

    private static P.CoverTransition ApplyCoverPullDirection(P.CoverTransition element, string? direction)
    {
        if (direction is not null)
        {
            element.Direction = MapCoverPullDirection(direction);
        }

        return element;
    }

    private static P.PullTransition ApplyCoverPullDirection(P.PullTransition element, string? direction)
    {
        if (direction is not null)
        {
            element.Direction = MapCoverPullDirection(direction);
        }

        return element;
    }

    private static string MapCoverPullDirection(string direction)
        => direction.ToLowerInvariant() switch
        {
            "right" => "r",
            "up" => "u",
            "down" => "d",
            _ => "l",
        };

    private static P.RandomBarTransition BuildRandomBarTransition(string? direction)
    {
        var rb = new P.RandomBarTransition();
        if (direction is not null)
        {
            // Random-bar direction maps to orientation: "vertical"/"up"/"down" -> vert, everything else -> horz.
            rb.Direction = direction.ToLowerInvariant() is "vertical" or "up" or "down"
                ? P.DirectionValues.Vertical
                : P.DirectionValues.Horizontal;
        }

        return rb;
    }

    /// <summary>
    /// Attempts to render slide content into template placeholder shapes. Returns
    /// <c>true</c> when the placeholder path was taken (text content written into one
    /// or both of the layout's title/body placeholders). Returns <c>false</c> when the
    /// layout exposes neither a title-like nor a body-like placeholder, in which case
    /// the caller should fall back to the standalone-shape path unchanged.
    ///
    /// Content mapping:
    ///   - first heading (any level: #, ##, etc.) -> title placeholder (title | ctrTitle)
    ///   - remaining headings, paragraphs, bullet/numbered lists -> body placeholder
    ///     (body | subTitle), collapsed into a single shape with multiple paragraphs
    ///   - images, video, audio, code blocks, tables -> standalone positioned shapes
    ///
    /// Paragraphs emitted here deliberately omit font size, color, and font family so
    /// the template's layout+master text styles cascade; only inline run formatting
    /// (bold, italic, strike, hyperlink) and bullet level / nobullet are set.
    /// </summary>
    private bool TryRenderIntoTemplatePlaceholders(SlideRenderContext context, SlideLayoutPart slideLayoutPart, MarpToPptx.Core.Models.Slide slideModel, ThemeDefinition effectiveTheme)
    {
        var titlePlaceholder = SlideTemplateSelector.GetTitlePlaceholder(slideLayoutPart);
        var bodyPlaceholder = SlideTemplateSelector.GetBodyPlaceholder(slideLayoutPart);
        var picturePlaceholder = SlideTemplateSelector.GetPicturePlaceholder(slideLayoutPart);
        var bodyRect = SlideTemplateSelector.GetBodyPlaceholderRect(slideLayoutPart, bodyPlaceholder);
        if (titlePlaceholder is null && bodyPlaceholder is null && picturePlaceholder is null)
        {
            return false;
        }

        // Determine whether placeholder text colors need an explicit override.
        // Some templates define a dark default text color in their lstStyle (e.g. #0F0F0F)
        // even though the slide background is dark. When the inherited color would be
        // unreadable, compute a contrasting color from the template's color scheme.
        var titleColorOverride = GetPlaceholderColorOverrideIfNeeded(slideLayoutPart, titlePlaceholder);
        var bodyColorOverride = GetPlaceholderColorOverrideIfNeeded(slideLayoutPart, bodyPlaceholder);

        // Split elements into: optional title heading, body text, and non-text remainder.
        // The title placeholder receives the very first element when it is a heading of
        // any level. Level is intentionally ignored because a template-bound "Title and
        // Content" slide typically uses an H2 for its per-slide heading and still wants
        // it routed to the title placeholder.
        HeadingElement? titleHeading = null;
        var bodyTextElements = new List<ISlideElement>();
        var nonTextElements = new List<ISlideElement>();
        var smartArtHint = slideModel.Style.SmartArtHint;
        var firstBulletRouted = false;
        foreach (var element in slideModel.Elements)
        {
            if (titleHeading is null && titlePlaceholder is not null &&
                element is HeadingElement h &&
                bodyTextElements.Count == 0 && nonTextElements.Count == 0)
            {
                titleHeading = h;
                continue;
            }

            switch (element)
            {
                case BulletListElement when !string.IsNullOrEmpty(smartArtHint) && !firstBulletRouted:
                    firstBulletRouted = true;
                    nonTextElements.Add(element);
                    break;
                case HeadingElement or ParagraphElement or BlockquoteElement or BulletListElement:
                    bodyTextElements.Add(element);
                    break;
                default:
                    nonTextElements.Add(element);
                    break;
            }
        }

        // Title placeholder shape.
        if (titleHeading is not null)
        {
            var titleParagraphs = SplitSpansIntoParagraphs(titleHeading.Spans)
                .Select(group => CreateTemplateParagraphFromSpans(group, context.SlidePart, level: null, ordered: false, forceBold: false, context.Language, colorOverride: titleColorOverride))
                .ToArray();
            context.ShapeTree.Append(CreateSlidePlaceholderShape(
                context.NextShapeId(),
                "Title",
                titlePlaceholder!,
                titleParagraphs));
        }

        // Body placeholder shape: collapse all body-text elements into one shape.
        // Non-text elements (images, code blocks, tables, etc.) are handled below via
        // the standalone residual path regardless of whether body text is present here.
        if (bodyPlaceholder is not null && bodyTextElements.Count > 0)
        {
            var bodyFontSizeOverride = slideModel.Style.FontSize;
            var bodyParagraphs = new List<A.Paragraph>();
            foreach (var element in bodyTextElements)
            {
                switch (element)
                {
                    case HeadingElement heading:
                        foreach (var group in SplitSpansIntoParagraphs(heading.Spans))
                        {
                            bodyParagraphs.Add(CreateTemplateParagraphFromSpans(group, context.SlidePart, level: null, ordered: false, forceBold: true, context.Language, fontSizeOverride: bodyFontSizeOverride, colorOverride: bodyColorOverride));
                        }
                        break;
                    case ParagraphElement paragraph:
                        foreach (var group in SplitSpansIntoParagraphs(paragraph.Spans))
                        {
                            bodyParagraphs.Add(CreateTemplateParagraphFromSpans(group, context.SlidePart, level: null, ordered: false, forceBold: false, context.Language, fontSizeOverride: bodyFontSizeOverride, colorOverride: bodyColorOverride));
                        }
                        break;
                    case BlockquoteElement blockquote:
                        foreach (var group in SplitSpansIntoParagraphs(blockquote.Spans))
                        {
                            bodyParagraphs.Add(CreateTemplateParagraphFromSpans(group, context.SlidePart, level: null, ordered: false, forceBold: false, context.Language, fontSizeOverride: bodyFontSizeOverride, colorOverride: bodyColorOverride, forceItalic: true));
                        }
                        break;
                    case BulletListElement list:
                        var orderNumber = 1;
                        foreach (var item in list.Items)
                        {
                            bodyParagraphs.Add(CreateTemplateParagraphFromSpans(item.Spans, context.SlidePart, level: item.Depth, list.Ordered, forceBold: false, context.Language, orderNumber, fontSizeOverride: bodyFontSizeOverride, colorOverride: bodyColorOverride));
                            orderNumber++;
                        }
                        break;
                }
            }

            context.ShapeTree.Append(CreateSlidePlaceholderShape(
                context.NextShapeId(),
                "Content Placeholder",
                bodyPlaceholder,
                bodyParagraphs,
                normAutofit: true,
                shrinkToFit: slideModel.Style.ShrinkToFit,
                fontSizeHundredths: slideModel.Style.FontSize));
        }
        else if (bodyPlaceholder is null && bodyTextElements.Count > 0)
        {
            // Layout has no body placeholder (e.g. Title Only): route body text into the
            // standalone residual path so content is not silently dropped.
            nonTextElements.InsertRange(0, bodyTextElements);
        }

        // Picture placeholder: route the first ImageElement into the layout-defined picture
        // slot so the image inherits the placeholder's geometry and cropping behavior.
        // Remaining non-text elements fall through to the standalone residual path below.
        ImageElement? picturePlaceholderImage = null;
        if (picturePlaceholder is not null)
        {
            var firstImageIndex = nonTextElements.FindIndex(e => e is ImageElement);
            if (firstImageIndex >= 0)
            {
                picturePlaceholderImage = (ImageElement)nonTextElements[firstImageIndex];
                nonTextElements.RemoveAt(firstImageIndex);
            }
        }

        if (picturePlaceholderImage is not null)
        {
            AddImageIntoPicturePlaceholder(context, picturePlaceholderImage, picturePlaceholder!, slideLayoutPart);
        }

        // Non-text elements (and any body text rerouted above when no body placeholder
        // exists): render as standalone shapes using the layout engine for positioning.
        //
        // For Title Only layouts (title placeholder present, no body placeholder),
        // constrain residual content to start below the effective title region so that
        // body content cannot overlap the title area. GetTitlePlaceholderRect checks the
        // layout first and falls back to the slide master when no explicit transform exists
        // on the layout.
        if (nonTextElements.Count > 0)
        {
            var residualSlide = new MarpToPptx.Core.Models.Slide { Style = slideModel.Style };
            residualSlide.Elements.AddRange(nonTextElements);

            // Fast path: when the sole residual element is a table and a body placeholder
            // rect is available, render it directly into the body area — skipping the
            // layout engine intermediary. This gives exact body-area sizing and lets the
            // table fill the placeholder rect. The template's accent1 color overrides the
            // Marp-theme accent so the header row matches the template's visual identity.
            // The list pattern `[TableElement singleTable]` matches a collection that
            // contains exactly one element AND that element must be of type TableElement
            // (pattern matching list pattern syntax, not a C# 12 collection expression).
            if (bodyRect is not null && nonTextElements is [TableElement singleTable])
            {
                var templateAccent = GetTemplateAccent1Color(slideLayoutPart);
                AddTable(context, bodyRect, singleTable, effectiveTheme.Body, templateAccent);
            }
            else
            {
                LayoutOptions? titleOnlyOptions = null;
                if (bodyRect is null && titleHeading is not null)
                {
                    var titleRect = SlideTemplateSelector.GetTitlePlaceholderRect(slideLayoutPart);
                    if (titleRect is not null)
                    {
                        const double titleBodySpacer = 20.0;
                        titleOnlyOptions = LayoutOptions.Default with
                        {
                            ContentTopY = titleRect.Y + titleRect.Height + titleBodySpacer,
                        };
                    }
                }

                var residualTheme = bodyRect is null
                    ? effectiveTheme
                    : ScaleThemeForTemplateBody(effectiveTheme, residualSlide, bodyRect);
                if (slideModel.Style.FontSize is { } residualFontSizeHundredths)
                {
                    residualTheme = residualTheme with
                    {
                        Body = residualTheme.Body with { FontSize = residualFontSizeHundredths / 100.0 },
                    };
                }
                var layoutOptions = bodyRect is not null
                    ? CreateBodyRectLayoutOptions(residualTheme, bodyRect)
                    : titleOnlyOptions;
                var plan = _layoutEngine.LayoutSlide(residualSlide, residualTheme, layoutOptions);
                var contentRect = GetContentRect(residualTheme, layoutOptions);
                var bodyStyle = residualTheme.Body;
                var residualSmartArtHint = slideModel.Style.SmartArtHint;
                var residualSmartArtRendered = false;
                foreach (var placed in plan.Elements)
                {
                    var frame = bodyRect is null
                        ? placed.Frame
                        : TranslateRect(placed.Frame, bodyRect.X - contentRect.X, bodyRect.Y - contentRect.Y);

                    switch (placed.Element)
                    {
                        case HeadingElement heading:
                            AddTextShape(context, frame, heading.Spans, ResolveHeadingStyle(residualTheme, heading.Level), residualTheme.InlineCode);
                            break;
                        case ParagraphElement paragraph:
                            AddTextShape(context, frame, paragraph.Spans, bodyStyle, residualTheme.InlineCode);
                            break;
                        case BlockquoteElement blockquote:
                            AddBlockquote(context, frame, blockquote, bodyStyle);
                            break;
                        case BulletListElement list:
                            if (!string.IsNullOrEmpty(residualSmartArtHint) && !residualSmartArtRendered)
                            {
                                residualSmartArtRendered = true;
                                AddSmartArt(context, frame, list, residualSmartArtHint);
                            }
                            else
                            {
                                AddBulletList(context, frame, list, bodyStyle);
                            }
                            break;
                        case ImageElement image:
                            var residualXAlign = image.Alignment switch
                            {
                                "left" => 0.0,
                                "right" => 1.0,
                                _ => 0.5,
                            };
                            AddImage(context, frame, image.Source, image.AltText, image.Caption,
                                xAlign: residualXAlign, explicitWidth: image.ExplicitWidth, explicitHeight: image.ExplicitHeight, sizePercent: image.SizePercent);
                            break;
                        case VideoElement video:
                            AddVideo(context, frame, video.Source, video.AltText);
                            break;
                        case AudioElement audio:
                            AddAudio(context, frame, audio.Source, audio.AltText);
                            break;
                        case CodeBlockElement code:
                            AddCodeBlock(context, frame, code, residualTheme.Code);
                            break;
                        case MermaidDiagramElement mermaid:
                            AddDiagram(context, frame, mermaid.Source, "mermaid", residualTheme, residualTheme.Code);
                            break;
                        case DiagramElement diagram:
                            AddDiagram(context, frame, diagram.Source, "diagram", residualTheme, residualTheme.Code);
                            break;
                        case TableElement table:
                            AddTable(context, frame, table, bodyStyle);
                            break;
                        default:
                            TraceUnsupportedSlideElement(placed.Element);
                            break;
                    }
                }
            }
        }

        return true;
    }

    /// <summary>
    /// Returns the hex accent1 color string from the slide master's theme, or
    /// <c>null</c> if none is accessible. Used to apply the template's visual identity
    /// to table header rows when rendering in template mode.
    /// </summary>
    private static string? GetTemplateAccent1Color(SlideLayoutPart slideLayoutPart)
    {
        var colorScheme = slideLayoutPart.SlideMasterPart?.ThemePart?.Theme
            ?.ThemeElements?.ColorScheme;
        if (colorScheme?.Accent1Color is not { } accent1)
        {
            return null;
        }

        return accent1.RgbColorModelHex?.Val?.Value
            ?? accent1.SystemColor?.LastColor?.Value;
    }

    private static Rect GetContentRect(ThemeDefinition theme, LayoutOptions? options = null)
    {
        options ??= LayoutOptions.Default;

        return new(
            theme.SlidePadding.Left,
            theme.SlidePadding.Top,
            options.SlideWidth - theme.SlidePadding.Left - theme.SlidePadding.Right,
            options.SlideHeight - theme.SlidePadding.Top - theme.SlidePadding.Bottom);
    }

    private static LayoutOptions CreateBodyRectLayoutOptions(ThemeDefinition theme, Rect bodyRect)
        => new(
            bodyRect.Width + theme.SlidePadding.Left + theme.SlidePadding.Right,
            bodyRect.Height + theme.SlidePadding.Top + theme.SlidePadding.Bottom);

    private ThemeDefinition ScaleThemeForTemplateBody(ThemeDefinition theme, MarpToPptx.Core.Models.Slide residualSlide, Rect bodyRect)
    {
        var layoutOptions = CreateBodyRectLayoutOptions(theme, bodyRect);
        var sourceRect = GetContentRect(theme, layoutOptions);
        if (sourceRect.Width <= 0 || sourceRect.Height <= 0)
        {
            return theme;
        }

        var scale = 1.0;

        for (var iteration = 0; iteration < 3; iteration++)
        {
            var candidateTheme = ScaleTheme(theme, scale);
            var plan = _layoutEngine.LayoutSlide(residualSlide, candidateTheme, layoutOptions);
            var maxBottom = plan.Elements.Count == 0
                ? sourceRect.Y
                : plan.Elements.Max(static element => element.Frame.Y + element.Frame.Height);
            var contentHeight = Math.Max(0, maxBottom - sourceRect.Y);
            if (contentHeight <= sourceRect.Height * 1.01)
            {
                return candidateTheme;
            }

            var fitRatio = sourceRect.Height / contentHeight;
            scale = Math.Clamp(scale * fitRatio * 0.98, 0.45, 1.0);
        }

        if (scale >= 0.995)
        {
            return theme;
        }

        return ScaleTheme(theme, scale);
    }

    private static ThemeDefinition ScaleTheme(ThemeDefinition theme, double scale)
        => theme with
        {
            Body = ScaleTextStyle(theme.Body, scale),
            Code = ScaleTextStyle(theme.Code, scale),
            InlineCode = ScaleTextStyle(theme.InlineCode, scale),
            Headings = theme.Headings.ToDictionary(
                static pair => pair.Key,
                pair => ScaleTextStyle(pair.Value, scale)),
        };

    private static TextStyle ScaleTextStyle(TextStyle style, double scale)
        => style with { FontSize = Math.Round(style.FontSize * scale, 2) };

    private static Rect TranslateRect(Rect frame, double deltaX, double deltaY)
        => new(frame.X + deltaX, frame.Y + deltaY, frame.Width, frame.Height);

    /// <summary>
    /// Reuses a real template slide as the slide base, preserving authored artwork and
    /// replacing the existing text boxes with slide content.
    /// </summary>
    private bool TryRenderIntoTemplateSlideTextShapes(SlideRenderContext context, MarpToPptx.Core.Models.Slide slideModel, ThemeDefinition effectiveTheme)
    {
        var textShapes = GetTemplateSlideTextShapes(context.ShapeTree);
        if (textShapes.Count == 0)
        {
            return false;
        }

        var titleShape = SelectTemplateSlideTitleShape(textShapes);
        var bodyShapes = textShapes
            .Where(candidate => !ReferenceEquals(candidate.Shape, titleShape?.Shape))
            .OrderBy(candidate => candidate.Y)
            .ThenBy(candidate => candidate.X)
            .ToArray();

        HeadingElement? titleHeading = null;
        var bodyTextElements = new List<ISlideElement>();
        var nonTextElements = new List<ISlideElement>();
        var tsSmartArtHint = slideModel.Style.SmartArtHint;
        var tsFirstBulletRouted = false;
        foreach (var element in slideModel.Elements)
        {
            if (titleHeading is null && titleShape is not null &&
                element is HeadingElement heading &&
                bodyTextElements.Count == 0 && nonTextElements.Count == 0)
            {
                titleHeading = heading;
                continue;
            }

            switch (element)
            {
                case BulletListElement when !string.IsNullOrEmpty(tsSmartArtHint) && !tsFirstBulletRouted:
                    tsFirstBulletRouted = true;
                    nonTextElements.Add(element);
                    break;
                case HeadingElement or ParagraphElement or BlockquoteElement or BulletListElement:
                    bodyTextElements.Add(element);
                    break;
                default:
                    nonTextElements.Add(element);
                    break;
            }
        }

        if (titleShape is not null)
        {
            var titleParagraphs = titleHeading is null
                ? []
                : SplitSpansIntoParagraphs(titleHeading.Spans)
                    .Select(group => new TemplateTextParagraph(group, ForceBold: false))
                    .ToArray();
            ReplaceTemplateSlideTextShape(titleShape.Shape, titleParagraphs, context.SlidePart, context.Language);
        }
        else if (titleHeading is not null)
        {
            bodyTextElements.Insert(0, titleHeading);
        }

        if (bodyShapes.Length > 0)
        {
            var bodyAssignments = AssignElementsToTemplateSlideTextShapes(bodyTextElements, bodyShapes.Length);
            for (var index = 0; index < bodyShapes.Length; index++)
            {
                ReplaceTemplateSlideTextShape(
                    bodyShapes[index].Shape,
                    BuildTemplateSlideParagraphs(bodyAssignments[index]),
                    context.SlidePart,
                    context.Language);
            }
        }
        else if (bodyTextElements.Count > 0)
        {
            nonTextElements.InsertRange(0, bodyTextElements);
        }

        if (nonTextElements.Count > 0)
        {
            var residualSlide = new MarpToPptx.Core.Models.Slide { Style = slideModel.Style };
            residualSlide.Elements.AddRange(nonTextElements);
            var plan = _layoutEngine.LayoutSlide(residualSlide, effectiveTheme);
            var bodyStyle = effectiveTheme.Body;
            var tsResidualSmartArtRendered = false;
            foreach (var placed in plan.Elements)
            {
                switch (placed.Element)
                {
                    case HeadingElement heading:
                        AddTextShape(context, placed.Frame, heading.Spans, ResolveHeadingStyle(effectiveTheme, heading.Level), effectiveTheme.InlineCode);
                        break;
                    case ParagraphElement paragraph:
                        AddTextShape(context, placed.Frame, paragraph.Spans, bodyStyle, effectiveTheme.InlineCode);
                        break;
                    case BlockquoteElement blockquote:
                        AddBlockquote(context, placed.Frame, blockquote, bodyStyle);
                        break;
                    case BulletListElement list:
                        if (!string.IsNullOrEmpty(tsSmartArtHint) && !tsResidualSmartArtRendered)
                        {
                            tsResidualSmartArtRendered = true;
                            AddSmartArt(context, placed.Frame, list, tsSmartArtHint);
                        }
                        else
                        {
                            AddBulletList(context, placed.Frame, list, bodyStyle);
                        }
                        break;
                    case ImageElement image:
                        AddImage(context, placed.Frame, image.Source, image.AltText, image.Caption,
                            explicitWidth: image.ExplicitWidth, explicitHeight: image.ExplicitHeight, sizePercent: image.SizePercent);
                        break;
                    case VideoElement video:
                        AddVideo(context, placed.Frame, video.Source, video.AltText);
                        break;
                    case AudioElement audio:
                        AddAudio(context, placed.Frame, audio.Source, audio.AltText);
                        break;
                    case CodeBlockElement code:
                        AddCodeBlock(context, placed.Frame, code, effectiveTheme.Code);
                        break;
                    case MermaidDiagramElement mermaid:
                        AddDiagram(context, placed.Frame, mermaid.Source, "mermaid", effectiveTheme, effectiveTheme.Code);
                        break;
                    case DiagramElement diagram:
                        AddDiagram(context, placed.Frame, diagram.Source, "diagram", effectiveTheme, effectiveTheme.Code);
                        break;
                    case TableElement table:
                        AddTable(context, placed.Frame, table, bodyStyle);
                        break;
                    default:
                        TraceUnsupportedSlideElement(placed.Element);
                        break;
                }
            }
        }

        return true;
    }

    /// <summary>
    /// Creates a slide-level placeholder shape that inherits geometry and text styling
    /// from the matching layout/master placeholder. The shape carries an empty
    /// <c>&lt;p:spPr/&gt;</c> (no transform) and a text body with the supplied paragraphs.
    /// </summary>
    private static P.Shape CreateSlidePlaceholderShape(uint shapeId, string name, TemplatePlaceholder placeholder, IEnumerable<A.Paragraph> paragraphs, bool normAutofit = false, string? shrinkToFit = null, int? fontSizeHundredths = null)
    {
        // Echo the layout placeholder's identity exactly. For typeless content
        // placeholders (<p:ph idx="..."/> on obj layouts such as "Title and Content"),
        // the slide-level ph must ALSO omit the type attribute or PowerPoint may
        // not resolve the inheritance chain.
        var ph = new P.PlaceholderShape();
        if (placeholder.Type is { } phType)
        {
            ph.Type = phType;
        }
        if (placeholder.Index is { } idx)
        {
            ph.Index = idx;
        }

        // Determine the effective normAutofit behavior.
        // When normAutofit is not requested (e.g. title placeholder), preserve the empty
        // <a:bodyPr/> and do not emit any autofit child.
        // When normAutofit is requested (body placeholder), honour the shrinkToFit directive:
        //   null or "true"   → <a:normAutofit/> (default PowerPoint shrink behavior)
        //   "false"          → <a:noAutofit/> (explicitly disable inherited auto-shrink)
        //   size (e.g. "14pt") → <a:normAutofit fontScale="…"/> with a minimum size floor
        A.BodyProperties bodyProperties;
        if (!normAutofit)
        {
            bodyProperties = new A.BodyProperties();
        }
        else if (string.Equals(shrinkToFit, "false", StringComparison.OrdinalIgnoreCase))
        {
            bodyProperties = new A.BodyProperties(new A.NoAutoFit());
        }
        else if (shrinkToFit is not null && !string.Equals(shrinkToFit, "true", StringComparison.OrdinalIgnoreCase))
        {
            // Size floor: parse and compute fontScale relative to the effective body font size.
            // fontScale is expressed in 1/1000ths of a percent; 100000 = 100%.
            // Spec range: 1000–100000.
            var minSizeHundredths = MarpToPptx.Core.Parsing.MarpDirectiveParser.ParseFontSizeDirective(shrinkToFit);
            if (minSizeHundredths is { } minSize)
            {
                // Reference size: slide FontSize override if set and positive, otherwise 18pt (1800 hundredths).
                // Guard against zero/negative values to avoid divide-by-zero or negative scaling.
                const int defaultBodyFontSizeHundredths = 1800;
                var reference = fontSizeHundredths ?? defaultBodyFontSizeHundredths;
                if (reference <= 0)
                {
                    reference = defaultBodyFontSizeHundredths;
                }
                var fontScale = (int)Math.Round((double)minSize / reference * 100000);
                fontScale = Math.Clamp(fontScale, 1000, 100000);
                bodyProperties = new A.BodyProperties(new A.NormalAutoFit { FontScale = fontScale });
            }
            else
            {
                // Unrecognised size value: fall back to unrestricted normAutofit.
                bodyProperties = new A.BodyProperties(new A.NormalAutoFit());
            }
        }
        else
        {
            // null or "true": emit <a:normAutofit/> so PowerPoint shrinks text proportionally
            // when content overflows the placeholder bounds.
            bodyProperties = new A.BodyProperties(new A.NormalAutoFit());
        }

        var textBody = new P.TextBody(bodyProperties, new A.ListStyle());
        foreach (var paragraph in paragraphs)
        {
            textBody.Append(paragraph.CloneNode(true));
        }

        return new P.Shape(
            new P.NonVisualShapeProperties(
                new P.NonVisualDrawingProperties { Id = shapeId, Name = name },
                new P.NonVisualShapeDrawingProperties(new A.ShapeLocks { NoGrouping = true }),
                new P.ApplicationNonVisualDrawingProperties(ph)),
            new P.ShapeProperties(),
            textBody);
    }

    /// <summary>
    /// Builds a paragraph for use inside a template placeholder shape. Unlike
    /// <see cref="CreateParagraphFromSpans"/>, runs here omit font size, colour fill,
    /// and font family so the layout/master text styles cascade. Plain (non-list)
    /// paragraphs emit <c>&lt;a:buNone/&gt;</c> so they do not pick up the body
    /// placeholder's default bullet.
    /// When <paramref name="fontSizeOverride"/> is set, emits an explicit <c>sz</c> attribute
    /// on each run so the author-specified size takes precedence over the placeholder default.
    /// When <paramref name="colorOverride"/> is set (six-character hex, no '#'), emits an
    /// explicit <c>&lt;a:solidFill&gt;</c> on each run. This is used when the layout
    /// placeholder's default text color has poor contrast with the slide background.
    /// </summary>
    private static A.Paragraph CreateTemplateParagraphFromSpans(
        IReadOnlyList<InlineSpan> spans,
        SlidePart slidePart,
        int? level,
        bool ordered,
        bool forceBold,
        string language,
        int orderNumber = 1,
        int? fontSizeOverride = null,
        string? colorOverride = null,
        bool forceItalic = false)
    {
        var paragraph = new A.Paragraph();
        var paragraphProperties = new A.ParagraphProperties();
        if (level is not null)
        {
            paragraphProperties.Level = level.Value;
            if (ordered)
            {
                paragraphProperties.Append(new A.AutoNumberedBullet { Type = A.TextAutoNumberSchemeValues.ArabicPeriod, StartAt = orderNumber });
            }
        }
        else
        {
            paragraphProperties.Append(new A.NoBullet());
        }
        paragraph.Append(paragraphProperties);

        foreach (var span in spans.Where(s => s.Text.Length > 0))
        {
            if (span.Text == "\n")
            {
                paragraph.Append(new A.Break());
                continue;
            }

            var runProperties = new A.RunProperties { Language = language };
            if (fontSizeOverride is { } sz)
            {
                runProperties.FontSize = sz;
            }
            if (colorOverride is not null)
            {
                runProperties.Append(new A.SolidFill(new A.RgbColorModelHex { Val = colorOverride }));
            }
            if (span.Bold || forceBold)
            {
                runProperties.Bold = true;
            }
            if (forceItalic || span.Italic)
            {
                runProperties.Italic = true;
            }
            if (span.Strikethrough)
            {
                runProperties.Strike = A.TextStrikeValues.SingleStrike;
            }
            if (span.HyperlinkUrl is not null &&
                Uri.TryCreate(span.HyperlinkUrl, UriKind.Absolute, out var hlinkUri))
            {
                var hlinkRel = slidePart.AddHyperlinkRelationship(hlinkUri, true);
                runProperties.Append(new A.HyperlinkOnClick { Id = hlinkRel.Id });
            }

            paragraph.Append(new A.Run(runProperties, new A.Text(span.Text)));
        }

        var endRunProps = new A.EndParagraphRunProperties { Language = language };
        if (fontSizeOverride is { } endSz)
        {
            endRunProps.FontSize = endSz;
        }
        paragraph.Append(endRunProps);
        return paragraph;
    }

    private static IReadOnlyList<List<ISlideElement>> AssignElementsToTemplateSlideTextShapes(IReadOnlyList<ISlideElement> elements, int shapeCount)
    {
        var assignments = Enumerable.Range(0, shapeCount)
            .Select(_ => new List<ISlideElement>())
            .ToArray();

        if (shapeCount == 0)
        {
            return assignments;
        }

        for (var index = 0; index < elements.Count; index++)
        {
            var targetIndex = shapeCount == 1 || index < shapeCount - 1
                ? Math.Min(index, shapeCount - 1)
                : shapeCount - 1;
            assignments[targetIndex].Add(elements[index]);
        }

        return assignments;
    }

    private static IReadOnlyList<TemplateTextParagraph> BuildTemplateSlideParagraphs(IEnumerable<ISlideElement> elements)
    {
        var paragraphs = new List<TemplateTextParagraph>();
        foreach (var element in elements)
        {
            switch (element)
            {
                case HeadingElement heading:
                    paragraphs.AddRange(SplitSpansIntoParagraphs(heading.Spans)
                        .Select(group => new TemplateTextParagraph(group, ForceBold: true)));
                    break;
                case ParagraphElement paragraph:
                    paragraphs.AddRange(SplitSpansIntoParagraphs(paragraph.Spans)
                        .Select(group => new TemplateTextParagraph(group, ForceBold: false)));
                    break;
                case BlockquoteElement blockquote:
                    paragraphs.AddRange(SplitSpansIntoParagraphs(blockquote.Spans)
                        .Select(group => new TemplateTextParagraph(group, ForceBold: false, ForceItalic: true)));
                    break;
                case BulletListElement list:
                    var orderNumber = 1;
                    foreach (var item in list.Items)
                    {
                        var prefix = list.Ordered ? $"{orderNumber}. " : "• ";
                        paragraphs.Add(new TemplateTextParagraph([new InlineSpan(prefix), .. item.Spans], ForceBold: false));
                        orderNumber++;
                    }
                    break;
            }
        }

        return paragraphs;
    }

    private static void ReplaceTemplateSlideTextShape(P.Shape shape, IReadOnlyList<TemplateTextParagraph> paragraphs, SlidePart slidePart, string language)
    {
        var existingTextBody = shape.TextBody ?? new P.TextBody(new A.BodyProperties(), new A.ListStyle(), new A.Paragraph(new A.EndParagraphRunProperties()));
        var paragraphTemplates = existingTextBody.Elements<A.Paragraph>().ToArray();
        if (paragraphTemplates.Length == 0)
        {
            paragraphTemplates = [new A.Paragraph(new A.EndParagraphRunProperties())];
        }

        var replacementTextBody = new P.TextBody(
            existingTextBody.BodyProperties is null ? new A.BodyProperties() : (A.BodyProperties)existingTextBody.BodyProperties.CloneNode(true),
            existingTextBody.ListStyle is null ? new A.ListStyle() : (A.ListStyle)existingTextBody.ListStyle.CloneNode(true));

        if (paragraphs.Count == 0)
        {
            replacementTextBody.Append(CreateTemplateSlideParagraphFromTemplate(paragraphTemplates[0], new TemplateTextParagraph([], ForceBold: false), slidePart, language));
        }
        else
        {
            for (var index = 0; index < paragraphs.Count; index++)
            {
                var template = paragraphTemplates[Math.Min(index, paragraphTemplates.Length - 1)];
                replacementTextBody.Append(CreateTemplateSlideParagraphFromTemplate(template, paragraphs[index], slidePart, language));
            }
        }

        var existingTextBodyElement = shape.TextBody;
        if (existingTextBodyElement is not null)
        {
            shape.ReplaceChild(replacementTextBody, existingTextBodyElement);
        }
        else
        {
            // Insert the TextBody at the correct position: after spPr/style and before extLst.
            DocumentFormat.OpenXml.OpenXmlElement? insertAfter = null;
            var shapeProperties = shape.GetFirstChild<P.ShapeProperties>();
            var shapeStyle = shape.GetFirstChild<P.ShapeStyle>();

            if (shapeStyle is not null)
            {
                insertAfter = shapeStyle;
            }
            else if (shapeProperties is not null)
            {
                insertAfter = shapeProperties;
            }

            if (insertAfter is not null)
            {
                shape.InsertAfter(replacementTextBody, insertAfter);
            }
            else
            {
                var extLst = shape.GetFirstChild<P.ExtensionList>();
                if (extLst is not null)
                {
                    shape.InsertBefore(replacementTextBody, extLst);
                }
                else
                {
                    shape.Append(replacementTextBody);
                }
            }
        }
    }

    private static A.Paragraph CreateTemplateSlideParagraphFromTemplate(A.Paragraph template, TemplateTextParagraph content, SlidePart slidePart, string language)
    {
        var paragraph = new A.Paragraph();
        if (template.ParagraphProperties is not null)
        {
            paragraph.Append((A.ParagraphProperties)template.ParagraphProperties.CloneNode(true));
        }

        var runTemplate = template.Elements<A.Run>().FirstOrDefault()?.RunProperties;
        foreach (var span in content.Spans.Where(span => span.Text.Length > 0))
        {
            if (span.Text == "\n")
            {
                paragraph.Append(new A.Break());
                continue;
            }

            var runProperties = runTemplate is null
                ? new A.RunProperties()
                : (A.RunProperties)runTemplate.CloneNode(true);
            runProperties.Language = language;

            if (content.ForceBold || span.Bold)
            {
                runProperties.Bold = true;
            }
            if (content.ForceItalic || span.Italic)
            {
                runProperties.Italic = true;
            }
            if (span.Strikethrough)
            {
                runProperties.Strike = A.TextStrikeValues.SingleStrike;
            }

            runProperties.RemoveAllChildren<A.HyperlinkOnClick>();
            if (span.HyperlinkUrl is not null && Uri.TryCreate(span.HyperlinkUrl, UriKind.Absolute, out var hyperlinkUri))
            {
                var hyperlinkRelationship = slidePart.AddHyperlinkRelationship(hyperlinkUri, true);
                runProperties.Append(new A.HyperlinkOnClick { Id = hyperlinkRelationship.Id });
            }

            paragraph.Append(new A.Run(runProperties, new A.Text(span.Text)));
        }

        var templateEndParagraphRunProperties = template.Elements<A.EndParagraphRunProperties>().FirstOrDefault();
        var endParagraphRunProperties = templateEndParagraphRunProperties is null
            ? new A.EndParagraphRunProperties()
            : (A.EndParagraphRunProperties)templateEndParagraphRunProperties.CloneNode(true);
        endParagraphRunProperties.Language = language;
        paragraph.Append(endParagraphRunProperties);
        return paragraph;
    }

    private static IReadOnlyList<TemplateTextShapeCandidate> GetTemplateSlideTextShapes(P.ShapeTree shapeTree)
    {
        var candidates = new List<TemplateTextShapeCandidate>();
        foreach (var shape in shapeTree.Elements<P.Shape>())
        {
            // Skip shapes without text or without valid bounds.
            if (shape.TextBody is null ||
                !TryGetShapeBounds(shape, out var x, out var y, out var cx, out var cy))
            {
                continue;
            }

            // Allow most placeholder-based text boxes (e.g., title/content), but skip
            // known non-content placeholders such as footer, date, and slide number.
            var placeholder = shape.NonVisualShapeProperties
                ?.ApplicationNonVisualDrawingProperties
                ?.GetFirstChild<P.PlaceholderShape>();

            if (placeholder is not null)
            {
                var placeholderType = placeholder.Type?.Value;
                if (placeholderType == P.PlaceholderValues.Footer ||
                    placeholderType == P.PlaceholderValues.DateAndTime ||
                    placeholderType == P.PlaceholderValues.SlideNumber)
                {
                    continue;
                }
            }

            candidates.Add(new TemplateTextShapeCandidate(shape, x, y, cx, cy));
        }

        return candidates;
    }

    private static TemplateTextShapeCandidate? SelectTemplateSlideTitleShape(IReadOnlyList<TemplateTextShapeCandidate> textShapes)
    {
        return textShapes
            .Where(shape => shape.Y + (shape.Cy / 2) <= SlideHeightEmu / 2)
            .OrderByDescending(shape => shape.Cx * shape.Cy)
            .ThenBy(shape => shape.Y)
            .FirstOrDefault()
            ?? textShapes.OrderByDescending(shape => shape.Cx * shape.Cy)
                .ThenBy(shape => shape.Y)
                .FirstOrDefault();
    }

    private static bool TryGetShapeBounds(P.Shape shape, out long x, out long y, out long cx, out long cy)
    {
        x = 0L;
        y = 0L;
        cx = 0L;
        cy = 0L;

        var transform = shape.ShapeProperties?.Transform2D;
        if (transform?.Offset is null || transform.Extents is null)
        {
            return false;
        }

        x = transform.Offset.X?.Value ?? 0L;
        y = transform.Offset.Y?.Value ?? 0L;
        cx = transform.Extents.Cx?.Value ?? 0L;
        cy = transform.Extents.Cy?.Value ?? 0L;
        return cx > 0L && cy > 0L;
    }

    private static IReadOnlyList<SlidePart> GetSlidesInPresentationOrder(PresentationPart presentationPart)
    {
        var slideIds = presentationPart.Presentation?.SlideIdList?.Elements<P.SlideId>()
            .Where(slideId => !string.IsNullOrWhiteSpace(slideId.RelationshipId))
            .ToArray();
        if (slideIds is null || slideIds.Length == 0)
        {
            return [];
        }

        return slideIds
            .Select(slideId => (SlidePart)presentationPart.GetPartById(slideId.RelationshipId!))
            .ToArray();
    }

    private static void DeleteSlideParts(PresentationPart presentationPart, IReadOnlyList<SlidePart> slideParts)
    {
        foreach (var slidePart in slideParts)
        {
            if (presentationPart.Parts.Any(part => ReferenceEquals(part.OpenXmlPart, slidePart)))
            {
                presentationPart.DeletePart(slidePart);
            }
        }
    }

    private static SlidePart CloneTemplateSlidePart(PresentationPart presentationPart, SlidePart templateSlidePart)
    {
        var slidePart = presentationPart.AddNewPart<SlidePart>(GetNextRelationshipId(presentationPart));
        // Clone the slide XML so that each rendered slide gets an independent DOM tree.
        // This is necessary when the same Template[n] is used for multiple slides: the
        // text-replacement pass modifies the DOM in-place, so each slide must start from
        // a fresh copy.
        slidePart.Slide = (P.Slide)templateSlidePart.Slide!.CloneNode(true);
        CopySlidePartRelationships(templateSlidePart, slidePart);
        return slidePart;
    }

    /// <summary>
    /// Creates a pre-clone of <paramref name="source"/> by adding a new <see cref="SlidePart"/>
    /// to <paramref name="presentationPart"/> that shares all sub-parts of <paramref name="source"/>
    /// (images, layouts, etc.). The pre-clone must be created <em>before</em> <c>ClearSlides</c>
    /// runs, because in some SDK environments (e.g., DocumentFormat.OpenXml 3.x on .NET 10)
    /// removing a slide's <c>&lt;p:sldId&gt;</c> XML reference also destroys the originating
    /// <see cref="SlidePart"/> and all its sub-parts. By adding an extra OPC relationship to
    /// each sub-part via the pre-clone, those sub-parts survive the original slide's destruction.
    /// </summary>
    private static SlidePart PreCloneTemplateSlidePart(PresentationPart presentationPart, SlidePart source)
    {
        var clone = presentationPart.AddNewPart<SlidePart>(GetNextRelationshipId(presentationPart));
        clone.Slide = (P.Slide)source.Slide!.CloneNode(true);
        CopySlidePartRelationships(source, clone);
        return clone;
    }

    /// <summary>
    /// Copies all non-notes sub-part relationships, external relationships, and hyperlink
    /// relationships from <paramref name="source"/> to <paramref name="destination"/>.
    /// </summary>
    private static void CopySlidePartRelationships(SlidePart source, SlidePart destination)
    {
        foreach (var relationship in source.Parts)
        {
            if (relationship.OpenXmlPart is NotesSlidePart)
            {
                continue;
            }

            destination.AddPart(relationship.OpenXmlPart, relationship.RelationshipId);
        }

        foreach (var externalRelationship in source.ExternalRelationships)
        {
            destination.AddExternalRelationship(externalRelationship.RelationshipType, externalRelationship.Uri, externalRelationship.Id);
        }

        foreach (var hyperlinkRelationship in source.HyperlinkRelationships)
        {
            destination.AddHyperlinkRelationship(hyperlinkRelationship.Uri, hyperlinkRelationship.IsExternal, hyperlinkRelationship.Id);
        }
    }


    private static void AddNotesSlide(PresentationPart presentationPart, SlidePart slidePart, IReadOnlyList<InlineSpan> noteSpans, string notes, ThemeDefinition theme, string language)
    {
        var notesMasterPart = EnsureNotesMasterPart(presentationPart);
        var notesSlidePart = slidePart.AddNewPart<NotesSlidePart>(GetNextRelationshipId(slidePart));
        notesSlidePart.AddPart(notesMasterPart, "rId1");
        notesSlidePart.AddPart(slidePart, GetNextRelationshipId(notesSlidePart));

        var effectiveNoteSpans = noteSpans.Count > 0
            ? noteSpans
            : CreateLiteralNoteSpans(notes);

        var noteTextStyle = CreateNotesTextStyle(theme);
        var noteCodeStyle = noteTextStyle with
        {
            Color = theme.InlineCode.Color,
            FontFamily = theme.InlineCode.FontFamily,
        };
        var paragraphs = SplitSpansIntoParagraphs(effectiveNoteSpans)
            .Select(group => CreateParagraphFromSpans(group, noteTextStyle, noteCodeStyle, null, null, false, 1, language))
            .ToArray();

        var notesTextBody = new P.TextBody(new A.BodyProperties(), new A.ListStyle());
        foreach (var paragraph in paragraphs)
        {
            notesTextBody.Append(paragraph.CloneNode(true));
        }

        notesSlidePart.NotesSlide = new P.NotesSlide(
            new P.CommonSlideData(new P.ShapeTree(
                CreateRootGroupShapeProperties(),
                new P.GroupShapeProperties(new A.TransformGroup(
                    new A.Offset { X = 0L, Y = 0L },
                    new A.Extents { Cx = 0L, Cy = 0L },
                    new A.ChildOffset { X = 0L, Y = 0L },
                    new A.ChildExtents { Cx = 0L, Cy = 0L })),
                new P.Shape(
                    new P.NonVisualShapeProperties(
                        new P.NonVisualDrawingProperties { Id = 2U, Name = "Slide Image 1" },
                        new P.NonVisualShapeDrawingProperties(new A.ShapeLocks { NoGrouping = true, NoRotation = true, NoChangeAspect = true }),
                        new P.ApplicationNonVisualDrawingProperties(new P.PlaceholderShape { Type = P.PlaceholderValues.SlideImage })),
                    new P.ShapeProperties()),
                new P.Shape(
                    new P.NonVisualShapeProperties(
                        new P.NonVisualDrawingProperties { Id = 3U, Name = "Notes Placeholder 2" },
                        new P.NonVisualShapeDrawingProperties(new A.ShapeLocks { NoGrouping = true }),
                        new P.ApplicationNonVisualDrawingProperties(new P.PlaceholderShape { Type = P.PlaceholderValues.Body, Index = 1U })),
                    new P.ShapeProperties(),
                    notesTextBody))),
            new P.ColorMapOverride(new A.MasterColorMapping()));

        notesSlidePart.NotesSlide.Save();
    }

    private static NotesMasterPart EnsureNotesMasterPart(PresentationPart presentationPart)
    {
        if (presentationPart.NotesMasterPart is not null)
        {
            var existingNotesMasterPart = presentationPart.NotesMasterPart;
            EnsureNotesMasterThemePart(presentationPart, existingNotesMasterPart);
            var existingRelId = presentationPart.GetIdOfPart(existingNotesMasterPart);

            var notesMasterIdList = presentationPart.Presentation!.NotesMasterIdList ??= new P.NotesMasterIdList();

            var hasEntry = false;
            foreach (var notesMasterId in notesMasterIdList.Elements<P.NotesMasterId>())
            {
                if (notesMasterId.Id == existingRelId)
                {
                    hasEntry = true;
                    break;
                }
            }

            if (!hasEntry)
            {
                notesMasterIdList.Append(new P.NotesMasterId { Id = existingRelId });
            }

            return existingNotesMasterPart;
        }

        var notesMasterPart = presentationPart.AddNewPart<NotesMasterPart>(GetNextRelationshipId(presentationPart));
        notesMasterPart.NotesMaster = new P.NotesMaster(
            new P.CommonSlideData(new P.ShapeTree(
                CreateRootGroupShapeProperties(),
                new P.GroupShapeProperties(new A.TransformGroup(
                    new A.Offset { X = 0L, Y = 0L },
                    new A.Extents { Cx = 0L, Cy = 0L },
                    new A.ChildOffset { X = 0L, Y = 0L },
                    new A.ChildExtents { Cx = 0L, Cy = 0L })))),
            new P.ColorMap
            {
                Background1 = A.ColorSchemeIndexValues.Light1,
                Text1 = A.ColorSchemeIndexValues.Dark1,
                Background2 = A.ColorSchemeIndexValues.Light2,
                Text2 = A.ColorSchemeIndexValues.Dark2,
                Accent1 = A.ColorSchemeIndexValues.Accent1,
                Accent2 = A.ColorSchemeIndexValues.Accent2,
                Accent3 = A.ColorSchemeIndexValues.Accent3,
                Accent4 = A.ColorSchemeIndexValues.Accent4,
                Accent5 = A.ColorSchemeIndexValues.Accent5,
                Accent6 = A.ColorSchemeIndexValues.Accent6,
                Hyperlink = A.ColorSchemeIndexValues.Hyperlink,
                FollowedHyperlink = A.ColorSchemeIndexValues.FollowedHyperlink,
            });
        EnsureNotesMasterThemePart(presentationPart, notesMasterPart);
        notesMasterPart.NotesMaster.Save();

        var relId = presentationPart.GetIdOfPart(notesMasterPart);
        presentationPart.Presentation!.NotesMasterIdList ??= new P.NotesMasterIdList();
        presentationPart.Presentation.NotesMasterIdList.Append(new P.NotesMasterId { Id = relId });

        return notesMasterPart;
    }

    private static void EnsureNotesMasterThemePart(PresentationPart presentationPart, NotesMasterPart notesMasterPart)
    {
        if (notesMasterPart.ThemePart is not null)
        {
            notesMasterPart.ThemePart.Theme ??= ClonePresentationTheme(presentationPart);
            notesMasterPart.ThemePart.Theme.Save();
            return;
        }

        var themePart = notesMasterPart.AddNewPart<ThemePart>(GetNextRelationshipId(notesMasterPart));
        themePart.Theme = ClonePresentationTheme(presentationPart);
        themePart.Theme.Save();
    }

    private static A.Theme ClonePresentationTheme(PresentationPart presentationPart)
    {
        var sourceTheme = presentationPart.SlideMasterParts.FirstOrDefault()?.ThemePart?.Theme
            ?? presentationPart.ThemePart?.Theme;

        return sourceTheme is null
            ? CreateTheme()
            : (A.Theme)sourceTheme.CloneNode(true);
    }

    private static IReadOnlyList<InlineSpan> CreateLiteralNoteSpans(string notes)
    {
        var spans = new List<InlineSpan>();
        var lines = notes.Replace("\r\n", "\n", StringComparison.Ordinal).Split('\n', StringSplitOptions.None);
        for (var index = 0; index < lines.Length; index++)
        {
            if (index > 0)
            {
                spans.Add(new InlineSpan("\n"));
            }

            if (lines[index].Length > 0)
            {
                spans.Add(new InlineSpan(lines[index]));
            }
        }

        return spans;
    }

    private static TextStyle CreateNotesTextStyle(ThemeDefinition theme)
        => new(
            FontSize: 12,
            Color: theme.Body.Color,
            FontFamily: theme.Body.FontFamily,
            Bold: false,
            BackgroundColor: null,
            LineHeight: theme.Body.LineHeight,
            LetterSpacing: theme.Body.LetterSpacing,
            TextTransform: null);

    /// <summary>
    /// Parses a CSS <c>background-position</c> value into normalized (xAlign, yAlign) fractions
    /// where 0.0 is left/top and 1.0 is right/bottom.
    /// Supports single and two-keyword forms using <c>left</c>, <c>right</c>, <c>top</c>, <c>bottom</c>,
    /// and <c>center</c>. Any non-keyword token (e.g. a percentage or length value) causes the entire
    /// value to fall back to centered (0.5, 0.5). Unrecognized or null values also default to (0.5, 0.5).
    /// </summary>
    private static (double XAlign, double YAlign) ParseBackgroundPosition(string? position)
    {
        if (string.IsNullOrWhiteSpace(position))
        {
            return (0.5, 0.5);
        }

        var tokens = position.Trim().Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
        double xAlign = 0.5;
        double yAlign = 0.5;

        foreach (var token in tokens.Take(2))
        {
            switch (token.ToLowerInvariant())
            {
                case "left":
                    xAlign = 0.0;
                    break;
                case "right":
                    xAlign = 1.0;
                    break;
                case "top":
                    yAlign = 0.0;
                    break;
                case "bottom":
                    yAlign = 1.0;
                    break;
                case "center":
                    // Intentional no-op: "center" leaves the default 0.5 for either axis.
                    break;
                default:
                    // Non-keyword token (e.g. "20%", "50px") — fall back to centered.
                    return (0.5, 0.5);
            }
        }

        return (xAlign, yAlign);
    }

    private static void AddBackground(SlideStyle style, SlideRenderContext context)
    {
        if (context.UseTemplateStyle)
        {
            return;
        }

        var backgroundColor = style.BackgroundColor ?? context.Theme.BackgroundColor;
        if (!string.IsNullOrWhiteSpace(backgroundColor))
        {
            context.ShapeTree.Append(CreateRectangleShape(
                context.NextShapeId(),
                "Background",
                new Rect(0, 0, SlideWidthEmu / LayoutScale, SlideHeightEmu / LayoutScale),
                NormalizeColor(backgroundColor),
                string.Empty,
                1,
                false,
                noFill: false,
                noOutline: true));
        }

        var backgroundImage = style.BackgroundImage ?? context.Theme.BackgroundImage;
        if (!string.IsNullOrWhiteSpace(backgroundImage))
        {
            var backgroundSize = style.BackgroundSize ?? context.Theme.BackgroundSize;
            var backgroundPosition = style.BackgroundPosition ?? context.Theme.BackgroundPosition;
            var useFullBleed = !string.Equals(backgroundSize, "contain", StringComparison.OrdinalIgnoreCase);
            var (xAlign, yAlign) = ParseBackgroundPosition(backgroundPosition);
            AddImage(context, new Rect(0, 0, SlideWidthEmu / LayoutScale, SlideHeightEmu / LayoutScale), backgroundImage, string.Empty, useFullBleed: useFullBleed, xAlign: xAlign, yAlign: yAlign);
        }

        // Render split background images (from ![bg left] / ![bg right] syntax).
        // Each image is placed in the corresponding half of the slide as a full-bleed background.
        var slideWidth = SlideWidthEmu / LayoutScale;
        var slideHeight = SlideHeightEmu / LayoutScale;
        var halfWidth = slideWidth / 2.0;

        if (!string.IsNullOrWhiteSpace(style.SplitBackgroundLeft))
        {
            AddImage(context, new Rect(0, 0, halfWidth, slideHeight), style.SplitBackgroundLeft, string.Empty, useFullBleed: true);
        }

        if (!string.IsNullOrWhiteSpace(style.SplitBackgroundRight))
        {
            AddImage(context, new Rect(halfWidth, 0, halfWidth, slideHeight), style.SplitBackgroundRight, string.Empty, useFullBleed: true);
        }
    }

    private static void AddTextShape(SlideRenderContext context, Rect frame, string text, TextStyle style, bool isTitle = false)
    {
        var paragraphs = text
            .Split('\n', StringSplitOptions.None)
            .Select(line => CreateParagraph(line, style, null, false, 1, context.Language))
            .ToArray();

        context.ShapeTree.Append(CreateTextShape(
            context.NextShapeId(),
            isTitle ? "Title" : "Text",
            frame,
            paragraphs,
            noFill: true,
            fillColor: null,
            lineColor: null));
    }

    private static void AddTextShape(SlideRenderContext context, Rect frame, IReadOnlyList<InlineSpan> spans, TextStyle style, TextStyle? codeStyle, bool isTitle = false)
    {
        var paragraphGroups = SplitSpansIntoParagraphs(spans);
        var paragraphs = paragraphGroups
            .Select(group => CreateParagraphFromSpans(group, style, codeStyle, context.SlidePart, null, false, 1, context.Language))
            .ToArray();

        context.ShapeTree.Append(CreateTextShape(
            context.NextShapeId(),
            isTitle ? "Title" : "Text",
            frame,
            paragraphs,
            noFill: true,
            fillColor: null,
            lineColor: null));
    }

    private static void AddBlockquote(SlideRenderContext context, Rect frame, BlockquoteElement blockquote, TextStyle style)
    {
        const double accentWidth = 4;
        const double textGap = 12;
        var textFrame = new Rect(
            frame.X + accentWidth + textGap,
            frame.Y,
            Math.Max(1, frame.Width - accentWidth - textGap),
            frame.Height);
        var paragraphs = SplitSpansIntoParagraphs(blockquote.Spans)
            .Select(group => CreateParagraphFromSpans(
                group,
                style,
                context.Theme.InlineCode,
                context.SlidePart,
                null,
                false,
                1,
                context.Language,
                forceItalic: true))
            .ToArray();

        context.ShapeTree.Append(CreateTextShape(
            context.NextShapeId(),
            "Blockquote",
            textFrame,
            paragraphs,
            noFill: true,
            fillColor: null,
            lineColor: null));

        var accentFrame = new Rect(frame.X, frame.Y + 2, accentWidth, Math.Max(16, frame.Height - 4));
        context.ShapeTree.Append(CreateTextShape(
            context.NextShapeId(),
            "Blockquote Accent",
            accentFrame,
            [new A.Paragraph(new A.EndParagraphRunProperties { Language = context.Language })],
            noFill: false,
            fillColor: NormalizeColor(context.Theme.AccentColor),
            lineColor: null));
    }

    private static void AddBulletList(SlideRenderContext context, Rect frame, BulletListElement list, TextStyle style)
    {
        var paragraphs = list.Items
            .Select((item, index) => CreateParagraphFromSpans(item.Spans, style, context.Theme.InlineCode, context.SlidePart, item.Depth, list.Ordered, index + 1, context.Language))
            .ToArray();

        context.ShapeTree.Append(CreateTextShape(
            context.NextShapeId(),
            list.Ordered ? "Ordered List" : "Bullet List",
            frame,
            paragraphs,
            noFill: true,
            fillColor: null,
            lineColor: null));
    }

    /// <summary>
    /// Renders a <see cref="BulletListElement"/> as a native PowerPoint SmartArt diagram.
    /// Creates 4 diagram parts (data, layout, colors, style) in the package and emits a
    /// <c>p:graphicFrame</c> with <c>dgm:relIds</c> linking to those parts.
    /// </summary>
    private static void AddSmartArt(SlideRenderContext context, Rect frame, BulletListElement list, string layoutHint)
    {
        // Map layout hint to the built-in layout URI and a display name.
        var (layoutUri, layoutDisplayName) = layoutHint switch
        {
            "list" => ("urn:microsoft.com/office/officeart/2005/8/layout/vList5", "Vertical Block List"),
            "chevron" => ("urn:microsoft.com/office/officeart/2005/8/layout/chevron1", "Chevron Process"),
            _ => ("urn:microsoft.com/office/officeart/2005/8/layout/process1", "Basic Process"),
        };

        // Add the 4 required diagram parts to the slide part.
        var dataPart = context.SlidePart.AddNewPart<DiagramDataPart>(GetNextRelationshipId(context.SlidePart));
        var layoutPart = context.SlidePart.AddNewPart<DiagramLayoutDefinitionPart>(GetNextRelationshipId(context.SlidePart));
        var stylePart = context.SlidePart.AddNewPart<DiagramStylePart>(GetNextRelationshipId(context.SlidePart));
        var colorsPart = context.SlidePart.AddNewPart<DiagramColorsPart>(GetNextRelationshipId(context.SlidePart));

        var dataRelId = context.SlidePart.GetIdOfPart(dataPart);
        var layoutRelId = context.SlidePart.GetIdOfPart(layoutPart);
        var styleRelId = context.SlidePart.GetIdOfPart(stylePart);
        var colorsRelId = context.SlidePart.GetIdOfPart(colorsPart);

        // Populate data.xml with the bullet list items.
        PopulateSmartArtData(dataPart, list, context.Language);

        // Write minimal layout/style/colors XML referencing built-in URIs.
        // A layoutNode child is required by the schema for layoutDef, and a styleLbl child
        // is required for styleDef. Both are minimal empty elements — PowerPoint uses the
        // uniqueId to load the full built-in definition from its own resources.
        WriteSmartArtPart(layoutPart,
            $"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?><dgm:layoutDef xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" uniqueId="{layoutUri}" minVer="12.0"><dgm:title lang="" val="{layoutDisplayName}"/><dgm:desc lang="" val=""/><dgm:layoutNode name="root"><dgm:varLst/></dgm:layoutNode></dgm:layoutDef>""");

        WriteSmartArtPart(stylePart,
            """<?xml version="1.0" encoding="UTF-8" standalone="yes"?><dgm:styleDef xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" uniqueId="urn:microsoft.com/office/officeart/2005/8/quickstyle/ps1" minVer="12.0"><dgm:styleLbl name="lev1"/></dgm:styleDef>""");

        WriteSmartArtPart(colorsPart,
            """<?xml version="1.0" encoding="UTF-8" standalone="yes"?><dgm:colorsDef xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" uniqueId="urn:microsoft.com/office/officeart/2005/8/colors/accent1_2" minVer="12.0"><dgm:styleLbl name="lev1"/></dgm:colorsDef>""");

        // Build the graphic frame with dgm:relIds referencing the 4 diagram parts.
        const string DiagramUri = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
        var relIds = new Dgm.RelationshipIds
        {
            DataPart = dataRelId,
            LayoutPart = layoutRelId,
            StylePart = styleRelId,
            ColorPart = colorsRelId,
        };

        var graphicFrame = new P.GraphicFrame(
            new P.NonVisualGraphicFrameProperties(
                new P.NonVisualDrawingProperties { Id = context.NextShapeId(), Name = "SmartArt" },
                new P.NonVisualGraphicFrameDrawingProperties(new A.GraphicFrameLocks { NoGrouping = true }),
                new P.ApplicationNonVisualDrawingProperties()),
            new P.Transform(
                new A.Offset { X = ToEmu(frame.X), Y = ToEmu(frame.Y) },
                new A.Extents { Cx = ToEmu(frame.Width), Cy = ToEmu(frame.Height) }),
            new A.Graphic(
                new A.GraphicData(relIds) { Uri = DiagramUri }));

        context.ShapeTree.Append(graphicFrame);
    }

    private static void PopulateSmartArtData(DiagramDataPart dataPart, BulletListElement list, string language)
    {
        var ptList = new Dgm.PointList();

        // Document root node (type="doc").
        var docPt = new Dgm.Point { ModelId = "0", Type = Dgm.PointValues.Document };
        docPt.Append(new Dgm.PropertySet());
        docPt.Append(new Dgm.ShapeProperties());
        docPt.Append(new Dgm.TextBody(new A.BodyProperties(), new A.Paragraph(new A.EndParagraphRunProperties())));
        ptList.Append(docPt);

        var cxnList = new Dgm.ConnectionList();

        for (var i = 0; i < list.Items.Count; i++)
        {
            var itemModelId = (i + 1).ToString(CultureInfo.InvariantCulture);
            var cxnModelId = (1000 + i).ToString(CultureInfo.InvariantCulture);
            var sibTransId = (2000 + i).ToString(CultureInfo.InvariantCulture);

            var itemPt = new Dgm.Point { ModelId = itemModelId };
            itemPt.Append(new Dgm.PropertySet());
            itemPt.Append(new Dgm.ShapeProperties());

            var run = new A.Run();
            run.Append(new A.RunProperties { Language = language, Dirty = false });
            run.Append(new A.Text(list.Items[i].Text));

            var para = new A.Paragraph();
            para.Append(run);

            itemPt.Append(new Dgm.TextBody(new A.BodyProperties(), para));
            ptList.Append(itemPt);

            var cxn = new Dgm.Connection
            {
                ModelId = cxnModelId,
                SourceId = "0",
                DestinationId = itemModelId,
                Type = Dgm.ConnectionValues.ParentOf,
                SourcePosition = new UInt32Value((uint)i),
                DestinationPosition = new UInt32Value(0U),
                SiblingTransitionId = sibTransId,
                ParentTransitionId = (3000 + i).ToString(CultureInfo.InvariantCulture),
            };
            cxnList.Append(cxn);
        }

        var dataModel = new Dgm.DataModelRoot();
        dataModel.Append(ptList);
        dataModel.Append(cxnList);
        dataPart.DataModelRoot = dataModel;
    }

    private static void WriteSmartArtPart(OpenXmlPart part, string xmlContent)
    {
        var bytes = Encoding.UTF8.GetBytes(xmlContent);
        using var stream = new MemoryStream(bytes, writable: false);
        part.FeedData(stream);
    }

    private static void AddCodeBlock(SlideRenderContext context, Rect frame, CodeBlockElement code, TextStyle style)
    {
        // Scale code font size up to fill the available frame height, capped at a
        // reasonable maximum so code stays readable without becoming oversized.
        var effectiveStyle = ScaleCodeFontToFit(style, frame, code.Code);

        A.Paragraph[] paragraphs;

        if (SyntaxHighlighter.IsSupported(code.Language))
        {
            var tokenizedLines = SyntaxHighlighter.Tokenize(code.Language, code.Code);
            paragraphs = tokenizedLines
                .Select(runs => CreateHighlightedParagraph(runs, effectiveStyle, context.Language))
                .ToArray();
        }
        else
        {
            paragraphs = code.Code
                .Replace("\r\n", "\n", StringComparison.Ordinal)
                .Split('\n', StringSplitOptions.None)
                .Select(line => CreateParagraph(line, effectiveStyle, null, false, 1, context.Language))
                .ToArray();
        }

        context.ShapeTree.Append(CreateTextShape(
            context.NextShapeId(),
            string.IsNullOrWhiteSpace(code.Language) ? "Code" : $"Code ({code.Language})",
            frame,
            paragraphs,
            noFill: false,
            fillColor: NormalizeColor(effectiveStyle.BackgroundColor ?? "#0F172A"),
            lineColor: NormalizeColor(context.Theme.AccentColor)));
    }

    /// <summary>
    /// Computes an optimal code font size that fills the available frame height
    /// without exceeding it. The result is clamped between the theme's configured
    /// code font size (floor) and <see cref="MaxCodeFontSize"/> (ceiling) so code
    /// is never smaller than the theme default and never absurdly large.
    /// </summary>
    private const double MaxCodeFontSize = 32.0;

    private static TextStyle ScaleCodeFontToFit(TextStyle style, Rect frame, string codeText)
    {
        var lineCount = codeText.Split('\n').Length;
        if (lineCount <= 0) return style;
        if (style.FontSize >= MaxCodeFontSize) return style;

        // Estimate how tall a single line is at a given font size, using a typical
        // code line-height multiplier and vertical padding inside the shape.
        var lineHeight = style.LineHeight ?? 1.45;
        const double verticalPadding = 18.0; // top+bottom padding inside the code shape
        var availableHeight = frame.Height - verticalPadding;
        if (availableHeight <= 0) return style;

        // Font size that would make lineCount lines exactly fill the frame.
        var optimalSize = availableHeight / (lineCount * lineHeight);

        // Clamp: never shrink below theme default, never exceed max.
        var clampedSize = Math.Clamp(Math.Round(optimalSize, 1), style.FontSize, MaxCodeFontSize);

        if (Math.Abs(clampedSize - style.FontSize) < 0.5) return style;

        return style with { FontSize = clampedSize };
    }

    private static void AddDiagram(SlideRenderContext context, Rect frame, string source, string fenceName, ThemeDefinition effectiveTheme, TextStyle fallbackStyle)
    {
        var effectiveSource = InjectDiagramThemeIfNeeded(source, context.GlobalDiagramTheme);
        var diagramTheme = CreateDiagramTheme(effectiveTheme);
        string svg;
        try
        {
            svg = _diagramRenderer.Render(effectiveSource, diagramTheme);
        }
        catch (DiagramParseException ex)
        {
            // Keep the fallback code block and error label within the original frame.
            // If the frame is too small for both (edge case), the code block gets zero height
            // and only the error label is shown.
            var reservedForLabel = DiagramErrorLabelVerticalGap + DiagramErrorLabelHeight;
            var availableCodeHeight = Math.Max(0, frame.Height - reservedForLabel);
            var codeFrame = new Rect(frame.X, frame.Y, frame.Width, availableCodeHeight);
            var fallbackCode = new CodeBlockElement(fenceName, source);
            AddCodeBlock(context, codeFrame, fallbackCode, fallbackStyle);

            var labelY = frame.Y + frame.Height - DiagramErrorLabelHeight;
            var errorPrefix = string.Equals(fenceName, "mermaid", StringComparison.OrdinalIgnoreCase)
                ? "Mermaid"
                : "Diagram";
            AddTextShape(
                context,
                new Rect(frame.X, labelY, frame.Width, DiagramErrorLabelHeight),
                $"{errorPrefix} parse error: {ex.Message}",
                fallbackStyle);
            return;
        }

        const string svgContentType = "image/svg+xml";
        var imagePart = context.SlidePart.AddImagePart(svgContentType);
        var svgBytes = System.Text.Encoding.UTF8.GetBytes(svg);
        using (var stream = new MemoryStream(svgBytes, writable: false))
        {
            imagePart.FeedData(stream);
        }

        // Preserve the SVG's intrinsic aspect ratio using the same contain-fit
        // logic as regular images rather than stretching to fill the frame.
        double x, y, width, height;
        if (ImageMetadataReader.TryReadSvgBytesSize(svgBytes, out var svgW, out var svgH) && svgW > 0 && svgH > 0)
        {
            var imageAspect = (double)svgW / svgH;
            var frameAspect = frame.Width / frame.Height;
            if (imageAspect > frameAspect)
            {
                var fittedHeight = frame.Width / imageAspect;
                (x, y, width, height) = (frame.X, frame.Y + ((frame.Height - fittedHeight) / 2), frame.Width, fittedHeight);
            }
            else
            {
                var fittedWidth = frame.Height * imageAspect;
                (x, y, width, height) = (frame.X + ((frame.Width - fittedWidth) / 2), frame.Y, fittedWidth, frame.Height);
            }
        }
        else
        {
            (x, y, width, height) = (frame.X, frame.Y, frame.Width, frame.Height);
        }

        var relationshipId = context.SlidePart.GetIdOfPart(imagePart);
        var blip = CreateImageBlip(svgContentType, relationshipId);
        var diagramName = string.Equals(fenceName, "mermaid", StringComparison.OrdinalIgnoreCase)
            ? "Mermaid Diagram"
            : "Diagram";

        var picture = new P.Picture(
            new P.NonVisualPictureProperties(
                new P.NonVisualDrawingProperties { Id = context.NextShapeId(), Name = diagramName, Description = diagramName },
                new P.NonVisualPictureDrawingProperties(new A.PictureLocks { NoChangeAspect = true }),
                new P.ApplicationNonVisualDrawingProperties()),
            new P.BlipFill(
                blip,
                new A.Stretch(new A.FillRectangle())),
            new P.ShapeProperties(
                new A.Transform2D(
                    new A.Offset { X = ToEmu(x), Y = ToEmu(y) },
                    new A.Extents { Cx = ToEmu(width), Cy = ToEmu(height) }),
                new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle }));

        context.ShapeTree.Append(picture);
    }

    private static Theme CreateDiagramTheme(ThemeDefinition effectiveTheme)
        => DiagramThemeFactory.Create(effectiveTheme);

    /// <summary>
    /// Injects a <c>theme:</c> key into the diagram source's YAML front matter when neither
    /// the source's own front matter nor the absence of front matter already specifies one.
    /// </summary>
    /// <remarks>
    /// Precedence rules:
    /// <list type="number">
    ///   <item>Fence-level <c>theme:</c> in embedded YAML front matter — returned unchanged.</item>
    ///   <item>Deck-level <paramref name="globalDiagramTheme"/> — injected when present and no fence-level theme exists.</item>
    ///   <item>Neither present — returned unchanged (DiagramForge uses its built-in defaults).</item>
    /// </list>
    /// </remarks>
    private static string InjectDiagramThemeIfNeeded(string source, string? globalDiagramTheme)
    {
        if (string.IsNullOrWhiteSpace(globalDiagramTheme))
            return source;

        // Check if the source starts with a YAML front matter block (--- ... ---).
        // NormalizeDiagramSource trims leading blank lines, so front matter begins at index 0.
        // Use a trim-based check so that a delimiter with trailing whitespace (e.g. "---   ") is still recognized.
        var firstNewline = source.IndexOf('\n');
        var firstLine = firstNewline >= 0 ? source[..firstNewline] : source;
        if (firstLine.Trim() == "---")
        {
            var bodyStart = firstNewline >= 0 ? firstNewline + 1 : source.Length;

            // Search for the closing --- delimiter. The \n before it is used as the anchor so
            // that only a delimiter on its own line (trimmed) is matched. Empty front-matter
            // blocks (--- immediately followed by ---\n) are handled correctly.
            var closeLineIdx = FindClosingFrontMatterDelimiter(source, firstNewline >= 0 ? firstNewline : 0);
            if (closeLineIdx >= 0)
            {
                var frontMatterBody = closeLineIdx >= bodyStart
                    ? source[bodyStart..closeLineIdx]
                    : string.Empty;

                // If the fence already specifies a theme, it takes precedence — return unchanged.
                // Use a span-based line scan to avoid allocating a split array.
                if (FrontMatterBodyHasThemeKey(frontMatterBody))
                {
                    return source;
                }

                // Inject the global theme as the first key inside the existing front matter block.
                return source[..bodyStart] + $"theme: {globalDiagramTheme}\n" + source[bodyStart..];
            }
        }

        // No YAML front matter found — prepend a minimal block containing just the theme.
        return $"---\ntheme: {globalDiagramTheme}\n---\n{source}";
    }

    /// <summary>
    /// Finds the index (in <paramref name="source"/>) of the start of the first line
    /// (after <paramref name="searchFrom"/>) whose trimmed content equals <c>---</c>.
    /// Returns the index of the <c>\n</c> that precedes that line, or -1 if not found.
    /// </summary>
    private static int FindClosingFrontMatterDelimiter(string source, int searchFrom)
    {
        var idx = searchFrom;
        while (idx < source.Length)
        {
            var nl = source.IndexOf('\n', idx);
            if (nl < 0)
                break;
            var lineStart = nl + 1;
            var lineEnd = source.IndexOf('\n', lineStart);
            var line = lineEnd >= 0 ? source[lineStart..lineEnd] : source[lineStart..];
            if (line.Trim() == "---")
                return nl; // return the index of the \n before the closing ---
            idx = lineStart;
        }
        return -1;
    }

    /// <summary>
    /// Returns <see langword="true"/> if any line in <paramref name="body"/> starts with
    /// <c>theme:</c> (case-insensitive, leading whitespace ignored).
    /// Uses a span-based line scan to avoid allocating a string array.
    /// </summary>
    private static bool FrontMatterBodyHasThemeKey(string body)
    {
        var remaining = body.AsSpan();
        while (!remaining.IsEmpty)
        {
            int nl = remaining.IndexOf('\n');
            var line = nl >= 0 ? remaining[..nl] : remaining;
            if (line.TrimStart().StartsWith("theme:", StringComparison.OrdinalIgnoreCase))
                return true;
            remaining = nl >= 0 ? remaining[(nl + 1)..] : ReadOnlySpan<char>.Empty;
        }
        return false;
    }

    private static A.Paragraph CreateHighlightedParagraph(IReadOnlyList<TokenizedRun> runs, TextStyle style, string language)
    {
        var paragraph = new A.Paragraph();

        if (style.LineHeight.HasValue)
        {
            var paragraphProperties = new A.ParagraphProperties();
            var lineSpacingValue = (int)Math.Round(style.LineHeight.Value * 100000);
            paragraphProperties.Append(new A.LineSpacing(new A.SpacingPercent { Val = lineSpacingValue }));
            paragraph.Append(paragraphProperties);
        }

        foreach (var run in runs)
        {
            if (run.Text.Length == 0)
            {
                continue;
            }

            var runColor = run.Color ?? NormalizeColor(style.Color);
            var runProperties = new A.RunProperties
            {
                Language = language,
                FontSize = (int)Math.Round(style.FontSize * 100),
                Bold = style.Bold,
            };
            if (style.LetterSpacing.HasValue)
            {
                runProperties.Spacing = (int)Math.Round(style.LetterSpacing.Value * 100);
            }

            runProperties.Append(new A.SolidFill(new A.RgbColorModelHex { Val = runColor }));
            runProperties.Append(new A.LatinFont { Typeface = style.FontFamily });
            paragraph.Append(new A.Run(runProperties, new A.Text(run.Text)));
        }

        paragraph.Append(new A.EndParagraphRunProperties { Language = language, FontSize = (int)Math.Round(style.FontSize * 100) });
        return paragraph;
    }

    private static void AddTable(SlideRenderContext context, Rect frame, TableElement table, TextStyle style, string? templateAccentColor = null)
    {
        if (table.Rows.Count == 0)
        {
            return;
        }

        var columnCount = table.Rows.Max(row => row.Cells.Count);
        if (columnCount == 0)
        {
            return;
        }

        var hasHeader = table.Rows.Any(row => row.IsHeader);
        var colWidth = ToEmu(frame.Width) / columnCount;
        var tableStyle = CreateTableTextStyle(style);
        var headerFillColor = templateAccentColor is null
            ? NormalizeColor(context.Theme.AccentColor)
            : NormalizeColor(templateAccentColor);
        var headerTextColor = GetContrastingTextColor(headerFillColor);
        const string bodyFillColor = "FFFFFF";
        const string bandFillColor = "F8FAFC";
        const string bodyTextColor = "1F2937";

        var tableProperties = new A.TableProperties { FirstRow = hasHeader, BandRow = true };
        tableProperties.Append(new A.TableStyleId(DefaultTableStyleId));

        var tableGrid = new A.TableGrid();
        for (var i = 0; i < columnCount; i++)
        {
            tableGrid.Append(new A.GridColumn { Width = colWidth });
        }

        var aTable = new A.Table();
        aTable.Append(tableProperties);
        aTable.Append(tableGrid);

        for (var rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++)
        {
            var row = table.Rows[rowIndex];
            var rowHeight = ToEmu(CalculateTableRowHeight(row, tableStyle, frame.Width, columnCount));
            var aRow = new A.TableRow { Height = rowHeight };
            for (var col = 0; col < columnCount; col++)
            {
                var cellSpans = col < row.Cells.Count ? row.Cells[col] : Array.Empty<InlineSpan>();
                var alignment = col < table.ColumnAlignments.Count ? table.ColumnAlignments[col] : null;
                var fillColor = row.IsHeader
                    ? headerFillColor
                    : rowIndex % 2 == 0 ? bodyFillColor : bandFillColor;
                var textColor = row.IsHeader ? headerTextColor : bodyTextColor;
                var cellCodeStyle = context.Theme.InlineCode is null ? null : context.Theme.InlineCode with { Color = textColor };
                aRow.Append(CreateTableCell(cellSpans, tableStyle with { Color = textColor }, row.IsHeader, alignment, fillColor, context.SlidePart, cellCodeStyle, context.Language));
            }

            aTable.Append(aRow);
        }

        var graphicData = new A.GraphicData(aTable) { Uri = "http://schemas.openxmlformats.org/drawingml/2006/table" };
        var graphicFrame = new P.GraphicFrame(
            new P.NonVisualGraphicFrameProperties(
                new P.NonVisualDrawingProperties { Id = context.NextShapeId(), Name = "Table" },
                new P.NonVisualGraphicFrameDrawingProperties(new A.GraphicFrameLocks { NoGrouping = true }),
                new P.ApplicationNonVisualDrawingProperties()),
            new P.Transform(
                new A.Offset { X = ToEmu(frame.X), Y = ToEmu(frame.Y) },
                new A.Extents { Cx = ToEmu(frame.Width), Cy = ToEmu(frame.Height) }),
            new A.Graphic(graphicData));

        context.ShapeTree.Append(graphicFrame);
    }

    private static A.TableCell CreateTableCell(IReadOnlyList<InlineSpan> spans, TextStyle style, bool isHeader, TableColumnAlignment? alignment, string fillColor, SlidePart slidePart, TextStyle? codeStyle, string language)
    {
        var paragraph = new A.Paragraph();
        var paragraphProperties = new A.ParagraphProperties();
        if (alignment.HasValue)
        {
            paragraphProperties.Alignment = alignment.Value switch
            {
                TableColumnAlignment.Center => A.TextAlignmentTypeValues.Center,
                TableColumnAlignment.Right => A.TextAlignmentTypeValues.Right,
                _ => A.TextAlignmentTypeValues.Left,
            };
        }

        if (style.LineHeight.HasValue)
        {
            var lineSpacingValue = (int)Math.Round(style.LineHeight.Value * 100000);
            paragraphProperties.Append(new A.LineSpacing(new A.SpacingPercent { Val = lineSpacingValue }));
        }

        if (alignment.HasValue || style.LineHeight.HasValue)
        {
            paragraph.Append(paragraphProperties);
        }

        foreach (var span in spans.Where(s => s.Text.Length > 0))
        {
            if (span.Text == "\n")
            {
                paragraph.Append(new A.Break());
                continue;
            }

            var fontFamily = span.Code && codeStyle is not null ? codeStyle.FontFamily : style.FontFamily;
            var color = span.Code && codeStyle is not null ? NormalizeColor(codeStyle.Color) : NormalizeColor(style.Color);
            var runProperties = new A.RunProperties
            {
                Language = language,
                FontSize = (int)Math.Round(style.FontSize * 100),
                Bold = isHeader || span.Bold || style.Bold,
            };
            if (span.Italic)
            {
                runProperties.Italic = true;
            }

            if (span.Strikethrough)
            {
                runProperties.Strike = A.TextStrikeValues.SingleStrike;
            }

            if (style.LetterSpacing.HasValue)
            {
                runProperties.Spacing = (int)Math.Round(style.LetterSpacing.Value * 100);
            }

            runProperties.Append(new A.SolidFill(new A.RgbColorModelHex { Val = color }));
            runProperties.Append(new A.LatinFont { Typeface = fontFamily });

            if (span.HyperlinkUrl is not null && Uri.TryCreate(span.HyperlinkUrl, UriKind.Absolute, out var tableCellHlinkUri))
            {
                var hlinkRel = slidePart.AddHyperlinkRelationship(tableCellHlinkUri, true);
                runProperties.Append(new A.HyperlinkOnClick { Id = hlinkRel.Id });
            }

            var displayText = ApplyTextTransform(span.Text, style.TextTransform);
            paragraph.Append(new A.Run(runProperties, new A.Text(displayText)));
        }

        paragraph.Append(new A.EndParagraphRunProperties { Language = language, FontSize = (int)Math.Round(style.FontSize * 100) });

        var textBody = new A.TextBody(new A.BodyProperties(), new A.ListStyle());
        textBody.Append(paragraph);

        var cell = new A.TableCell();
        cell.Append(textBody);
        cell.Append(new A.TableCellProperties(
            new A.SolidFill(new A.RgbColorModelHex { Val = fillColor })));
        return cell;
    }

    private static TextStyle CreateTableTextStyle(TextStyle style)
        => style with
        {
            FontSize = Math.Min(style.FontSize, 18),
            LineHeight = style.LineHeight ?? 1.2,
            BackgroundColor = null,
        };

    private static double CalculateTableRowHeight(TableRowModel row, TextStyle style, double tableWidth, int columnCount)
    {
        var cellWidth = Math.Max(48, tableWidth / Math.Max(1, columnCount) - 12);
        var maxHeight = 0d;
        foreach (var cell in row.Cells)
        {
            var text = string.Concat(cell.Select(span => span.Text));
            maxHeight = Math.Max(maxHeight, EstimateTextBoxHeight(text, style.FontSize, cellWidth, style.LineHeight ?? 1.2) + 10);
        }

        return Math.Max(style.FontSize * 1.6, maxHeight);
    }

    private static double EstimateTextBoxHeight(string text, double fontSize, double width, double lineSpacing)
    {
        // Delegate to the shared layout engine heuristic to keep layout and rendering in sync.
        return LayoutEngine.EstimateTextHeight(text, fontSize, width, lineSpacing);
    }

    private static string GetContrastingTextColor(string backgroundColor)
    {
        var normalized = NormalizeColor(backgroundColor);
        var red = int.Parse(normalized[..2], NumberStyles.HexNumber, CultureInfo.InvariantCulture);
        var green = int.Parse(normalized[2..4], NumberStyles.HexNumber, CultureInfo.InvariantCulture);
        var blue = int.Parse(normalized[4..6], NumberStyles.HexNumber, CultureInfo.InvariantCulture);
        var luminance = (0.299 * red) + (0.587 * green) + (0.114 * blue);
        return luminance >= 160 ? "1F2937" : "FFFFFF";
    }

    private static void AddImage(SlideRenderContext context, Rect frame, string source, string altText, string? caption = null, bool useFullBleed = false, double xAlign = 0.5, double yAlign = 0.5, double? explicitWidth = null, double? explicitHeight = null, double? sizePercent = null)
    {
        // When a visible caption is requested, reserve a strip at the bottom of the frame.
        const double captionGap = 4.0;           // gap between image and caption, in points
        const double captionLineHeightFactor = 1.8; // caption text box height = captionFontSize * this factor
        const double captionFontSizeRatio = 2.0 / 3.0; // caption font size as a fraction of body font size
        var captionFontSize = Math.Round(context.Theme.Body.FontSize * captionFontSizeRatio, 1);
        var captionHeight = string.IsNullOrWhiteSpace(caption) ? 0.0 : Math.Ceiling(captionFontSize * captionLineHeightFactor);
        var imageFrame = captionHeight > 0
            ? frame with { Height = Math.Max(0, frame.Height - captionHeight - captionGap) }
            : frame;

        if (!TryResolveMediaSource(context, imageFrame, source, "image", out var resolved))
        {
            return;
        }

        var contentType = GetImageContentType(resolved);
        if (contentType is null)
        {
            AddTextShape(context, imageFrame, $"Unsupported image format: {source}", context.Theme.Body);
            return;
        }

        var imagePart = context.SlidePart.AddImagePart(contentType);
        using (var imageStream = File.OpenRead(resolved))
        {
            imagePart.FeedData(imageStream);
        }

        var (x, y, width, height) = CalculateImagePlacement(imageFrame, resolved, useFullBleed, xAlign, yAlign, explicitWidth, explicitHeight, sizePercent);
        var relationshipId = context.SlidePart.GetIdOfPart(imagePart);
        var blip = CreateImageBlip(contentType, relationshipId);

        var picture = new P.Picture(
            new P.NonVisualPictureProperties(
                new P.NonVisualDrawingProperties { Id = context.NextShapeId(), Name = IOPath.GetFileName(resolved), Description = altText },
                new P.NonVisualPictureDrawingProperties(new A.PictureLocks { NoChangeAspect = true }),
                new P.ApplicationNonVisualDrawingProperties()),
            new P.BlipFill(
                blip,
                new A.Stretch(new A.FillRectangle())),
            new P.ShapeProperties(
                new A.Transform2D(
                    new A.Offset { X = ToEmu(x), Y = ToEmu(y) },
                    new A.Extents { Cx = ToEmu(width), Cy = ToEmu(height) }),
                new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle }));

        context.ShapeTree.Append(picture);

        if (captionHeight > 0)
        {
            var captionFrame = new Rect(frame.X, frame.Y + imageFrame.Height + captionGap, frame.Width, captionHeight);
            var captionStyle = context.Theme.Body with { FontSize = captionFontSize };
            AddTextShape(context, captionFrame, caption!, captionStyle);
        }
    }

    /// <summary>
    /// Embeds an image into a picture placeholder shape (<c>&lt;p:ph type="pic"/&gt;</c>),
    /// inheriting the placeholder's geometry and cropping behavior from the layout.
    /// </summary>
    private static void AddImageIntoPicturePlaceholder(SlideRenderContext context, ImageElement image, TemplatePlaceholder picturePlaceholder, SlideLayoutPart slideLayoutPart)
    {
        // Resolve the placeholder rect for error-text fallback positioning.
        // If the layout carries no explicit transform, use the full slide area so
        // error text is always visible rather than positioned at a zero-size origin.
        const double slideWidth = SlideWidthEmu / (double)LayoutScale;
        const double slideHeight = SlideHeightEmu / (double)LayoutScale;
        var errorFrame = SlideTemplateSelector.GetPicturePlaceholderRect(slideLayoutPart, picturePlaceholder)
            ?? new Rect(0, 0, slideWidth, slideHeight);

        if (!TryResolveMediaSource(context, errorFrame, image.Source, "image", out var resolved))
        {
            return;
        }

        var contentType = GetImageContentType(resolved);
        if (contentType is null)
        {
            AddTextShape(context, errorFrame, $"Unsupported image format: {image.Source}", context.Theme.Body);
            return;
        }

        var imagePart = context.SlidePart.AddImagePart(contentType);
        using (var imageStream = File.OpenRead(resolved))
        {
            imagePart.FeedData(imageStream);
        }

        var relationshipId = context.SlidePart.GetIdOfPart(imagePart);
        var blip = CreateImageBlip(contentType, relationshipId);

        var ph = new P.PlaceholderShape { Type = P.PlaceholderValues.Picture };
        if (picturePlaceholder.Index is { } idx)
        {
            ph.Index = idx;
        }

        var picture = new P.Picture(
            new P.NonVisualPictureProperties(
                new P.NonVisualDrawingProperties { Id = context.NextShapeId(), Name = IOPath.GetFileName(resolved), Description = image.AltText },
                new P.NonVisualPictureDrawingProperties(new A.PictureLocks { NoChangeAspect = true }),
                new P.ApplicationNonVisualDrawingProperties(ph)),
            new P.BlipFill(
                blip,
                new A.Stretch(new A.FillRectangle())),
            new P.ShapeProperties());   // Empty: inherits geometry from the layout placeholder.

        context.ShapeTree.Append(picture);
    }

    private static A.Blip CreateImageBlip(string contentType, string relationshipId)
    {
        if (!string.Equals(contentType, "image/svg+xml", StringComparison.OrdinalIgnoreCase))
        {
            return new A.Blip { Embed = relationshipId };
        }

        var svgBlip = new DocumentFormat.OpenXml.Office2019.Drawing.SVG.SVGBlip
        {
            Embed = relationshipId,
        };

        return new A.Blip(
            new A.BlipExtensionList(
                new A.BlipExtension(svgBlip)
                {
                    Uri = SvgBlipExtensionUri,
                }));
    }

    private static void AddVideo(SlideRenderContext context, Rect frame, string source, string altText)
    {
        if (!TryResolveMediaSource(context, frame, source, "video", out var resolved))
        {
            return;
        }

        var ext = IOPath.GetExtension(resolved).ToLowerInvariant();
        if (ext != ".mp4")
        {
            AddTextShape(context, frame, $"Unsupported video format: {source}", context.Theme.Body);
            return;
        }

        var mediaDataPart = context.SlidePart.OpenXmlPackage.CreateMediaDataPart("video/mp4", ".mp4");
        using (var videoStream = File.OpenRead(resolved))
        {
            mediaDataPart.FeedData(videoStream);
        }

        var videoRel = context.SlidePart.AddVideoReferenceRelationship(mediaDataPart);
        var mediaRel = context.SlidePart.AddMediaReferenceRelationship(mediaDataPart);
        var placeholderImageRelId = AddMediaPlaceholderImage(context.SlidePart);

        var picture = new P.Picture(
            new P.NonVisualPictureProperties(
                CreateMediaDrawingProperties(context.NextShapeId(), IOPath.GetFileName(resolved), altText),
                new P.NonVisualPictureDrawingProperties(new A.PictureLocks { NoChangeAspect = true }),
                CreateMediaApplicationProperties(new A.VideoFromFile { Link = videoRel.Id }, mediaRel.Id)),
            new P.BlipFill(
                new A.Blip { Embed = placeholderImageRelId },
                new A.Stretch(new A.FillRectangle())),
            new P.ShapeProperties(
                new A.Transform2D(
                    new A.Offset { X = ToEmu(frame.X), Y = ToEmu(frame.Y) },
                    new A.Extents { Cx = ToEmu(frame.Width), Cy = ToEmu(frame.Height) }),
                new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle }));

        context.ShapeTree.Append(picture);
    }

    private static void AddAudio(SlideRenderContext context, Rect frame, string source, string altText)
    {
        if (!TryResolveMediaSource(context, frame, source, "audio", out var resolved))
        {
            return;
        }

        var ext = IOPath.GetExtension(resolved).ToLowerInvariant();
        (string ContentType, string Extension)? mediaPartInfo = ext switch
        {
            ".mp3" => (ContentType: "audio/mp3", Extension: ".mp3"),
            ".wav" => (ContentType: "audio/wav", Extension: ".wav"),
            ".m4a" => (ContentType: "audio/mp4", Extension: ".m4a"),
            _ => null,
        };

        if (mediaPartInfo is null)
        {
            AddTextShape(context, frame, $"Unsupported audio format: {source}", context.Theme.Body);
            return;
        }

        var mediaDataPart = context.SlidePart.OpenXmlPackage.CreateMediaDataPart(mediaPartInfo.Value.ContentType, mediaPartInfo.Value.Extension);
        using (var audioStream = File.OpenRead(resolved))
        {
            mediaDataPart.FeedData(audioStream);
        }

        var audioRel = context.SlidePart.AddAudioReferenceRelationship(mediaDataPart);
        var mediaRel = context.SlidePart.AddMediaReferenceRelationship(mediaDataPart);
        var placeholderImageRelId = AddMediaPlaceholderImage(context.SlidePart);

        // Position a small audio icon shape in the center of the frame.
        var iconSize = 60.0;
        var iconX = frame.X + ((frame.Width - iconSize) / 2);
        var iconY = frame.Y + ((frame.Height - iconSize) / 2);

        var picture = new P.Picture(
            new P.NonVisualPictureProperties(
                CreateMediaDrawingProperties(context.NextShapeId(), IOPath.GetFileName(resolved), altText),
                new P.NonVisualPictureDrawingProperties(new A.PictureLocks { NoChangeAspect = true }),
                CreateMediaApplicationProperties(new A.AudioFromFile { Link = audioRel.Id }, mediaRel.Id)),
            new P.BlipFill(
                new A.Blip { Embed = placeholderImageRelId },
                new A.Stretch(new A.FillRectangle())),
            new P.ShapeProperties(
                new A.Transform2D(
                    new A.Offset { X = ToEmu(iconX), Y = ToEmu(iconY) },
                    new A.Extents { Cx = ToEmu(iconSize), Cy = ToEmu(iconSize) }),
                new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle }));

        context.ShapeTree.Append(picture);
    }

    private static P.NonVisualDrawingProperties CreateMediaDrawingProperties(uint shapeId, string name, string altText)
    {
        var drawingProperties = new P.NonVisualDrawingProperties
        {
            Id = shapeId,
            Name = name,
            Description = altText,
        };

        // PowerPoint uses this action marker to open the embedded media on click.
        drawingProperties.Append(new A.HyperlinkOnClick { Id = string.Empty, Action = "ppaction://media" });
        return drawingProperties;
    }

    private static P.ApplicationNonVisualDrawingProperties CreateMediaApplicationProperties(DocumentFormat.OpenXml.OpenXmlElement mediaFileElement, string mediaEmbedRelationshipId)
    {
        var extension = new P.ApplicationNonVisualDrawingPropertiesExtension
        {
            Uri = "{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}",
        };

        var media = new Media { Embed = mediaEmbedRelationshipId };
        media.AddNamespaceDeclaration("p14", "http://schemas.microsoft.com/office/powerpoint/2010/main");
        extension.Append(media);

        return new P.ApplicationNonVisualDrawingProperties(
            mediaFileElement,
            new P.ApplicationNonVisualDrawingPropertiesExtensionList(extension));
    }

    private static string AddMediaPlaceholderImage(SlidePart slidePart)
    {
        var imagePart = slidePart.AddImagePart(ImagePartType.Png);
        using var imageStream = new MemoryStream(MediaPlaceholderImage, writable: false);
        imagePart.FeedData(imageStream);
        return slidePart.GetIdOfPart(imagePart);
    }

    private static bool TryResolveMediaSource(SlideRenderContext context, Rect frame, string source, string mediaKind, out string resolved)
    {
        resolved = string.Empty;

        var candidate = ResolvePath(context.SourceDirectory, source, context.RemoteAssets, out var resolveError);
        if (candidate is null || !File.Exists(candidate))
        {
            var errorText = resolveError is not null
                ? $"Missing {mediaKind}: {source} ({resolveError})"
                : string.IsNullOrWhiteSpace(source) ? $"Missing {mediaKind}" : $"Missing {mediaKind}: {source}";
            AddTextShape(context, frame, errorText, context.Theme.Body);
            return false;
        }

        resolved = candidate;
        return true;
    }

    private static void AddHeaderFooterAndPageNumber(SlideRenderContext context, SlideStyle style, TextStyle bodyStyle, int slideNumber)
    {
        // Slide dimensions in points: width ≈ 960pt, height ≈ 540pt.
        const double slideWidth = SlideWidthEmu / (double)LayoutScale;
        const double slideHeight = SlideHeightEmu / (double)LayoutScale;
        const double marginX = 30.0;
        const double footerY = slideHeight - 20.0;
        const double footerHeight = 18.0;
        const double headerY = 4.0;
        const double headerHeight = 18.0;
        const double pageNumWidth = 60.0;

        var footerStyle = new TextStyle(10, bodyStyle.Color, bodyStyle.FontFamily, false);

        if (!context.UseTemplateStyle && !string.IsNullOrWhiteSpace(style.Header))
        {
            var headerWidth = slideWidth - (marginX * 2);
            AddTextShape(context, new Rect(marginX, headerY, headerWidth, headerHeight), style.Header!, footerStyle);
        }

        if (!context.UseTemplateStyle && !string.IsNullOrWhiteSpace(style.Footer))
        {
            var footerWidth = style.Paginate == true
                ? slideWidth - (marginX * 2) - pageNumWidth - 8.0
                : slideWidth - (marginX * 2);
            AddTextShape(context, new Rect(marginX, footerY, footerWidth, footerHeight), style.Footer!, footerStyle);
        }

        // For template-bound slides, rely on the template's own sldNum placeholder for slide
        // numbering and styling; emitting an explicit standalone number shape would duplicate
        // the counter and force the default MarpToPptx theme colors onto the slide number.
        if (!context.UseTemplateStyle && style.Paginate == true)
        {
            var pageNumX = slideWidth - marginX - pageNumWidth;
            var fieldId = Guid.NewGuid().ToString("B").ToUpperInvariant();
            var fieldRunProperties = new A.RunProperties { Language = context.Language, FontSize = (int)Math.Round(footerStyle.FontSize * 100) };
            fieldRunProperties.Append(new A.SolidFill(new A.RgbColorModelHex { Val = NormalizeColor(footerStyle.Color) }));
            fieldRunProperties.Append(new A.LatinFont { Typeface = footerStyle.FontFamily });

            var field = new A.Field(
                fieldRunProperties,
                new A.Text(slideNumber.ToString(System.Globalization.CultureInfo.InvariantCulture)))
            {
                Id = fieldId,
                Type = "slidenum",
            };

            var endRunProperties = new A.EndParagraphRunProperties { Language = context.Language, FontSize = (int)Math.Round(footerStyle.FontSize * 100) };
            endRunProperties.Append(new A.SolidFill(new A.RgbColorModelHex { Val = NormalizeColor(footerStyle.Color) }));
            endRunProperties.Append(new A.LatinFont { Typeface = footerStyle.FontFamily });

            var paragraphProperties = new A.ParagraphProperties { Alignment = A.TextAlignmentTypeValues.Right };
            var paragraph = new A.Paragraph(paragraphProperties, field, endRunProperties);

            context.ShapeTree.Append(CreateTextShape(
                context.NextShapeId(),
                "Slide Number",
                new Rect(pageNumX, footerY, pageNumWidth, footerHeight),
                [paragraph],
                noFill: true,
                fillColor: null,
                lineColor: null));
        }
    }

    private static (double X, double Y, double Width, double Height) CalculateImagePlacement(Rect frame, string imagePath, bool useFullBleed, double xAlign = 0.5, double yAlign = 0.5, double? explicitWidth = null, double? explicitHeight = null, double? sizePercent = null)
    {
        // --- Explicit / percentage sizing path ---
        // When any Marpit sizing directive is present, bypass the normal fit-to-frame logic
        // and compute dimensions directly from the requested size, preserving aspect ratio when
        // only one dimension is specified. The image is centred within the allocated frame.
        if (explicitWidth.HasValue || explicitHeight.HasValue || sizePercent.HasValue)
        {
            if (!ImageMetadataReader.TryReadSize(imagePath, out var pw, out var ph) || pw <= 0 || ph <= 0)
            {
                // No size metadata. When both dimensions are explicitly specified, honour them
                // without needing the intrinsic image size. For single-axis or percentage sizing
                // the aspect ratio is required, so fall back to the frame dimensions.
                if (explicitWidth.HasValue && explicitHeight.HasValue)
                {
                    return (
                        frame.X + (frame.Width - explicitWidth.Value) * xAlign,
                        frame.Y + (frame.Height - explicitHeight.Value) * yAlign,
                        explicitWidth.Value,
                        explicitHeight.Value);
                }

                return (frame.X, frame.Y, frame.Width, frame.Height);
            }

            var imageAspect = (double)pw / ph;
            double finalWidth, finalHeight;

            if (explicitWidth.HasValue && explicitHeight.HasValue)
            {
                // Both axes specified: use them verbatim (may distort aspect ratio, Marpit-compatible).
                finalWidth = explicitWidth.Value;
                finalHeight = explicitHeight.Value;
            }
            else if (explicitWidth.HasValue)
            {
                finalWidth = explicitWidth.Value;
                finalHeight = finalWidth / imageAspect;
            }
            else if (explicitHeight.HasValue)
            {
                finalHeight = explicitHeight.Value;
                finalWidth = finalHeight * imageAspect;
            }
            else
            {
                // Percentage sizing: N% of the full slide width.
                const double slideWidth = SlideWidthEmu / (double)LayoutScale;
                finalWidth = slideWidth * (sizePercent!.Value / 100.0);
                finalHeight = finalWidth / imageAspect;
            }

            // Centre the image within the allocated frame, honoring alignment even when oversized.
            var cx = frame.X + (frame.Width - finalWidth) * xAlign;
            var cy = frame.Y + (frame.Height - finalHeight) * yAlign;
            return (cx, cy, finalWidth, finalHeight);
        }

        // --- Default fit-to-frame path (unchanged) ---
        if (!ImageMetadataReader.TryReadSize(imagePath, out var pixelWidth, out var pixelHeight) || pixelWidth <= 0 || pixelHeight <= 0)
        {
            return (frame.X, frame.Y, frame.Width, frame.Height);
        }

        var aspect = (double)pixelWidth / pixelHeight;
        var frameAspect = frame.Width / frame.Height;

        if (useFullBleed)
        {
            if (aspect > frameAspect)
            {
                var scaledWidth = frame.Height * aspect;
                var overflow = scaledWidth - frame.Width;
                return (frame.X - overflow * xAlign, frame.Y, scaledWidth, frame.Height);
            }

            var scaledHeight = frame.Width / aspect;
            var overflowY = scaledHeight - frame.Height;
            return (frame.X, frame.Y - overflowY * yAlign, frame.Width, scaledHeight);
        }

        if (aspect > frameAspect)
        {
            var fittedHeight = frame.Width / aspect;
            var gapY = frame.Height - fittedHeight;
            return (frame.X, frame.Y + gapY * yAlign, frame.Width, fittedHeight);
        }

        var fittedWidth = frame.Height * aspect;
        var gapX = frame.Width - fittedWidth;
        return (frame.X + gapX * xAlign, frame.Y, fittedWidth, frame.Height);
    }

    private static string? ResolvePath(string? sourceDirectory, string source, RemoteAssetResolver? remoteAssets, out string? errorMessage)
    {
        errorMessage = null;

        if (string.IsNullOrWhiteSpace(source))
        {
            return null;
        }

        if (Uri.TryCreate(source, UriKind.Absolute, out var uri) && !uri.IsFile)
        {
            if (uri.Scheme is "http" or "https" && remoteAssets is not null)
            {
                return remoteAssets.Resolve(source, out errorMessage);
            }

            if (uri.Scheme is "http" or "https")
            {
                errorMessage = "remote assets are disabled";
            }

            return null;
        }

        if (IOPath.IsPathFullyQualified(source))
        {
            return source;
        }

        return string.IsNullOrWhiteSpace(sourceDirectory)
            ? IOPath.GetFullPath(source)
            : IOPath.GetFullPath(IOPath.Combine(sourceDirectory, source));
    }

    private static P.Shape CreateRectangleShape(uint shapeId, string name, Rect frame, string fillColor, string text, double fontSize, bool bold, bool noFill, bool noOutline)
        => CreateTextShape(
            shapeId,
            name,
            frame,
            [CreateParagraph(text, new TextStyle(fontSize, "#000000", "Aptos", bold), null, false, 1)],
            noFill,
            noFill ? null : fillColor,
            noOutline ? null : fillColor);

    private static P.Shape CreateTextShape(uint shapeId, string name, Rect frame, IEnumerable<A.Paragraph> paragraphs, bool noFill, string? fillColor, string? lineColor)
    {
        var shapeProperties = new P.ShapeProperties(
            new A.Transform2D(
                new A.Offset { X = ToEmu(frame.X), Y = ToEmu(frame.Y) },
                new A.Extents { Cx = ToEmu(frame.Width), Cy = ToEmu(frame.Height) }),
            new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle });

        if (noFill)
        {
            shapeProperties.Append(new A.NoFill());
        }
        else if (!string.IsNullOrWhiteSpace(fillColor))
        {
            shapeProperties.Append(new A.SolidFill(new A.RgbColorModelHex { Val = fillColor }));
        }

        shapeProperties.Append(string.IsNullOrWhiteSpace(lineColor)
            ? new A.Outline(new A.NoFill())
            : new A.Outline(new A.SolidFill(new A.RgbColorModelHex { Val = lineColor })));

        var textBody = new P.TextBody(
            new A.BodyProperties { Wrap = A.TextWrappingValues.Square, VerticalOverflow = A.TextVerticalOverflowValues.Overflow },
            new A.ListStyle());

        foreach (var paragraph in paragraphs)
        {
            textBody.Append(paragraph.CloneNode(true));
        }

        return new P.Shape(
            new P.NonVisualShapeProperties(
                new P.NonVisualDrawingProperties { Id = shapeId, Name = name },
                new P.NonVisualShapeDrawingProperties(new A.ShapeLocks { NoGrouping = true }),
                new P.ApplicationNonVisualDrawingProperties()),
            shapeProperties,
            textBody);
    }

    private static A.Paragraph CreateParagraph(string text, TextStyle style, int? level, bool ordered, int orderNumber, string language = "en-US")
    {
        var paragraph = new A.Paragraph();

        if (level is not null)
        {
            var paragraphProperties = new A.ParagraphProperties();
            paragraphProperties.Level = level.Value;
            if (ordered)
            {
                paragraphProperties.Append(new A.AutoNumberedBullet { Type = A.TextAutoNumberSchemeValues.ArabicPeriod, StartAt = orderNumber });
            }
            else
            {
                paragraphProperties.Append(new A.CharacterBullet { Char = "•" });
            }

            paragraph.Append(paragraphProperties);
        }
        else if (style.LineHeight.HasValue)
        {
            var paragraphProperties = new A.ParagraphProperties();
            var lineSpacingValue = (int)Math.Round(style.LineHeight.Value * 100000);
            paragraphProperties.Append(new A.LineSpacing(new A.SpacingPercent { Val = lineSpacingValue }));
            paragraph.Append(paragraphProperties);
        }

        if (!string.IsNullOrEmpty(text))
        {
            var runProperties = new A.RunProperties
            {
                Language = language,
                FontSize = (int)Math.Round(style.FontSize * 100),
                Bold = style.Bold,
            };
            if (style.LetterSpacing.HasValue)
            {
                runProperties.Spacing = (int)Math.Round(style.LetterSpacing.Value * 100);
            }

            runProperties.Append(new A.SolidFill(new A.RgbColorModelHex { Val = NormalizeColor(style.Color) }));
            runProperties.Append(new A.LatinFont { Typeface = style.FontFamily });

            var displayText = ApplyTextTransform(text, style.TextTransform);
            paragraph.Append(new A.Run(runProperties, new A.Text(displayText)));
        }

        paragraph.Append(new A.EndParagraphRunProperties { Language = language, FontSize = (int)Math.Round(style.FontSize * 100) });
        return paragraph;
    }

    private static A.Paragraph CreateParagraphFromSpans(
        IReadOnlyList<InlineSpan> spans,
        TextStyle style,
        TextStyle? codeStyle,
        SlidePart? slidePart,
        int? level,
        bool ordered,
        int orderNumber,
        string language = "en-US",
        bool forceItalic = false)
    {
        var paragraph = new A.Paragraph();

        if (level is not null)
        {
            var paragraphProperties = new A.ParagraphProperties();
            paragraphProperties.Level = level.Value;
            if (ordered)
            {
                paragraphProperties.Append(new A.AutoNumberedBullet { Type = A.TextAutoNumberSchemeValues.ArabicPeriod, StartAt = orderNumber });
            }
            else
            {
                paragraphProperties.Append(new A.CharacterBullet { Char = "•" });
            }

            paragraph.Append(paragraphProperties);
        }
        else if (style.LineHeight.HasValue)
        {
            var paragraphProperties = new A.ParagraphProperties();
            var lineSpacingValue = (int)Math.Round(style.LineHeight.Value * 100000);
            paragraphProperties.Append(new A.LineSpacing(new A.SpacingPercent { Val = lineSpacingValue }));
            paragraph.Append(paragraphProperties);
        }

        foreach (var span in spans.Where(s => s.Text.Length > 0))
        {
            if (span.Text == "\n")
            {
                paragraph.Append(new A.Break());
                continue;
            }

            var isCode = span.Code && codeStyle is not null;
            var fontFamily = isCode ? codeStyle!.FontFamily : style.FontFamily;
            var color = isCode ? NormalizeColor(codeStyle!.Color) : NormalizeColor(style.Color);

            var runProperties = new A.RunProperties
            {
                Language = language,
                FontSize = (int)Math.Round(style.FontSize * 100),
                Bold = span.Bold || style.Bold,
            };
            if (forceItalic || span.Italic)
            {
                runProperties.Italic = true;
            }

            if (span.Strikethrough)
            {
                runProperties.Strike = A.TextStrikeValues.SingleStrike;
            }

            if (style.LetterSpacing.HasValue)
            {
                runProperties.Spacing = (int)Math.Round(style.LetterSpacing.Value * 100);
            }

            runProperties.Append(new A.SolidFill(new A.RgbColorModelHex { Val = color }));
            runProperties.Append(new A.LatinFont { Typeface = fontFamily });

            if (span.HyperlinkUrl is not null && slidePart is not null &&
                Uri.TryCreate(span.HyperlinkUrl, UriKind.Absolute, out var hlinkUri))
            {
                var hlinkRel = slidePart.AddHyperlinkRelationship(hlinkUri, true);
                runProperties.Append(new A.HyperlinkOnClick { Id = hlinkRel.Id });
            }

            var displayText = ApplyTextTransform(span.Text, style.TextTransform);
            paragraph.Append(new A.Run(runProperties, new A.Text(displayText)));
        }

        paragraph.Append(new A.EndParagraphRunProperties { Language = language, FontSize = (int)Math.Round(style.FontSize * 100) });
        return paragraph;
    }

    /// <summary>
    /// Splits a flat span list into paragraph groups, using spans whose <c>Text</c> equals
    /// <c>"\n"</c> as paragraph-break markers.
    /// </summary>
    private static IReadOnlyList<IReadOnlyList<InlineSpan>> SplitSpansIntoParagraphs(IReadOnlyList<InlineSpan> spans)
    {
        var result = new List<List<InlineSpan>>();
        var current = new List<InlineSpan>();

        foreach (var span in spans)
        {
            if (span.Text == "\n")
            {
                result.Add(current);
                current = new List<InlineSpan>();
            }
            else
            {
                current.Add(span);
            }
        }

        result.Add(current);
        return result;
    }

    private static string ApplyTextTransform(string text, string? textTransform)
        => textTransform switch
        {
            "uppercase" => text.ToUpperInvariant(),
            "lowercase" => text.ToLowerInvariant(),
            // ToTitleCase capitalises the first letter of each word, which matches CSS capitalize intent.
            // Unlike CSS, it may downcase other letters for some casing-sensitive locales.
            "capitalize" => System.Globalization.CultureInfo.InvariantCulture.TextInfo.ToTitleCase(text.ToLowerInvariant()),
            _ => text,
        };

    private static P.NonVisualGroupShapeProperties CreateRootGroupShapeProperties()
        => new(
            new P.NonVisualDrawingProperties { Id = 1U, Name = string.Empty },
            new P.NonVisualGroupShapeDrawingProperties(),
            new P.ApplicationNonVisualDrawingProperties());

    private static P.Shape CreatePlaceholderShape(uint shapeId, string name, P.PlaceholderValues? placeholderType, uint? index = null, Rect? frame = null)
    {
        var placeholder = placeholderType is null
            ? new P.PlaceholderShape()
            : new P.PlaceholderShape { Type = placeholderType };

        if (index is not null)
        {
            placeholder.Index = index;
        }

        var appProperties = new P.ApplicationNonVisualDrawingProperties(placeholder);

        var shapeProperties = frame is Rect frameValue
            ? new P.ShapeProperties(
                new A.Transform2D(
                    new A.Offset { X = ToEmu(frameValue.X), Y = ToEmu(frameValue.Y) },
                    new A.Extents { Cx = ToEmu(frameValue.Width), Cy = ToEmu(frameValue.Height) }),
                new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle })
            : new P.ShapeProperties();

        return new P.Shape(
            new P.NonVisualShapeProperties(
                new P.NonVisualDrawingProperties { Id = shapeId, Name = name },
                new P.NonVisualShapeDrawingProperties(new A.ShapeLocks { NoGrouping = true }),
                appProperties),
            shapeProperties,
            new P.TextBody(
                new A.BodyProperties(),
                new A.ListStyle(),
                new A.Paragraph(new A.EndParagraphRunProperties())));
    }

    private static A.Theme CreateTheme()
        => new()
        {
            Name = "MarpToPptx Theme",
            ThemeElements = new A.ThemeElements(
                new A.ColorScheme(
                    new A.Dark1Color(new A.SystemColor { Val = A.SystemColorValues.WindowText, LastColor = "000000" }),
                    new A.Light1Color(new A.SystemColor { Val = A.SystemColorValues.Window, LastColor = "FFFFFF" }),
                    new A.Dark2Color(new A.RgbColorModelHex { Val = "1F2937" }),
                    new A.Light2Color(new A.RgbColorModelHex { Val = "F8FAFC" }),
                    new A.Accent1Color(new A.RgbColorModelHex { Val = "0F766E" }),
                    new A.Accent2Color(new A.RgbColorModelHex { Val = "2563EB" }),
                    new A.Accent3Color(new A.RgbColorModelHex { Val = "F59E0B" }),
                    new A.Accent4Color(new A.RgbColorModelHex { Val = "DC2626" }),
                    new A.Accent5Color(new A.RgbColorModelHex { Val = "7C3AED" }),
                    new A.Accent6Color(new A.RgbColorModelHex { Val = "0891B2" }),
                    new A.Hyperlink(new A.RgbColorModelHex { Val = "2563EB" }),
                    new A.FollowedHyperlinkColor(new A.RgbColorModelHex { Val = "7C3AED" }))
                { Name = "MarpToPptx" },
                new A.FontScheme(
                    new A.MajorFont(new A.LatinFont { Typeface = "Aptos Display" }, new A.EastAsianFont { Typeface = string.Empty }, new A.ComplexScriptFont { Typeface = string.Empty }),
                    new A.MinorFont(new A.LatinFont { Typeface = "Aptos" }, new A.EastAsianFont { Typeface = string.Empty }, new A.ComplexScriptFont { Typeface = string.Empty }))
                { Name = "MarpToPptx" },
                new A.FormatScheme(
                    new A.FillStyleList(
                        new A.SolidFill(new A.SchemeColor { Val = A.SchemeColorValues.PhColor }),
                        new A.GradientFill(
                            new A.GradientStopList(
                                new A.GradientStop(
                                    new A.SchemeColor(
                                        new A.Tint { Val = 50000 },
                                        new A.SaturationModulation { Val = 300000 })
                                    { Val = A.SchemeColorValues.PhColor })
                                { Position = 0 },
                                new A.GradientStop(
                                    new A.SchemeColor(
                                        new A.Tint { Val = 37000 },
                                        new A.SaturationModulation { Val = 300000 })
                                    { Val = A.SchemeColorValues.PhColor })
                                { Position = 35000 },
                                new A.GradientStop(
                                    new A.SchemeColor(
                                        new A.Tint { Val = 15000 },
                                        new A.SaturationModulation { Val = 350000 })
                                    { Val = A.SchemeColorValues.PhColor })
                                { Position = 100000 }),
                            new A.LinearGradientFill { Angle = 16200000, Scaled = true }),
                        new A.NoFill(),
                        new A.PatternFill(),
                        new A.GroupFill()),
                    new A.LineStyleList(
                        CreateThemeOutline(),
                        CreateThemeOutline(),
                        CreateThemeOutline()),
                    new A.EffectStyleList(
                        CreateThemeEffectStyle(),
                        CreateThemeEffectStyle(),
                        CreateThemeEffectStyle()),
                    new A.BackgroundFillStyleList(
                        new A.SolidFill(new A.SchemeColor { Val = A.SchemeColorValues.PhColor }),
                        new A.GradientFill(
                            new A.GradientStopList(
                                new A.GradientStop(
                                    new A.SchemeColor(
                                        new A.Tint { Val = 50000 },
                                        new A.SaturationModulation { Val = 300000 })
                                    { Val = A.SchemeColorValues.PhColor })
                                { Position = 0 },
                                new A.GradientStop(
                                    new A.SchemeColor(
                                        new A.Tint { Val = 50000 },
                                        new A.SaturationModulation { Val = 300000 })
                                    { Val = A.SchemeColorValues.PhColor })
                                { Position = 50000 },
                                new A.GradientStop(
                                    new A.SchemeColor(
                                        new A.Tint { Val = 50000 },
                                        new A.SaturationModulation { Val = 300000 })
                                    { Val = A.SchemeColorValues.PhColor })
                                { Position = 100000 }),
                            new A.LinearGradientFill { Angle = 16200000, Scaled = true }),
                        new A.GradientFill(
                            new A.GradientStopList(
                                new A.GradientStop(
                                    new A.SchemeColor(
                                        new A.Tint { Val = 50000 },
                                        new A.SaturationModulation { Val = 300000 })
                                    { Val = A.SchemeColorValues.PhColor })
                                { Position = 0 },
                                new A.GradientStop(
                                    new A.SchemeColor(
                                        new A.Tint { Val = 50000 },
                                        new A.SaturationModulation { Val = 300000 })
                                    { Val = A.SchemeColorValues.PhColor })
                                { Position = 100000 }),
                            new A.LinearGradientFill { Angle = 16200000, Scaled = true }),
                        new A.NoFill(),
                        new A.PatternFill(),
                        new A.GroupFill()))
                { Name = "MarpToPptx" }),
            ObjectDefaults = new A.ObjectDefaults(),
            ExtraColorSchemeList = new A.ExtraColorSchemeList(),
        };

    private static string GetPresentationTitle(SlideDeck deck)
        => SlideIdentityGenerator.GetPresentationTitle(deck);

    private static string GetSlideTitle(MarpToPptx.Core.Models.Slide slide)
        => SlideIdentityGenerator.GetSlideTitle(slide);

    private static XDocument CreateExtendedPropertiesDocument(SlideDeck deck)
    {
        XNamespace ep = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";
        XNamespace vt = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes";

        var slideTitles = deck.Slides.Select(GetSlideTitle).ToList();
        var titlesOfParts = new List<string> { "Aptos", "Aptos Display", "MarpToPptx Theme" };
        titlesOfParts.AddRange(slideTitles);

        return new XDocument(
            new XDeclaration("1.0", "UTF-8", "yes"),
            new XElement(
                ep + "Properties",
                new XAttribute(XNamespace.Xmlns + "vt", vt),
                new XElement(ep + "TotalTime", 0),
                new XElement(ep + "Words", 0),
                new XElement(ep + "Application", "Microsoft Office PowerPoint"),
                new XElement(ep + "PresentationFormat", "On-screen Show (16:9)"),
                new XElement(ep + "Paragraphs", 0),
                new XElement(ep + "Slides", slideTitles.Count),
                new XElement(ep + "Notes", 0),
                new XElement(ep + "HiddenSlides", 0),
                new XElement(ep + "MMClips", 0),
                new XElement(ep + "ScaleCrop", "false"),
                new XElement(
                    ep + "HeadingPairs",
                    new XElement(
                        vt + "vector",
                        new XAttribute("size", 6),
                        new XAttribute("baseType", "variant"),
                        CreateVariantString(vt, "Fonts Used"),
                        CreateVariantInt(vt, 2),
                        CreateVariantString(vt, "Theme"),
                        CreateVariantInt(vt, 1),
                        CreateVariantString(vt, "Slide Titles"),
                        CreateVariantInt(vt, slideTitles.Count))),
                new XElement(
                    ep + "TitlesOfParts",
                    new XElement(
                        vt + "vector",
                        new XAttribute("size", titlesOfParts.Count),
                        new XAttribute("baseType", "lpstr"),
                        titlesOfParts.Select(title => new XElement(vt + "lpstr", title)))),
                new XElement(ep + "Company", "Created by MarpToPptx"),
                new XElement(ep + "LinksUpToDate", "false"),
                new XElement(ep + "SharedDoc", "false"),
                new XElement(ep + "HyperlinksChanged", "false"),
                new XElement(ep + "AppVersion", "16.0000")));
    }

    private static XDocument CreateCorePropertiesDocument(SlideDeck deck, DateTime now)
    {
        XNamespace cp = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
        XNamespace dc = "http://purl.org/dc/elements/1.1/";
        XNamespace dcterms = "http://purl.org/dc/terms/";
        XNamespace dcmitype = "http://purl.org/dc/dcmitype/";
        XNamespace xsi = "http://www.w3.org/2001/XMLSchema-instance";

        var coreProperties = new XElement(
            cp + "coreProperties",
            new XAttribute(XNamespace.Xmlns + "cp", cp),
            new XAttribute(XNamespace.Xmlns + "dc", dc),
            new XAttribute(XNamespace.Xmlns + "dcterms", dcterms),
            new XAttribute(XNamespace.Xmlns + "dcmitype", dcmitype),
            new XAttribute(XNamespace.Xmlns + "xsi", xsi),
            new XElement(dc + "title", GetPresentationTitle(deck)),
            new XElement(dc + "subject", "PowerPoint Presentation"),
            new XElement(dc + "creator", "MarpToPptx"),
            new XElement(cp + "lastModifiedBy", "MarpToPptx"),
            new XElement(cp + "revision", "1"),
            new XElement(dcterms + "created", new XAttribute(xsi + "type", "dcterms:W3CDTF"), now.ToString("yyyy-MM-ddTHH:mm:ssZ", CultureInfo.InvariantCulture)),
            new XElement(dcterms + "modified", new XAttribute(xsi + "type", "dcterms:W3CDTF"), now.ToString("yyyy-MM-ddTHH:mm:ssZ", CultureInfo.InvariantCulture)));

        if (deck.Language is not null)
        {
            coreProperties.Add(new XElement(dc + "language", deck.Language));
        }

        return new XDocument(
            new XDeclaration("1.0", "UTF-8", "yes"),
            coreProperties);
    }

    private static XElement CreateVariantString(XNamespace variantNamespace, string value)
        => new(variantNamespace + "variant", new XElement(variantNamespace + "lpstr", value));

    private static XElement CreateVariantInt(XNamespace variantNamespace, int value)
        => new(variantNamespace + "variant", new XElement(variantNamespace + "i4", value));

    private static XDocument CreateViewPropertiesDocument()
    {
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
        XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

        return new XDocument(
            new XDeclaration("1.0", "UTF-8", "yes"),
            new XElement(
                p + "viewPr",
                new XAttribute(XNamespace.Xmlns + "a", a),
                new XAttribute(XNamespace.Xmlns + "r", r),
                new XElement(
                    p + "normalViewPr",
                    new XAttribute("horzBarState", "maximized"),
                    new XElement(p + "restoredLeft", new XAttribute("sz", "15611")),
                    new XElement(p + "restoredTop", new XAttribute("sz", "94610"))),
                new XElement(
                    p + "slideViewPr",
                    new XElement(
                        p + "cSldViewPr",
                        new XAttribute("snapToGrid", "0"),
                        new XAttribute("snapToObjects", "1"),
                        new XElement(
                            p + "cViewPr",
                            new XAttribute("varScale", "1"),
                            new XElement(
                                p + "scale",
                                new XElement(a + "sx", new XAttribute("n", "136"), new XAttribute("d", "100")),
                                new XElement(a + "sy", new XAttribute("n", "136"), new XAttribute("d", "100"))),
                            new XElement(p + "origin", new XAttribute("x", "216"), new XAttribute("y", "312"))),
                        new XElement(p + "guideLst"))),
                new XElement(
                    p + "notesTextViewPr",
                    new XElement(
                        p + "cViewPr",
                        new XElement(
                            p + "scale",
                            new XElement(a + "sx", new XAttribute("n", "1"), new XAttribute("d", "1")),
                            new XElement(a + "sy", new XAttribute("n", "1"), new XAttribute("d", "1"))),
                        new XElement(p + "origin", new XAttribute("x", "0"), new XAttribute("y", "0")))),
                new XElement(p + "gridSpacing", new XAttribute("cx", "76200"), new XAttribute("cy", "76200"))));
    }

    private static void WriteXmlPart(OpenXmlPart part, XDocument document)
    {
        using var stream = part.GetStream(FileMode.Create, FileAccess.Write);
        document.Save(stream);
    }

    private static void NormalizePackage(string outputPath)
    {
        using var archive = ZipFile.Open(outputPath, ZipArchiveMode.Update);
        NormalizeContentTypes(archive);
        NormalizeRelationships(archive);
    }

    private static void NormalizeContentTypes(ZipArchive archive)
    {
        var entry = archive.GetEntry("[Content_Types].xml");
        if (entry is null)
        {
            return;
        }

        XNamespace ct = "http://schemas.openxmlformats.org/package/2006/content-types";
        XDocument document;
        using (var stream = entry.Open())
        {
            document = XDocument.Load(stream);
        }

        var root = document.Root;
        if (root is null)
        {
            return;
        }

        foreach (var defaultElement in root.Elements(ct + "Default").Where(element => (string?)element.Attribute("Extension") == "xml").ToList())
        {
            defaultElement.Remove();
        }

        root.AddFirst(new XElement(ct + "Default", new XAttribute("Extension", "xml"), new XAttribute("ContentType", "application/xml")));

        if (!root.Elements(ct + "Override").Any(element => (string?)element.Attribute("PartName") == "/ppt/presentation.xml"))
        {
            root.Add(new XElement(
                ct + "Override",
                new XAttribute("PartName", "/ppt/presentation.xml"),
                new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml")));
        }

        ReplaceArchiveEntry(archive, entry.FullName, document);
    }

    private static void NormalizeRelationships(ZipArchive archive)
    {
        foreach (var entry in archive.Entries.Where(static entry => entry.FullName.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)).ToList())
        {
            XDocument document;
            using (var stream = entry.Open())
            {
                document = XDocument.Load(stream);
            }

            var root = document.Root;
            if (root is null)
            {
                continue;
            }

            var sourcePartPath = GetRelationshipSourcePartPath(entry.FullName);
            var changed = false;
            foreach (var relationship in root.Elements().Where(element => element.Name.LocalName == "Relationship"))
            {
                var target = relationship.Attribute("Target")?.Value;
                var targetMode = relationship.Attribute("TargetMode")?.Value;
                if (string.IsNullOrWhiteSpace(target) || string.Equals(targetMode, "External", StringComparison.OrdinalIgnoreCase) || !target.StartsWith("/", StringComparison.Ordinal))
                {
                    continue;
                }

                relationship.SetAttributeValue("Target", MakeRelativeTarget(sourcePartPath, target));
                changed = true;
            }

            if (changed)
            {
                ReplaceArchiveEntry(archive, entry.FullName, document);
            }
        }
    }

    private static string GetRelationshipSourcePartPath(string relationshipPath)
    {
        if (string.Equals(relationshipPath, "_rels/.rels", StringComparison.OrdinalIgnoreCase))
        {
            return "/";
        }

        var marker = "/_rels/";
        var markerIndex = relationshipPath.LastIndexOf(marker, StringComparison.OrdinalIgnoreCase);
        if (markerIndex < 0)
        {
            return "/";
        }

        var directory = relationshipPath[..markerIndex];
        var fileName = relationshipPath[(markerIndex + marker.Length)..];
        return $"/{directory}/{fileName[..^5]}";
    }

    private static string MakeRelativeTarget(string sourcePartPath, string absoluteTarget)
    {
        if (sourcePartPath == "/")
        {
            return absoluteTarget.TrimStart('/');
        }

        var sourceDirectory = sourcePartPath[..(sourcePartPath.LastIndexOf('/') + 1)];
        var baseUri = new Uri($"https://package{sourceDirectory}", UriKind.Absolute);
        var targetUri = new Uri($"https://package{absoluteTarget}", UriKind.Absolute);
        return Uri.UnescapeDataString(baseUri.MakeRelativeUri(targetUri).ToString());
    }

    private static void ReplaceArchiveEntry(ZipArchive archive, string entryName, XDocument document)
    {
        archive.GetEntry(entryName)?.Delete();
        var replacement = archive.CreateEntry(entryName);
        using var stream = replacement.Open();
        document.Save(stream);
    }

    private static string GetNextRelationshipId(OpenXmlPartContainer container)
    {
        var usedIds = container.Parts
            .Select(part => part.RelationshipId)
            .Where(static id => id.StartsWith("rId", StringComparison.Ordinal))
            .Select(static id => int.TryParse(id[3..], out var value) ? value : 0)
            .Where(static value => value > 0)
            .ToHashSet();

        var next = 1;
        while (usedIds.Contains(next))
        {
            next++;
        }

        return $"rId{next}";
    }

    private static void EnsureRelationshipId(OpenXmlPartContainer container, OpenXmlPart part, string relationshipId)
    {
        if (container.GetIdOfPart(part) == relationshipId)
        {
            return;
        }

        if (container.Parts.Any(existingPart =>
            string.Equals(existingPart.RelationshipId, relationshipId, StringComparison.Ordinal) &&
            !ReferenceEquals(existingPart.OpenXmlPart, part)))
        {
            return;
        }

        container.ChangeIdOfPart(part, relationshipId);
    }

    private static A.Outline CreateThemeOutline()
        => new(
            new A.SolidFill(
                new A.SchemeColor(
                    new A.Shade { Val = 95000 },
                    new A.SaturationModulation { Val = 105000 })
                { Val = A.SchemeColorValues.PhColor }),
            new A.PresetDash { Val = A.PresetLineDashValues.Solid })
        {
            Width = 9525,
            CapType = A.LineCapValues.Flat,
            CompoundLineType = A.CompoundLineValues.Single,
            Alignment = A.PenAlignmentValues.Center,
        };

    private static A.EffectStyle CreateThemeEffectStyle()
        => new(
            new A.EffectList(
                new A.OuterShadow(
                    new A.RgbColorModelHex(
                        new A.Alpha { Val = 38000 })
                    { Val = "000000" })
                {
                    BlurRadius = 40000L,
                    Distance = 20000L,
                    Direction = 5400000,
                    RotateWithShape = false,
                }));

    private static void AppendSlideId(PresentationPart presentationPart, SlidePart slidePart)
    {
        var slideIdList = presentationPart.Presentation!.SlideIdList ??= new P.SlideIdList();
        uint nextId = slideIdList.Elements<P.SlideId>().Select(id => id.Id?.Value ?? 255U).DefaultIfEmpty(255U).Max() + 1;
        slideIdList.Append(new P.SlideId { Id = nextId, RelationshipId = presentationPart.GetIdOfPart(slidePart) });
    }

    private static long ToEmu(double value) => (long)Math.Round(value * LayoutScale);

    private static string NormalizeColor(string value)
    {
        if (string.IsNullOrWhiteSpace(value))
        {
            return "000000";
        }

        var trimmed = value.Trim().Trim('"', '\'');

        if (trimmed.StartsWith("rgb", StringComparison.OrdinalIgnoreCase))
        {
            return DiagramThemeFactory.NormalizeHexColor(trimmed, "#000000").TrimStart('#').ToUpperInvariant();
        }

        if (trimmed.StartsWith('#'))
        {
            trimmed = trimmed[1..];
        }

        if (trimmed.Length == 3)
        {
            trimmed = string.Concat(trimmed.Select(ch => new string(ch, 2)));
        }

        return trimmed.Length >= 6 ? trimmed[..6].ToUpperInvariant() : "000000";
    }

    private static string? GetImageContentType(string path)
    {
        var ext = IOPath.GetExtension(path).ToLowerInvariant();
        var typeFromExtension = ext switch
        {
            ".png" => "image/png",
            ".jpg" or ".jpeg" => "image/jpeg",
            ".gif" => "image/gif",
            ".bmp" => "image/bmp",
            ".tif" or ".tiff" => "image/tiff",
            ".svg" => "image/svg+xml",
            ".webp" => "image/webp",
            _ => null,
        };

        if (typeFromExtension is not null)
        {
            return typeFromExtension;
        }

        // Fall back to magic-byte detection for files without a recognized extension
        // (e.g. remote images downloaded to a .bin temp file).
        try
        {
            using var stream = File.OpenRead(path);
            return ImageMetadataReader.TryDetectContentType(stream);
        }
        catch
        {
            return null;
        }
    }

    private static void TraceUnsupportedSlideElement(ISlideElement element)
        => System.Diagnostics.Trace.TraceWarning(
            "No PPTX renderer is registered for slide element type '{0}'.",
            element.GetType().FullName);

    private sealed record TemplateTextParagraph(IReadOnlyList<InlineSpan> Spans, bool ForceBold, bool ForceItalic = false);

    private sealed record TemplateTextShapeCandidate(P.Shape Shape, long X, long Y, long Cx, long Cy);

    private sealed class SlideRenderContext(SlidePart slidePart, P.ShapeTree shapeTree, string? sourceDirectory, ThemeDefinition theme, RemoteAssetResolver? remoteAssets, bool useTemplateStyle, string language = "en-US", string? globalDiagramTheme = null)
    {
        private uint _shapeId = shapeTree.Descendants<P.NonVisualDrawingProperties>()
            .Select(properties => properties.Id?.Value ?? 0U)
            .DefaultIfEmpty(0U)
            .Max();

        public SlidePart SlidePart { get; } = slidePart;

        public P.ShapeTree ShapeTree { get; } = shapeTree;

        public string? SourceDirectory { get; } = sourceDirectory;

        public ThemeDefinition Theme { get; } = theme;

        public RemoteAssetResolver? RemoteAssets { get; } = remoteAssets;

        public bool UseTemplateStyle { get; } = useTemplateStyle;

        public string Language { get; } = language;

        public string? GlobalDiagramTheme { get; } = globalDiagramTheme;

        public uint NextShapeId() => ++_shapeId;
    }
}
