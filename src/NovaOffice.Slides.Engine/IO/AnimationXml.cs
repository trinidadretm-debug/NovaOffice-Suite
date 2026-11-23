using System.Globalization;
using System.Xml.Linq;

namespace NovaOffice.Slides.Engine.IO;

/// <summary>
/// Animaciones de entrada en el formato de línea de tiempo de PowerPoint (p:timing): una secuencia
/// principal con un grupo por clic, subgrupos "después de la anterior" y efectos "con la anterior".
/// </summary>
public static class AnimationXml
{
    private static readonly XNamespace P = Ns.P;

    internal static (int PresetId, int Subtype) Preset(AnimationEffect effect) => effect switch
    {
        AnimationEffect.Appear => (1, 0),
        AnimationEffect.FlyIn => (2, 4),
        AnimationEffect.Fade => (10, 0),
        AnimationEffect.Wipe => (22, 4),
        _ => (53, 16),
    };

    internal static AnimationEffect Effect(int presetId) => presetId switch
    {
        1 => AnimationEffect.Appear,
        2 or 7 or 12 => AnimationEffect.FlyIn,
        22 or 3 or 18 => AnimationEffect.Wipe,
        23 or 53 or 31 or 55 => AnimationEffect.Zoom,
        _ => AnimationEffect.Fade,
    };

    /// <summary>Grupos de animación válidos de una diapositiva (los que apuntan a elementos existentes).</summary>
    public static List<List<List<SlideAnimation>>> Groups(Slide slide)
    {
        var ids = slide.AllElements().Select(e => e.Id).ToHashSet();
        return Group(slide.Animations.Where(a => ids.Contains(a.ElementId)).ToList());
    }

    /// <summary>Agrupa las animaciones: clics → subgrupos secuenciales → efectos simultáneos.</summary>
    public static List<List<List<SlideAnimation>>> Group(IReadOnlyList<SlideAnimation> animations)
    {
        var clicks = new List<List<List<SlideAnimation>>>();
        foreach (var a in animations)
        {
            if (clicks.Count == 0 || a.Trigger == AnimationTrigger.OnClick)
                clicks.Add(new List<List<SlideAnimation>> { new() { a } });
            else if (a.Trigger == AnimationTrigger.AfterPrevious)
                clicks[^1].Add(new List<SlideAnimation> { a });
            else
                clicks[^1][^1].Add(a);
        }
        return clicks;
    }

    internal static XElement? Build(Slide slide)
    {
        var valid = slide.Animations.Where(a => slide.AllElements().Any(e => e.Id == a.ElementId)).ToList();
        if (valid.Count == 0) return null;
        var id = 3;
        var clickGroups = new List<XElement>();
        var first = true;
        foreach (var click in Group(valid))
        {
            var groupCTn = new XElement(P + "cTn", new XAttribute("id", id++), new XAttribute("fill", "hold"));
            var start = new XElement(P + "stCondLst", new XElement(P + "cond", new XAttribute("delay", "indefinite")));
            if (first && click[0][0].Trigger != AnimationTrigger.OnClick)
                start.Add(new XElement(P + "cond", new XAttribute("evt", "onBegin"), new XAttribute("delay", "0"), new XElement(P + "tn", new XAttribute("val", "2"))));
            groupCTn.Add(start);
            var subs = new XElement(P + "childTnLst");
            double elapsed = 0;
            var firstInClick = true;
            foreach (var sub in click)
            {
                var subCTn = new XElement(P + "cTn", new XAttribute("id", id++), new XAttribute("fill", "hold"),
                    new XElement(P + "stCondLst", new XElement(P + "cond", new XAttribute("delay", Ms(elapsed)))));
                var effects = new XElement(P + "childTnLst");
                foreach (var a in sub)
                {
                    var nodeType = firstInClick && a.Trigger == AnimationTrigger.OnClick ? "clickEffect"
                        : a.Trigger == AnimationTrigger.AfterPrevious ? "afterEffect" : "withEffect";
                    firstInClick = false;
                    effects.Add(new XElement(P + "par", Effect(a, nodeType, ref id)));
                }
                subCTn.Add(effects);
                subs.Add(new XElement(P + "par", subCTn));
                elapsed += sub.Max(a => a.DelayMs + a.DurationMs);
            }
            groupCTn.Add(subs);
            clickGroups.Add(new XElement(P + "par", groupCTn));
            first = false;
        }

        var seq = new XElement(P + "seq", new XAttribute("concurrent", "1"), new XAttribute("nextAc", "seek"),
            new XElement(P + "cTn", new XAttribute("id", "2"), new XAttribute("dur", "indefinite"), new XAttribute("nodeType", "mainSeq"),
                new XElement(P + "childTnLst", clickGroups)),
            new XElement(P + "prevCondLst", new XElement(P + "cond", new XAttribute("evt", "onPrev"), new XAttribute("delay", "0"),
                new XElement(P + "tgtEl", new XElement(P + "sldTgt")))),
            new XElement(P + "nextCondLst", new XElement(P + "cond", new XAttribute("evt", "onNext"), new XAttribute("delay", "0"),
                new XElement(P + "tgtEl", new XElement(P + "sldTgt")))));
        var rootCTn = new XElement(P + "cTn", new XAttribute("id", "1"), new XAttribute("dur", "indefinite"), new XAttribute("restart", "never"),
            new XAttribute("nodeType", "tmRoot"), new XElement(P + "childTnLst", seq));
        var root = new XElement(P + "timing", new XElement(P + "tnLst", new XElement(P + "par", rootCTn)));

        var builds = valid.Select(a => a.ElementId).Distinct()
            .Where(eid => slide.AllElements().FirstOrDefault(e => e.Id == eid) is ShapeElement { IsLine: false })
            .Select(eid => new XElement(P + "bldP", new XAttribute("spid", eid), new XAttribute("grpId", "0"), new XAttribute("animBg", "1")))
            .ToList();
        if (builds.Count > 0) root.Add(new XElement(P + "bldLst", builds));
        return root;
    }

    private static string Ms(double ms) => ((long)Math.Round(ms)).ToString(CultureInfo.InvariantCulture);

    private static XElement Target(int spid) => new(P + "tgtEl", new XElement(P + "spTgt", new XAttribute("spid", spid)));

    private static XElement Effect(SlideAnimation a, string nodeType, ref int id)
    {
        var (preset, subtype) = Preset(a.Effect);
        var cTn = new XElement(P + "cTn", new XAttribute("id", id++), new XAttribute("presetID", preset), new XAttribute("presetClass", "entr"),
            new XAttribute("presetSubtype", subtype), new XAttribute("fill", "hold"), new XAttribute("grpId", "0"), new XAttribute("nodeType", nodeType),
            new XElement(P + "stCondLst", new XElement(P + "cond", new XAttribute("delay", Ms(a.DelayMs)))));
        var children = new XElement(P + "childTnLst");
        var dur = Ms(Math.Max(1, a.DurationMs));

        // Todas las entradas hacen visible el elemento.
        children.Add(new XElement(P + "set",
            new XElement(P + "cBhvr",
                new XElement(P + "cTn", new XAttribute("id", id++), new XAttribute("dur", "1"), new XAttribute("fill", "hold"),
                    new XElement(P + "stCondLst", new XElement(P + "cond", new XAttribute("delay", "0")))),
                Target(a.ElementId),
                new XElement(P + "attrNameLst", new XElement(P + "attrName", "style.visibility"))),
            new XElement(P + "to", new XElement(P + "strVal", new XAttribute("val", "visible")))));

        switch (a.Effect)
        {
            case AnimationEffect.Fade:
                children.Add(AnimEffect("fade", dur, a.ElementId, ref id));
                break;
            case AnimationEffect.Wipe:
                children.Add(AnimEffect("wipe(up)", dur, a.ElementId, ref id));
                break;
            case AnimationEffect.FlyIn:
                children.Add(Anim("ppt_x", "#ppt_x", "#ppt_x", dur, a.ElementId, ref id));
                children.Add(Anim("ppt_y", "1+#ppt_h/2", "#ppt_y", dur, a.ElementId, ref id));
                break;
            case AnimationEffect.Zoom:
                children.Add(Anim("ppt_w", "0", "#ppt_w", dur, a.ElementId, ref id));
                children.Add(Anim("ppt_h", "0", "#ppt_h", dur, a.ElementId, ref id));
                children.Add(AnimEffect("fade", dur, a.ElementId, ref id));
                break;
        }
        cTn.Add(children);
        return cTn;
    }

    private static XElement AnimEffect(string filter, string dur, int spid, ref int id) => new(P + "animEffect",
        new XAttribute("transition", "in"), new XAttribute("filter", filter),
        new XElement(P + "cBhvr", new XElement(P + "cTn", new XAttribute("id", id++), new XAttribute("dur", dur)), Target(spid)));

    private static XElement Anim(string attribute, string from, string to, string dur, int spid, ref int id)
    {
        XElement Val(string v) => double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out _)
            ? new XElement(P + "fltVal", new XAttribute("val", v))
            : new XElement(P + "strVal", new XAttribute("val", v));
        return new XElement(P + "anim", new XAttribute("calcmode", "lin"), new XAttribute("valueType", "num"),
            new XElement(P + "cBhvr", new XAttribute("additive", "base"),
                new XElement(P + "cTn", new XAttribute("id", id++), new XAttribute("dur", dur), new XAttribute("fill", "hold")),
                Target(spid),
                new XElement(P + "attrNameLst", new XElement(P + "attrName", attribute))),
            new XElement(P + "tavLst",
                new XElement(P + "tav", new XAttribute("tm", "0"), new XElement(P + "val", Val(from))),
                new XElement(P + "tav", new XAttribute("tm", "100000"), new XElement(P + "val", Val(to)))));
    }

    /// <summary>Lee las animaciones de entrada de una diapositiva (efectos desconocidos se leen como "Desvanecer").</summary>
    internal static List<SlideAnimation> Read(XElement? timing)
    {
        var result = new List<SlideAnimation>();
        if (timing is null) return result;
        var mainSeq = timing.Descendants(P + "cTn").FirstOrDefault(c => (string?)c.Attribute("nodeType") == "mainSeq");
        if (mainSeq is null) return result;
        foreach (var effect in mainSeq.Descendants(P + "cTn").Where(c => (string?)c.Attribute("presetClass") == "entr"))
        {
            var spid = effect.Descendants(P + "spTgt").Select(t => (int?)t.Attribute("spid")).FirstOrDefault(v => v is not null);
            if (spid is null) continue;
            var nodeType = (string?)effect.Attribute("nodeType");
            var preset = (int?)effect.Attribute("presetID") ?? 10;
            var durations = effect.Descendants(P + "cTn").Select(c => (string?)c.Attribute("dur"))
                .Select(d => double.TryParse(d, NumberStyles.Float, CultureInfo.InvariantCulture, out var v) ? v : 0).Where(v => v > 1).ToList();
            var delayText = (string?)effect.Element(P + "stCondLst")?.Element(P + "cond")?.Attribute("delay");
            result.Add(new SlideAnimation
            {
                ElementId = spid.Value,
                Effect = Effect(preset),
                Trigger = nodeType switch
                {
                    "withEffect" => AnimationTrigger.WithPrevious,
                    "afterEffect" => AnimationTrigger.AfterPrevious,
                    _ => AnimationTrigger.OnClick,
                },
                DurationMs = durations.Count > 0 ? durations.Max() : 500,
                DelayMs = double.TryParse(delayText, NumberStyles.Float, CultureInfo.InvariantCulture, out var delay) ? delay : 0,
            });
        }
        return result;
    }
}
