using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Threading;
using NovaOffice.Proofing;
using NovaOffice.Writer.Model;

namespace NovaOffice.Writer.Editing;

/// <summary>
/// Revisión mientras se escribe: ortografía (rojo), gramática/estilo (azul), menú contextual
/// con sugerencias y autocorrección al terminar cada palabra. Revisa en lotes, sin bloquear la escritura.
/// </summary>
public sealed class ProofingController
{
    private sealed class ParagraphProof
    {
        public required ParagraphTextMap Map { get; init; }
        public required IReadOnlyList<ProofingIssue> Issues { get; init; }
    }

    private readonly RichTextBox _rtb;
    private readonly WriterDocumentModel _model;
    private readonly ProofingService _proofing;
    private readonly AnnotationAdorner _adorner;
    private readonly Dictionary<Paragraph, ParagraphProof> _results = new();
    private readonly HashSet<Paragraph> _stale = new();
    private readonly HashSet<string> _ignoredOnce = new();
    private readonly DispatcherTimer _timer;
    private bool _enabled = true;

    public ProofingController(RichTextBox rtb, WriterDocumentModel model, ProofingService proofing, AnnotationAdorner adorner)
    {
        _rtb = rtb;
        _model = model;
        _proofing = proofing;
        _adorner = adorner;
        _adorner.Squiggles = Squiggles;
        _timer = new DispatcherTimer(DispatcherPriority.Background) { Interval = TimeSpan.FromMilliseconds(350) };
        _timer.Tick += (_, _) => ProcessBatch();

        rtb.TextChanged += OnTextChanged;
        // Con un ContextMenu propio el RichTextBox no muestra el suyo; sus elementos se rellenan al abrir.
        rtb.ContextMenu = _menu;
        rtb.AddHandler(FrameworkElement.ContextMenuOpeningEvent, new ContextMenuEventHandler(OnContextMenuOpening), handledEventsToo: true);
        proofing.RulesChanged += (_, _) => rtb.Dispatcher.BeginInvoke(RecheckAll);
        _ = proofing.WhenReady.ContinueWith(_ => rtb.Dispatcher.BeginInvoke(RecheckAll), TaskScheduler.Default);
        RecheckAll();
    }

    /// <summary>Opciones del menú contextual propias del módulo (comentar, hipervínculo, párrafo…).</summary>
    public Func<IEnumerable<object>>? ExtraMenuItems { get; set; }

    public bool Enabled
    {
        get => _enabled;
        set
        {
            _enabled = value;
            RecheckAll();
        }
    }

    public int IssueCount => _results.Values.Sum(r => r.Issues.Count);

    public event EventHandler? IssuesUpdated;

    public void RecheckAll()
    {
        _results.Clear();
        _stale.Clear();
        foreach (var p in WriterDocumentModel.AllParagraphs(_model.Document.Blocks)) _stale.Add(p);
        _timer.Stop();
        _timer.Start();
        _adorner.InvalidateVisual();
    }

    private void OnTextChanged(object sender, TextChangedEventArgs e)
    {
        QueueAutoCorrect(e);
        var start = _model.Document.ContentStart;
        foreach (var change in e.Changes.Take(50))
        {
            var pointer = start.GetPositionAtOffset(change.Offset);
            if (pointer?.Paragraph is { } p) MarkStale(p);
            var after = start.GetPositionAtOffset(change.Offset + change.AddedLength);
            if (after?.Paragraph is { } p2) MarkStale(p2);
        }
        if (e.Changes.Count > 50) RecheckAll();
        _timer.Stop();
        _timer.Start();
        _adorner.InvalidateVisual();
    }

    private void MarkStale(Paragraph p)
    {
        _results.Remove(p);
        _stale.Add(p);
    }

    private void ProcessBatch()
    {
        _timer.Stop();
        if (!_enabled || (!_proofing.SpellCheckEnabled && !_proofing.GrammarEnabled))
        {
            _stale.Clear();
            _results.Clear();
            _adorner.InvalidateVisual();
            IssuesUpdated?.Invoke(this, EventArgs.Empty);
            return;
        }

        var batch = _stale.Take(150).ToList();
        foreach (var p in batch)
        {
            _stale.Remove(p);
            if (p.Parent is null || WriterDocumentModel.IsInsideToc(p)) continue;
            var map = ParagraphTextMap.Build(p, skipDeletedChanges: true);
            var issues = _proofing.CheckParagraph(map.Text)
                .Where(i => !_ignoredOnce.Contains(i.Text)).ToList();
            _results[p] = new ParagraphProof { Map = map, Issues = issues };
        }

        // Limpieza de párrafos que ya no existen.
        foreach (var gone in _results.Keys.Where(k => k.Parent is null).ToList()) _results.Remove(gone);

        _adorner.InvalidateVisual();
        IssuesUpdated?.Invoke(this, EventArgs.Empty);
        if (_stale.Count > 0) _timer.Start();
    }

    private IEnumerable<(TextPointer, TextPointer, bool)> Squiggles()
    {
        if (!_enabled) yield break;
        foreach (var (paragraph, proof) in _results)
        {
            if (_stale.Contains(paragraph) || paragraph.Parent is null) continue;
            foreach (var issue in proof.Issues)
            {
                TextPointer s, e;
                try
                {
                    s = proof.Map.PointerAt(issue.Start);
                    e = proof.Map.PointerAt(issue.End);
                }
                catch (ArgumentException)
                {
                    continue;
                }
                yield return (s, e, issue.Kind != ProofingIssueKind.Spelling);
            }
        }
    }

    private (Paragraph Paragraph, ParagraphProof Proof, ProofingIssue Issue)? IssueAt(TextPointer pointer)
    {
        if (pointer.Paragraph is not { } p || !_results.TryGetValue(p, out var proof)) return null;
        var offset = proof.Map.OffsetOf(pointer);
        if (offset < 0) return null;
        var issue = proof.Issues.FirstOrDefault(i => offset >= i.Start && offset <= i.End);
        return issue is null ? null : (p, proof, issue);
    }

    /// <summary>Siguiente error a partir del cursor (para F7 y el panel de revisión).</summary>
    public (TextRange Range, ProofingIssue Issue)? NextIssue()
    {
        ProcessAllNow();
        var caret = _rtb.Selection.End;
        var ordered = WriterDocumentModel.AllParagraphs(_model.Document.Blocks)
            .Where(_results.ContainsKey)
            .SelectMany(p => _results[p].Issues.Select(i => (Range: _results[p].Map.Range(i.Start, i.Length), Issue: i)))
            .ToList();
        if (ordered.Count == 0) return null;
        var next = ordered.FirstOrDefault(x => x.Range.Start.CompareTo(caret) >= 0);
        return next.Range is null ? ordered[0] : next;
    }

    public void ProcessAllNow()
    {
        while (_stale.Count > 0) ProcessBatch();
    }

    // ─────────────────────────────── Autocorrección ───────────────────────────────

    private bool _applyingCorrection;

    /// <summary>
    /// La autocorrección se decide a partir de lo que ya se insertó (TextChanged) y no en el evento
    /// de tecla: el RichTextBox de WPF encola las pulsaciones rápidas y las aplica después, por lo
    /// que en el momento de la tecla el texto anterior todavía puede no estar en el documento.
    /// </summary>
    private void QueueAutoCorrect(TextChangedEventArgs e)
    {
        var engine = _proofing.AutoCorrect;
        if (_applyingCorrection || !engine.Options.Enabled) return;

        var start = _model.Document.ContentStart;
        foreach (var change in e.Changes)
        {
            // Sólo escritura: inserciones cortas sin borrado (no pegados grandes ni deshacer).
            if (change.RemovedLength > 0 || change.AddedLength is < 1 or > 24) continue;
            var from = start.GetPositionAtOffset(change.Offset, LogicalDirection.Forward);
            var to = start.GetPositionAtOffset(change.Offset + change.AddedLength, LogicalDirection.Backward);
            if (from?.Paragraph is not { } paragraph || to is null) continue;

            if (to.Paragraph != paragraph)
            {
                // Entrar: se cierra la última palabra del párrafo anterior.
                var previous = ParagraphTextMap.Build(paragraph);
                if (engine.OnWordCompleted(previous.Text.TrimEnd()) is { } closing) Schedule(paragraph, closing);
                continue;
            }

            var map = ParagraphTextMap.Build(paragraph);
            var offset = map.OffsetOf(from);
            var added = new TextRange(from, to).Text;
            if (offset < 0 || offset + added.Length > map.Text.Length) continue;

            for (var i = 0; i < added.Length; i++)
            {
                var ch = added[i];
                if (!AutoCorrectEngine.IsWordTerminator(ch)) continue;
                var before = map.Text[..(offset + i)];
                if (ch == ' ' && engine.ShouldSuppressSpace(before))
                {
                    Schedule(paragraph, new AutoCorrection(offset + i, 1, " ", "", "Doble espacio"));
                    continue;
                }
                if (engine.OnWordCompleted(before) is { } correction) Schedule(paragraph, correction);
            }
        }
    }

    private void Schedule(Paragraph paragraph, AutoCorrection correction) =>
        _rtb.Dispatcher.BeginInvoke(DispatcherPriority.Input, () => ApplyCorrection(paragraph, correction));

    private void ApplyCorrection(Paragraph paragraph, AutoCorrection correction)
    {
        if (paragraph.Parent is null) return;
        var map = ParagraphTextMap.Build(paragraph);
        if (correction.Start + correction.Length > map.Text.Length
            || map.Text.Substring(correction.Start, correction.Length) != correction.Original) return;

        _applyingCorrection = true;
        _rtb.BeginChange();
        try
        {
            map.Range(correction.Start, correction.Length).Text = correction.Replacement;
        }
        finally
        {
            _rtb.EndChange();
            _applyingCorrection = false;
        }
        LastCorrection = correction;
    }

    /// <summary>Última autocorrección aplicada (Ctrl+Z la deshace como cualquier otro cambio).</summary>
    public AutoCorrection? LastCorrection { get; private set; }

    // ─────────────────────────────── Menú contextual ───────────────────────────────

    private readonly ContextMenu _menu = new();

    private void OnContextMenuOpening(object sender, ContextMenuEventArgs e)
    {
        var menu = _menu;
        menu.Items.Clear();
        var pointer = _rtb.GetPositionFromPoint(Mouse.GetPosition(_rtb), snapToText: true) ?? _rtb.CaretPosition;
        var hit = _rtb.Selection.IsEmpty || _rtb.Selection.Contains(pointer) ? IssueAt(pointer) : null;

        if (hit is var (_, proof, issue))
        {
            var range = proof.Map.Range(issue.Start, issue.Length);
            if (issue.Kind != ProofingIssueKind.Spelling)
                menu.Items.Add(new MenuItem { Header = issue.Message, IsEnabled = false, FontStyle = FontStyles.Italic });

            var suggestions = issue.Kind == ProofingIssueKind.Spelling ? _proofing.Suggest(issue.Text).Take(6).ToList() : issue.Suggestions.ToList();
            if (suggestions.Count == 0 && issue.Kind == ProofingIssueKind.Spelling)
                menu.Items.Add(new MenuItem { Header = "(Sin sugerencias)", IsEnabled = false });
            foreach (var s in suggestions)
            {
                var item = new MenuItem { Header = s, FontWeight = FontWeights.SemiBold };
                item.Click += (_, _) => Replace(range, s);
                menu.Items.Add(item);
            }
            menu.Items.Add(new Separator());

            var ignore = new MenuItem { Header = "Ignorar" };
            ignore.Click += (_, _) =>
            {
                _ignoredOnce.Add(issue.Text);
                MarkStale(range.Start.Paragraph!);
                ProcessBatch();
            };
            menu.Items.Add(ignore);

            if (issue.Kind == ProofingIssueKind.Spelling)
            {
                var ignoreAll = new MenuItem { Header = "Ignorar todo" };
                ignoreAll.Click += (_, _) => _proofing.IgnoreAll(issue.Text);
                menu.Items.Add(ignoreAll);

                var add = new MenuItem { Header = "Agregar al diccionario" };
                add.Click += (_, _) => _proofing.AddToDictionary(issue.Text);
                menu.Items.Add(add);

                if (suggestions.Count > 0)
                {
                    var always = new MenuItem { Header = "Autocorregir siempre" };
                    foreach (var s in suggestions)
                    {
                        var option = new MenuItem { Header = $"{issue.Text} → {s}" };
                        option.Click += (_, _) =>
                        {
                            _proofing.AddAutoCorrect(issue.Text.ToLowerInvariant(), s.ToLowerInvariant());
                            Replace(range, s);
                        };
                        always.Items.Add(option);
                    }
                    menu.Items.Add(always);
                }
            }
            menu.Items.Add(new Separator());
        }

        menu.Items.Add(Command("Cortar", ApplicationCommands.Cut, "Ctrl+X"));
        menu.Items.Add(Command("Copiar", ApplicationCommands.Copy, "Ctrl+C"));
        menu.Items.Add(Command("Pegar", ApplicationCommands.Paste, "Ctrl+V"));
        if (ExtraMenuItems is not null)
        {
            menu.Items.Add(new Separator());
            foreach (var extra in ExtraMenuItems()) menu.Items.Add(extra);
        }

        menu.PlacementTarget = _rtb;
        menu.Placement = PlacementMode.MousePoint;
    }

    private MenuItem Command(string header, ICommand command, string gesture) =>
        new() { Header = header, Command = command, CommandTarget = _rtb, InputGestureText = gesture };

    private void Replace(TextRange range, string replacement)
    {
        _rtb.BeginChange();
        try
        {
            range.Text = replacement;
            _rtb.Selection.Select(range.End, range.End);
        }
        finally
        {
            _rtb.EndChange();
        }
        _rtb.Focus();
    }
}
