using System;
using System.Collections.Generic;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Shapes;
using System.Windows.Threading;

namespace WordCraft
{
    public class MathRow
    {
        public List<MathAtom> Items { get; private set; }
        public MathAtom ParentAtom { get; set; }

        public MathRow(MathAtom parent)
        {
            Items = new List<MathAtom>();
            ParentAtom = parent;
        }

        public void InsertAt(int index, MathAtom atom)
        {
            atom.ParentRow = this;
            int idx = Math.Max(0, Math.Min(Items.Count, index));
            Items.Insert(idx, atom);
        }

        public void Append(MathAtom atom)
        {
            atom.ParentRow = this;
            Items.Add(atom);
        }

        public bool IsEmpty
        {
            get { return Items.Count == 0; }
        }

        public MathRow Clone(MathAtom newParent)
        {
            MathRow copy = new MathRow(newParent);
            for (int i = 0; i < Items.Count; i++)
            {
                MathAtom childCopy = Items[i].Clone();
                childCopy.ParentRow = copy;
                copy.Items.Add(childCopy);
            }
            return copy;
        }

        public string ToWordLinear()
        {
            StringBuilder sb = new StringBuilder();
            for (int i = 0; i < Items.Count; i++)
            {
                string part = Items[i].ToWordLinear();
                if (part.Length == 0) continue;
                if (sb.Length > 0 && part[0] == ' ' && sb[sb.Length - 1] == ' ')
                {
                    part = part.Substring(1);
                }
                sb.Append(part);
            }
            return sb.ToString().Trim();
        }
    }

    public abstract class MathAtom
    {
        public MathRow ParentRow { get; set; }
        public abstract string ToWordLinear();
        public abstract List<MathRow> GetSlots();
        public abstract bool IsAllEmpty();
        public abstract MathAtom Clone();
    }

    public class CharAtom : MathAtom
    {
        public string Display { get; set; }
        public string WordLinear { get; set; }
        public bool IsOperator { get; set; }
        public bool IsItalic { get; set; }

        public CharAtom(string display, string wordLinear, bool isOperator, bool isItalic)
        {
            Display = display ?? "";
            WordLinear = wordLinear ?? Display;
            IsOperator = isOperator;
            IsItalic = isItalic;
        }

        public override string ToWordLinear()
        {
            if (IsOperator) return " " + WordLinear + " ";
            return WordLinear;
        }

        public override List<MathRow> GetSlots()
        {
            return new List<MathRow>();
        }

        public override bool IsAllEmpty()
        {
            return false;
        }

        public override MathAtom Clone()
        {
            return new CharAtom(Display, WordLinear, IsOperator, IsItalic);
        }
    }

    public class FracAtom : MathAtom
    {
        public MathRow Num { get; private set; }
        public MathRow Den { get; private set; }

        public FracAtom()
        {
            Num = new MathRow(this);
            Den = new MathRow(this);
        }

        public override string ToWordLinear()
        {
            return "(" + Num.ToWordLinear() + ")/(" + Den.ToWordLinear() + ")";
        }

        public override List<MathRow> GetSlots()
        {
            return new List<MathRow> { Num, Den };
        }

        public override bool IsAllEmpty()
        {
            return Num.IsEmpty && Den.IsEmpty;
        }

        public override MathAtom Clone()
        {
            FracAtom copy = new FracAtom();
            copy.Num = Num.Clone(copy);
            copy.Den = Den.Clone(copy);
            return copy;
        }
    }

    public class SqrtAtom : MathAtom
    {
        public MathRow Degree { get; private set; }
        public MathRow Body { get; private set; }

        public SqrtAtom(bool withDegree)
        {
            Degree = withDegree ? new MathRow(this) : null;
            Body = new MathRow(this);
        }

        public override string ToWordLinear()
        {
            if (Degree != null)
            {
                return "\u221A(" + Degree.ToWordLinear() + "&" + Body.ToWordLinear() + ")";
            }
            return "\u221A(" + Body.ToWordLinear() + ")";
        }

        public override List<MathRow> GetSlots()
        {
            List<MathRow> list = new List<MathRow>();
            if (Degree != null) list.Add(Degree);
            list.Add(Body);
            return list;
        }

        public override bool IsAllEmpty()
        {
            return (Degree == null || Degree.IsEmpty) && Body.IsEmpty;
        }

        public override MathAtom Clone()
        {
            SqrtAtom copy = new SqrtAtom(Degree != null);
            if (Degree != null) copy.Degree = Degree.Clone(copy);
            copy.Body = Body.Clone(copy);
            return copy;
        }
    }

    public class ScriptAtom : MathAtom
    {
        public MathRow Base { get; private set; }
        public MathRow Sup { get; private set; }
        public MathRow Sub { get; private set; }

        public ScriptAtom(bool hasSup, bool hasSub)
        {
            Base = new MathRow(this);
            Sup = hasSup ? new MathRow(this) : null;
            Sub = hasSub ? new MathRow(this) : null;
        }

        public override string ToWordLinear()
        {
            string b = Base.ToWordLinear();
            if (b.Length == 0) b = "";
            StringBuilder sb = new StringBuilder();
            sb.Append(b);
            if (Sub != null) sb.Append("_(").Append(Sub.ToWordLinear()).Append(")");
            if (Sup != null) sb.Append("^(").Append(Sup.ToWordLinear()).Append(")");
            return sb.ToString();
        }

        public override List<MathRow> GetSlots()
        {
            List<MathRow> list = new List<MathRow>();
            list.Add(Base);
            if (Sub != null) list.Add(Sub);
            if (Sup != null) list.Add(Sup);
            return list;
        }

        public override bool IsAllEmpty()
        {
            return Base.IsEmpty && (Sup == null || Sup.IsEmpty) && (Sub == null || Sub.IsEmpty);
        }

        public override MathAtom Clone()
        {
            ScriptAtom copy = new ScriptAtom(Sup != null, Sub != null);
            copy.Base = Base.Clone(copy);
            if (Sup != null) copy.Sup = Sup.Clone(copy);
            if (Sub != null) copy.Sub = Sub.Clone(copy);
            return copy;
        }
    }

    public class DelimAtom : MathAtom
    {
        public string Left { get; set; }
        public string Right { get; set; }
        public MathRow Body { get; private set; }

        public DelimAtom(string left, string right)
        {
            Left = left ?? "(";
            Right = right ?? ")";
            Body = new MathRow(this);
        }

        public override string ToWordLinear()
        {
            return Left + Body.ToWordLinear() + Right;
        }

        public override List<MathRow> GetSlots()
        {
            return new List<MathRow> { Body };
        }

        public override bool IsAllEmpty()
        {
            return Body.IsEmpty;
        }

        public override MathAtom Clone()
        {
            DelimAtom copy = new DelimAtom(Left, Right);
            copy.Body = Body.Clone(copy);
            return copy;
        }
    }

    public class BigOpAtom : MathAtom
    {
        public string DisplaySym { get; set; }
        public string WordSym { get; set; }
        public MathRow Lower { get; private set; }
        public MathRow Upper { get; private set; }

        public BigOpAtom(string displaySym, string wordSym, bool hasLower, bool hasUpper)
        {
            DisplaySym = displaySym ?? "\u2211";
            WordSym = wordSym ?? DisplaySym;
            Lower = hasLower ? new MathRow(this) : null;
            Upper = hasUpper ? new MathRow(this) : null;
        }

        public override string ToWordLinear()
        {
            StringBuilder sb = new StringBuilder();
            sb.Append(WordSym);
            if (Lower != null && !Lower.IsEmpty) sb.Append("_(").Append(Lower.ToWordLinear()).Append(")");
            if (Upper != null && !Upper.IsEmpty) sb.Append("^(").Append(Upper.ToWordLinear()).Append(")");
            sb.Append(" ");
            return sb.ToString();
        }

        public override List<MathRow> GetSlots()
        {
            List<MathRow> list = new List<MathRow>();
            if (Lower != null) list.Add(Lower);
            if (Upper != null) list.Add(Upper);
            return list;
        }

        public override bool IsAllEmpty()
        {
            return (Lower == null || Lower.IsEmpty) && (Upper == null || Upper.IsEmpty);
        }

        public override MathAtom Clone()
        {
            BigOpAtom copy = new BigOpAtom(DisplaySym, WordSym, Lower != null, Upper != null);
            if (Lower != null) copy.Lower = Lower.Clone(copy);
            if (Upper != null) copy.Upper = Upper.Clone(copy);
            return copy;
        }
    }

    public class MatrixAtom : MathAtom
    {
        public string Left { get; set; }
        public string Right { get; set; }
        public bool IsCases { get; set; }
        public List<List<MathRow>> Cells { get; private set; }

        public MatrixAtom(string left, string right, int rows, int cols, bool isCases)
        {
            Left = left ?? "";
            Right = right ?? "";
            IsCases = isCases;
            Cells = new List<List<MathRow>>();
            for (int r = 0; r < rows; r++)
            {
                List<MathRow> row = new List<MathRow>();
                for (int c = 0; c < cols; c++)
                {
                    row.Add(new MathRow(this));
                }
                Cells.Add(row);
            }
        }

        public override string ToWordLinear()
        {
            List<string> rowStrs = new List<string>();
            for (int r = 0; r < Cells.Count; r++)
            {
                List<string> colStrs = new List<string>();
                for (int c = 0; c < Cells[r].Count; c++)
                {
                    colStrs.Add(Cells[r][c].ToWordLinear());
                }
                rowStrs.Add(string.Join("&", colStrs.ToArray()));
            }
            return Left + "\u25A0(" + string.Join("@", rowStrs.ToArray()) + ")" + Right;
        }

        public override List<MathRow> GetSlots()
        {
            List<MathRow> list = new List<MathRow>();
            for (int r = 0; r < Cells.Count; r++)
            {
                for (int c = 0; c < Cells[r].Count; c++)
                {
                    list.Add(Cells[r][c]);
                }
            }
            return list;
        }

        public override bool IsAllEmpty()
        {
            for (int r = 0; r < Cells.Count; r++)
            {
                for (int c = 0; c < Cells[r].Count; c++)
                {
                    if (!Cells[r][c].IsEmpty) return false;
                }
            }
            return true;
        }

        public override MathAtom Clone()
        {
            int rows = Cells.Count;
            int cols = rows > 0 ? Cells[0].Count : 1;
            MatrixAtom copy = new MatrixAtom(Left, Right, rows, cols, IsCases);
            for (int r = 0; r < rows; r++)
            {
                for (int c = 0; c < Cells[r].Count; c++)
                {
                    copy.Cells[r][c] = Cells[r][c].Clone(copy);
                }
            }
            return copy;
        }
    }

    /// <summary>
    /// Standalone pure-WPF direct-click 2D interactive math editor.
    /// Completely independent of Word's equation engine: users click any blue box (or outside
    /// any fraction/root/matrix) to place a blinking caret and type or press keypad buttons.
    /// Exports clean Word UnicodeMath linear text via ToWordLinear().
    /// Strictly C# 5 compatible.
    /// </summary>
    public class InteractiveMathEditor : Border
    {
        private static readonly FontFamily MathFont = new FontFamily("Cambria Math, STIX Two Math, Segoe UI Symbol, Times New Roman");
        private static readonly Brush InkBrush = new SolidColorBrush(Color.FromRgb(15, 23, 42));
        private static readonly Brush CaretBrush = new SolidColorBrush(Color.FromRgb(37, 99, 235));
        private static readonly Brush SlotBgBrush = new SolidColorBrush(Color.FromRgb(239, 246, 255));
        private static readonly Brush SlotBorderBrush = new SolidColorBrush(Color.FromRgb(147, 197, 253));
        private static readonly Brush ActiveSlotBgBrush = new SolidColorBrush(Color.FromRgb(219, 234, 254));
        private static readonly Brush ActiveSlotBorderBrush = new SolidColorBrush(Color.FromRgb(37, 99, 235));
        private static readonly Brush OuterFocusBorderBrush = new SolidColorBrush(Color.FromRgb(59, 130, 246));
        private static readonly Brush OuterIdleBorderBrush = new SolidColorBrush(Color.FromRgb(191, 219, 254));

        private class EditorSnapshot
        {
            public MathRow RootClone;
            public int[] RowPath;
            public int CurIndex;
        }

        private MathRow _root;
        private MathRow _curRow;
        private int _curIndex;
        private MathAtom _selectedAtom;
        private readonly List<EditorSnapshot> _undoStack = new List<EditorSnapshot>();
        private readonly List<EditorSnapshot> _redoStack = new List<EditorSnapshot>();
        private const int MaxUndoDepth = 100;
        private readonly ScrollViewer _scroll;
        private readonly Border _canvasPad;
        private readonly DispatcherTimer _blinkTimer;
        private bool _caretVisible = true;
        private Border _liveCaretEl;

        public event EventHandler FormulaChanged;

        public InteractiveMathEditor()
        {
            _root = new MathRow(null);
            _curRow = _root;
            _curIndex = 0;

            Background = Brushes.White;
            BorderBrush = OuterIdleBorderBrush;
            BorderThickness = new Thickness(1.4);
            CornerRadius = new CornerRadius(9);
            MinHeight = 88;
            Focusable = true;
            Cursor = Cursors.IBeam;

            _canvasPad = new Border
            {
                Background = Brushes.Transparent,
                Padding = new Thickness(12, 12, 24, 12),
                MinWidth = 240,
                MinHeight = 82,
                VerticalAlignment = VerticalAlignment.Center
            };
            _canvasPad.MouseLeftButtonDown += delegate(object sender, MouseButtonEventArgs e)
            {
                SetCursor(_root, _root.Items.Count);
                e.Handled = true;
            };

            _scroll = new ScrollViewer
            {
                HorizontalScrollBarVisibility = ScrollBarVisibility.Auto,
                VerticalScrollBarVisibility = ScrollBarVisibility.Disabled,
                Content = _canvasPad
            };
            Child = _scroll;

            _blinkTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(530) };
            _blinkTimer.Tick += delegate
            {
                _caretVisible = !_caretVisible;
                if (_liveCaretEl != null)
                {
                    _liveCaretEl.Opacity = _caretVisible ? 1.0 : 0.0;
                }
            };

            Loaded += delegate { _blinkTimer.Start(); };
            Unloaded += delegate { _blinkTimer.Stop(); };
            GotKeyboardFocus += delegate { BorderBrush = OuterFocusBorderBrush; _caretVisible = true; if (_liveCaretEl != null) _liveCaretEl.Opacity = 1.0; };
            LostKeyboardFocus += delegate { BorderBrush = OuterIdleBorderBrush; };
            MouseLeftButtonDown += delegate { SetCursor(_root, _root.Items.Count); };

            Render();
        }

        public bool IsEmpty
        {
            get { return _root.IsEmpty; }
        }

        public string ToWordLinear()
        {
            return _root.ToWordLinear();
        }

        private void RaiseChanged()
        {
            _caretVisible = true;
            _blinkTimer.Stop();
            _blinkTimer.Start();
            Render();
            if (FormulaChanged != null)
            {
                FormulaChanged(this, EventArgs.Empty);
            }
        }

        private int[] BuildRowPath(MathRow target)
        {
            List<int> revPairs = new List<int>();
            MathRow cur = target;
            while (cur != null && cur.ParentAtom != null && cur.ParentAtom.ParentRow != null)
            {
                MathAtom atom = cur.ParentAtom;
                MathRow pRow = atom.ParentRow;
                int atomIdx = pRow.Items.IndexOf(atom);
                int slotIdx = atom.GetSlots().IndexOf(cur);
                if (atomIdx < 0 || slotIdx < 0) break;
                revPairs.Add(slotIdx);
                revPairs.Add(atomIdx);
                cur = pRow;
            }
            revPairs.Reverse();
            return revPairs.ToArray();
        }

        private MathRow ResolveRowPath(MathRow root, int[] path)
        {
            MathRow cur = root;
            if (path == null) return cur;
            for (int i = 0; i + 1 < path.Length; i += 2)
            {
                int atomIdx = path[i];
                int slotIdx = path[i + 1];
                if (atomIdx < 0 || atomIdx >= cur.Items.Count) break;
                List<MathRow> slots = cur.Items[atomIdx].GetSlots();
                if (slotIdx < 0 || slotIdx >= slots.Count) break;
                cur = slots[slotIdx];
            }
            return cur;
        }

        private EditorSnapshot CaptureSnapshot()
        {
            EditorSnapshot snap = new EditorSnapshot();
            snap.RootClone = _root.Clone(null);
            snap.RowPath = BuildRowPath(_curRow);
            snap.CurIndex = _curIndex;
            return snap;
        }

        private void RestoreSnapshot(EditorSnapshot snap)
        {
            _root = snap.RootClone.Clone(null);
            _curRow = ResolveRowPath(_root, snap.RowPath);
            _curIndex = Math.Max(0, Math.Min(_curRow.Items.Count, snap.CurIndex));
            _selectedAtom = null;
        }

        private void PushUndo()
        {
            if (_undoStack.Count >= MaxUndoDepth)
            {
                _undoStack.RemoveAt(0);
            }
            _undoStack.Add(CaptureSnapshot());
            _redoStack.Clear();
        }

        public void ClearHistory()
        {
            _undoStack.Clear();
            _redoStack.Clear();
        }

        public bool Undo()
        {
            if (_undoStack.Count == 0) return false;
            _redoStack.Add(CaptureSnapshot());
            EditorSnapshot snap = _undoStack[_undoStack.Count - 1];
            _undoStack.RemoveAt(_undoStack.Count - 1);
            RestoreSnapshot(snap);
            RaiseChanged();
            return true;
        }

        public bool Redo()
        {
            if (_redoStack.Count == 0) return false;
            _undoStack.Add(CaptureSnapshot());
            EditorSnapshot snap = _redoStack[_redoStack.Count - 1];
            _redoStack.RemoveAt(_redoStack.Count - 1);
            RestoreSnapshot(snap);
            RaiseChanged();
            return true;
        }

        private void PrepareForInsert()
        {
            if (_selectedAtom != null)
            {
                MathAtom sel = _selectedAtom;
                _selectedAtom = null;
                if (sel.ParentRow != null)
                {
                    int idx = sel.ParentRow.Items.IndexOf(sel);
                    if (idx >= 0)
                    {
                        sel.ParentRow.Items.RemoveAt(idx);
                        _curRow = sel.ParentRow;
                        _curIndex = idx;
                    }
                }
            }
        }

        private void DeleteSelectedAtom()
        {
            if (_selectedAtom == null) return;
            MathAtom sel = _selectedAtom;
            _selectedAtom = null;
            if (sel.ParentRow == null)
            {
                Render();
                return;
            }
            PushUndo();
            MathRow pRow = sel.ParentRow;
            int idx = pRow.Items.IndexOf(sel);
            if (idx < 0)
            {
                Render();
                return;
            }
            ScriptAtom sc = sel as ScriptAtom;
            if (sc != null && !sc.Base.IsEmpty && (sc.Sup == null || sc.Sup.IsEmpty) && (sc.Sub == null || sc.Sub.IsEmpty))
            {
                pRow.Items.RemoveAt(idx);
                for (int i = 0; i < sc.Base.Items.Count; i++)
                {
                    MathAtom bItem = sc.Base.Items[i];
                    bItem.ParentRow = pRow;
                    pRow.Items.Insert(idx + i, bItem);
                }
                _curRow = pRow;
                _curIndex = idx + sc.Base.Items.Count;
            }
            else
            {
                pRow.Items.RemoveAt(idx);
                _curRow = pRow;
                _curIndex = Math.Max(0, Math.Min(pRow.Items.Count, idx));
            }
            RaiseChanged();
        }

        private void SetCursor(MathRow row, int index)
        {
            if (row == null) row = _root;
            _selectedAtom = null;
            _curRow = row;
            _curIndex = Math.Max(0, Math.Min(row.Items.Count, index));
            _caretVisible = true;
            _blinkTimer.Stop();
            _blinkTimer.Start();
            try { Focus(); Keyboard.Focus(this); } catch { }
            Render();
        }

        public void Clear()
        {
            if (!_root.IsEmpty) PushUndo();
            _selectedAtom = null;
            _root = new MathRow(null);
            _curRow = _root;
            _curIndex = 0;
            RaiseChanged();
        }

        public void InsertChar(string display, string wordLinear, bool isOperator, bool isItalic)
        {
            PushUndo();
            PrepareForInsert();
            CharAtom ch = new CharAtom(display, wordLinear, isOperator, isItalic);
            _curRow.InsertAt(_curIndex, ch);
            _curIndex++;
            RaiseChanged();
        }

        public void InsertFraction(bool liftPreceding)
        {
            PushUndo();
            PrepareForInsert();
            FracAtom frac = new FracAtom();
            if (liftPreceding && _curIndex > 0)
            {
                int liftStart = _curIndex;
                while (liftStart > 0)
                {
                    CharAtom prev = _curRow.Items[liftStart - 1] as CharAtom;
                    if (prev != null && prev.IsOperator) break;
                    liftStart--;
                }
                if (liftStart < _curIndex)
                {
                    for (int i = liftStart; i < _curIndex; i++)
                    {
                        frac.Num.Append(_curRow.Items[i]);
                    }
                    _curRow.Items.RemoveRange(liftStart, _curIndex - liftStart);
                    _curIndex = liftStart;
                    _curRow.InsertAt(_curIndex, frac);
                    _curRow = frac.Den;
                    _curIndex = 0;
                    RaiseChanged();
                    return;
                }
            }
            _curRow.InsertAt(_curIndex, frac);
            _curRow = frac.Num;
            _curIndex = 0;
            RaiseChanged();
        }

        public void InsertSqrt(bool withDegree)
        {
            PushUndo();
            PrepareForInsert();
            SqrtAtom sq = new SqrtAtom(withDegree);
            _curRow.InsertAt(_curIndex, sq);
            _curRow = withDegree ? sq.Degree : sq.Body;
            _curIndex = 0;
            RaiseChanged();
        }

        public void InsertScript(bool hasSup, bool hasSub, string presetSup)
        {
            PushUndo();
            PrepareForInsert();
            ScriptAtom sc = new ScriptAtom(hasSup, hasSub);
            if (_curIndex > 0)
            {
                MathAtom prev = _curRow.Items[_curIndex - 1];
                CharAtom prevCh = prev as CharAtom;
                if (prevCh == null || !prevCh.IsOperator)
                {
                    _curRow.Items.RemoveAt(_curIndex - 1);
                    _curIndex--;
                    sc.Base.Append(prev);
                }
            }

            if (presetSup != null && sc.Sup != null)
            {
                AppendSimpleText(sc.Sup, presetSup);
            }

            _curRow.InsertAt(_curIndex, sc);
            if (presetSup != null && !sc.Base.IsEmpty)
            {
                // x -> click x² -> cursor sits immediately AFTER x², ready for "+ 1"!
                _curIndex++;
            }
            else if (sc.Base.IsEmpty)
            {
                _curRow = sc.Base;
                _curIndex = 0;
            }
            else if (sc.Sub != null)
            {
                _curRow = sc.Sub;
                _curIndex = 0;
            }
            else if (sc.Sup != null)
            {
                _curRow = sc.Sup;
                _curIndex = 0;
            }
            RaiseChanged();
        }

        public void InsertDelim(string left, string right)
        {
            PushUndo();
            PrepareForInsert();
            DelimAtom d = new DelimAtom(left, right);
            _curRow.InsertAt(_curIndex, d);
            _curRow = d.Body;
            _curIndex = 0;
            RaiseChanged();
        }

        public void InsertBigOp(string displaySym, string wordSym, bool hasLower, bool hasUpper, string presetLower, string presetUpper)
        {
            PushUndo();
            PrepareForInsert();
            BigOpAtom op = new BigOpAtom(displaySym, wordSym, hasLower, hasUpper);
            if (hasLower && !string.IsNullOrEmpty(presetLower)) AppendSimpleText(op.Lower, presetLower);
            if (hasUpper && !string.IsNullOrEmpty(presetUpper)) AppendSimpleText(op.Upper, presetUpper);

            _curRow.InsertAt(_curIndex, op);
            if (!hasLower && !hasUpper)
            {
                _curIndex++;
            }
            else if (hasLower && string.IsNullOrEmpty(presetLower))
            {
                _curRow = op.Lower;
                _curIndex = 0;
            }
            else if (hasUpper && string.IsNullOrEmpty(presetUpper))
            {
                _curRow = op.Upper;
                _curIndex = 0;
            }
            else
            {
                _curIndex++;
            }
            RaiseChanged();
        }

        public void InsertMatrix(string left, string right, int rows, int cols, string[,] presets, bool isCases)
        {
            PushUndo();
            PrepareForInsert();
            MatrixAtom mat = new MatrixAtom(left, right, rows, cols, isCases);
            if (presets != null)
            {
                for (int r = 0; r < rows && r < presets.GetLength(0); r++)
                {
                    for (int c = 0; c < cols && c < presets.GetLength(1); c++)
                    {
                        if (!string.IsNullOrEmpty(presets[r, c]))
                        {
                            AppendSimpleText(mat.Cells[r][c], presets[r, c]);
                        }
                    }
                }
            }
            _curRow.InsertAt(_curIndex, mat);
            if (presets == null)
            {
                _curRow = mat.Cells[0][0];
                _curIndex = 0;
            }
            else
            {
                _curIndex++;
            }
            RaiseChanged();
        }

        private void AppendSimpleText(MathRow row, string text)
        {
            for (int i = 0; i < text.Length; i++)
            {
                char ch = text[i];
                if (ch == ' ') continue;
                bool isOp = (ch == '+' || ch == '-' || ch == '=' || ch == '<' || ch == '>');
                bool isLetter = (ch >= 'a' && ch <= 'z') || (ch >= 'A' && ch <= 'Z');
                string disp = ch == '-' ? "\u2212" : ch.ToString();
                row.Append(new CharAtom(disp, ch.ToString(), isOp, isLetter));
            }
        }

        public void ExitToOuterRight()
        {
            if (_curRow.ParentAtom != null && _curRow.ParentAtom.ParentRow != null)
            {
                MathAtom atom = _curRow.ParentAtom;
                MathRow pRow = atom.ParentRow;
                int idx = pRow.Items.IndexOf(atom);
                SetCursor(pRow, idx >= 0 ? idx + 1 : pRow.Items.Count);
            }
            else
            {
                SetCursor(_root, _root.Items.Count);
            }
        }

        public void MoveRight()
        {
            if (_selectedAtom != null && _selectedAtom.ParentRow != null)
            {
                MathRow pRow = _selectedAtom.ParentRow;
                int idx = pRow.Items.IndexOf(_selectedAtom);
                SetCursor(pRow, idx >= 0 ? idx + 1 : pRow.Items.Count);
                return;
            }
            if (_curIndex < _curRow.Items.Count)
            {
                MathAtom next = _curRow.Items[_curIndex];
                List<MathRow> slots = next.GetSlots();
                if (slots.Count > 0)
                {
                    SetCursor(slots[0], 0);
                }
                else
                {
                    SetCursor(_curRow, _curIndex + 1);
                }
                return;
            }
            // At end of current slot -> step to next cell in matrix OR exit strictly OUTSIDE container!
            if (_curRow.ParentAtom != null && _curRow.ParentAtom.ParentRow != null)
            {
                MathAtom atom = _curRow.ParentAtom;
                MatrixAtom mat = atom as MatrixAtom;
                if (mat != null)
                {
                    List<MathRow> slots = mat.GetSlots();
                    int si = slots.IndexOf(_curRow);
                    if (si >= 0 && si + 1 < slots.Count)
                    {
                        SetCursor(slots[si + 1], 0);
                        return;
                    }
                }
                MathRow pRow = atom.ParentRow;
                int idx = pRow.Items.IndexOf(atom);
                SetCursor(pRow, idx >= 0 ? idx + 1 : pRow.Items.Count);
            }
        }

        public void MoveLeft()
        {
            if (_selectedAtom != null && _selectedAtom.ParentRow != null)
            {
                MathRow pRow = _selectedAtom.ParentRow;
                int idx = pRow.Items.IndexOf(_selectedAtom);
                SetCursor(pRow, Math.Max(0, idx));
                return;
            }
            if (_curIndex > 0)
            {
                MathAtom prev = _curRow.Items[_curIndex - 1];
                List<MathRow> slots = prev.GetSlots();
                if (slots.Count > 0)
                {
                    MathRow lastSlot = slots[slots.Count - 1];
                    SetCursor(lastSlot, lastSlot.Items.Count);
                }
                else
                {
                    SetCursor(_curRow, _curIndex - 1);
                }
                return;
            }
            if (_curRow.ParentAtom != null && _curRow.ParentAtom.ParentRow != null)
            {
                MathAtom atom = _curRow.ParentAtom;
                MatrixAtom mat = atom as MatrixAtom;
                if (mat != null)
                {
                    List<MathRow> slots = mat.GetSlots();
                    int si = slots.IndexOf(_curRow);
                    if (si > 0)
                    {
                        SetCursor(slots[si - 1], slots[si - 1].Items.Count);
                        return;
                    }
                }
                MathRow pRow = atom.ParentRow;
                int idx = pRow.Items.IndexOf(atom);
                SetCursor(pRow, Math.Max(0, idx));
            }
        }

        public void MoveDown()
        {
            if (_curRow.ParentAtom == null) return;
            MathAtom atom = _curRow.ParentAtom;
            FracAtom frac = atom as FracAtom;
            if (frac != null && _curRow == frac.Num) { SetCursor(frac.Den, frac.Den.Items.Count); return; }
            ScriptAtom sc = atom as ScriptAtom;
            if (sc != null && _curRow == sc.Sup && sc.Sub != null) { SetCursor(sc.Sub, sc.Sub.Items.Count); return; }
            BigOpAtom bo = atom as BigOpAtom;
            if (bo != null && _curRow == bo.Upper && bo.Lower != null) { SetCursor(bo.Lower, bo.Lower.Items.Count); return; }
            MatrixAtom mat = atom as MatrixAtom;
            if (mat != null)
            {
                for (int r = 0; r < mat.Cells.Count - 1; r++)
                {
                    for (int c = 0; c < mat.Cells[r].Count; c++)
                    {
                        if (mat.Cells[r][c] == _curRow && c < mat.Cells[r + 1].Count)
                        {
                            SetCursor(mat.Cells[r + 1][c], mat.Cells[r + 1][c].Items.Count);
                            return;
                        }
                    }
                }
            }
        }

        public void MoveUp()
        {
            if (_curRow.ParentAtom == null) return;
            MathAtom atom = _curRow.ParentAtom;
            FracAtom frac = atom as FracAtom;
            if (frac != null && _curRow == frac.Den) { SetCursor(frac.Num, frac.Num.Items.Count); return; }
            ScriptAtom sc = atom as ScriptAtom;
            if (sc != null && _curRow == sc.Sub && sc.Sup != null) { SetCursor(sc.Sup, sc.Sup.Items.Count); return; }
            BigOpAtom bo = atom as BigOpAtom;
            if (bo != null && _curRow == bo.Lower && bo.Upper != null) { SetCursor(bo.Upper, bo.Upper.Items.Count); return; }
            MatrixAtom mat = atom as MatrixAtom;
            if (mat != null)
            {
                for (int r = 1; r < mat.Cells.Count; r++)
                {
                    for (int c = 0; c < mat.Cells[r].Count; c++)
                    {
                        if (mat.Cells[r][c] == _curRow && c < mat.Cells[r - 1].Count)
                        {
                            SetCursor(mat.Cells[r - 1][c], mat.Cells[r - 1][c].Items.Count);
                            return;
                        }
                    }
                }
            }
        }

        public void Backspace()
        {
            if (_selectedAtom != null)
            {
                DeleteSelectedAtom();
                return;
            }
            if (_curIndex > 0)
            {
                MathAtom prev = _curRow.Items[_curIndex - 1];
                if (prev is CharAtom || prev.GetSlots().Count == 0 || prev.IsAllEmpty())
                {
                    PushUndo();
                    _curRow.Items.RemoveAt(_curIndex - 1);
                    _curIndex--;
                    RaiseChanged();
                    return;
                }
                // Non-empty compound block: highlight whole block so one more Backspace deletes it completely!
                _selectedAtom = prev;
                _caretVisible = true;
                Render();
                return;
            }
            if (_curRow.ParentAtom != null && _curRow.ParentAtom.ParentRow != null)
            {
                MathAtom atom = _curRow.ParentAtom;
                MathRow pRow = atom.ParentRow;
                int idx = pRow.Items.IndexOf(atom);
                if (atom.IsAllEmpty() && idx >= 0)
                {
                    PushUndo();
                    pRow.Items.RemoveAt(idx);
                    _curRow = pRow;
                    _curIndex = idx;
                    RaiseChanged();
                }
                else
                {
                    // Never trap user inside an orphaned/partial structure like [□]^(-x^□): highlight whole block!
                    _curRow = pRow;
                    _curIndex = Math.Max(0, idx);
                    _selectedAtom = atom;
                    _caretVisible = true;
                    Render();
                }
            }
        }

        public void DeleteForward()
        {
            if (_selectedAtom != null)
            {
                DeleteSelectedAtom();
                return;
            }
            if (_curIndex < _curRow.Items.Count)
            {
                MathAtom next = _curRow.Items[_curIndex];
                if (next is CharAtom || next.GetSlots().Count == 0 || next.IsAllEmpty())
                {
                    PushUndo();
                    _curRow.Items.RemoveAt(_curIndex);
                    RaiseChanged();
                    return;
                }
                _selectedAtom = next;
                _caretVisible = true;
                Render();
            }
        }

        public void LoadPreset(string key)
        {
            if (!_root.IsEmpty) PushUndo();
            _selectedAtom = null;
            _root = new MathRow(null);
            _curRow = _root;
            _curIndex = 0;

            if (key == "quadratic")
            {
                AppendSimpleText(_root, "x=");
                FracAtom f = new FracAtom();
                AppendSimpleText(f.Num, "-b");
                f.Num.Append(new CharAtom("\u00B1", "\u00B1", true, false));
                SqrtAtom sq = new SqrtAtom(false);
                ScriptAtom b2 = new ScriptAtom(true, false);
                AppendSimpleText(b2.Base, "b");
                AppendSimpleText(b2.Sup, "2");
                sq.Body.Append(b2);
                AppendSimpleText(sq.Body, "-4ac");
                f.Num.Append(sq);
                AppendSimpleText(f.Den, "2a");
                _root.Append(f);
            }
            else if (key == "gaussian")
            {
                BigOpAtom ig = new BigOpAtom("\u222B", "\u222B", true, true);
                ig.Lower.Append(new CharAtom("-\u221E", "-\u221E", false, false));
                ig.Upper.Append(new CharAtom("\u221E", "\u221E", false, false));
                _root.Append(ig);
                ScriptAtom ex = new ScriptAtom(true, false);
                ex.Base.Append(new CharAtom("e", "e", false, true));
                ScriptAtom nx2 = new ScriptAtom(true, false);
                AppendSimpleText(nx2.Base, "-x");
                AppendSimpleText(nx2.Sup, "2");
                ex.Sup.Append(nx2);
                _root.Append(ex);
                AppendSimpleText(_root, "dx=");
                SqrtAtom sp = new SqrtAtom(false);
                sp.Body.Append(new CharAtom("\u03C0", "\u03C0", false, true));
                _root.Append(sp);
            }
            else if (key == "euler")
            {
                ScriptAtom eip = new ScriptAtom(true, false);
                eip.Base.Append(new CharAtom("e", "e", false, true));
                eip.Sup.Append(new CharAtom("i", "i", false, true));
                eip.Sup.Append(new CharAtom("\u03C0", "\u03C0", false, true));
                _root.Append(eip);
                AppendSimpleText(_root, "+1=0");
            }
            else if (key == "normal_dist")
            {
                AppendSimpleText(_root, "p(x)=");
                FracAtom f = new FracAtom();
                AppendSimpleText(f.Num, "1");
                f.Den.Append(new CharAtom("\u03C3", "\u03C3", false, true));
                SqrtAtom s = new SqrtAtom(false);
                AppendSimpleText(s.Body, "2");
                s.Body.Append(new CharAtom("\u03C0", "\u03C0", false, true));
                f.Den.Append(s);
                _root.Append(f);
                ScriptAtom ex = new ScriptAtom(true, false);
                ex.Base.Append(new CharAtom("e", "e", false, true));
                ex.Sup.Append(new CharAtom("\u2212", "-", false, false));
                FracAtom fe = new FracAtom();
                ScriptAtom p2 = new ScriptAtom(true, false);
                DelimAtom dm = new DelimAtom("(", ")");
                AppendSimpleText(dm.Body, "x-");
                dm.Body.Append(new CharAtom("\u03BC", "\u03BC", false, true));
                p2.Base.Append(dm);
                AppendSimpleText(p2.Sup, "2");
                fe.Num.Append(p2);
                AppendSimpleText(fe.Den, "2");
                ScriptAtom sg2 = new ScriptAtom(true, false);
                sg2.Base.Append(new CharAtom("\u03C3", "\u03C3", false, true));
                AppendSimpleText(sg2.Sup, "2");
                fe.Den.Append(sg2);
                ex.Sup.Append(fe);
                _root.Append(ex);
            }
            else if (key == "mat2")
            {
                _root.Append(MakePresetMatrix("(", ")", 2, 2, new string[,] { { "a", "b" }, { "c", "d" } }, false));
            }
            else if (key == "mat3")
            {
                _root.Append(MakePresetMatrix("(", ")", 3, 3, new string[,] { { "a", "b", "c" }, { "d", "e", "f" }, { "g", "h", "i" } }, false));
            }
            else if (key == "bmat2")
            {
                _root.Append(MakePresetMatrix("[", "]", 2, 2, new string[,] { { "1", "0" }, { "0", "1" } }, false));
            }
            else if (key == "cases")
            {
                AppendSimpleText(_root, "f(x)=");
                MatrixAtom m = new MatrixAtom("{", "", 2, 2, true);
                ScriptAtom x2 = new ScriptAtom(true, false);
                AppendSimpleText(x2.Base, "x");
                AppendSimpleText(x2.Sup, "2");
                m.Cells[0][0].Append(x2);
                AppendSimpleText(m.Cells[0][1], "x");
                m.Cells[0][1].Append(new CharAtom("\u2265", "\u2265", true, false));
                AppendSimpleText(m.Cells[0][1], "0");
                AppendSimpleText(m.Cells[1][0], "-x");
                AppendSimpleText(m.Cells[1][1], "x<0");
                _root.Append(m);
            }

            _curRow = _root;
            _curIndex = _root.Items.Count;
            RaiseChanged();
        }

        private MatrixAtom MakePresetMatrix(string l, string r, int rows, int cols, string[,] vals, bool isCases)
        {
            MatrixAtom m = new MatrixAtom(l, r, rows, cols, isCases);
            for (int i = 0; i < rows; i++)
            {
                for (int j = 0; j < cols; j++)
                {
                    AppendSimpleText(m.Cells[i][j], vals[i, j]);
                }
            }
            return m;
        }

        protected override void OnPreviewKeyDown(KeyEventArgs e)
        {
            if ((Keyboard.Modifiers & ModifierKeys.Control) == ModifierKeys.Control)
            {
                if (e.Key == Key.Z)
                {
                    if ((Keyboard.Modifiers & ModifierKeys.Shift) == ModifierKeys.Shift) Redo();
                    else Undo();
                    e.Handled = true;
                    return;
                }
                if (e.Key == Key.Y)
                {
                    Redo();
                    e.Handled = true;
                    return;
                }
            }
            if (e.Key == Key.Escape && _selectedAtom != null) { _selectedAtom = null; Render(); e.Handled = true; return; }
            if (e.Key == Key.Left) { MoveLeft(); e.Handled = true; return; }
            if (e.Key == Key.Right) { MoveRight(); e.Handled = true; return; }
            if (e.Key == Key.Up) { MoveUp(); e.Handled = true; return; }
            if (e.Key == Key.Down) { MoveDown(); e.Handled = true; return; }
            if (e.Key == Key.Back) { Backspace(); e.Handled = true; return; }
            if (e.Key == Key.Delete) { DeleteForward(); e.Handled = true; return; }
            if (e.Key == Key.Home) { SetCursor(_root, 0); e.Handled = true; return; }
            if (e.Key == Key.End) { SetCursor(_root, _root.Items.Count); e.Handled = true; return; }
            if (e.Key == Key.Tab) { ExitToOuterRight(); e.Handled = true; return; }
            if (e.Key == Key.Space) { ExitToOuterRight(); e.Handled = true; return; }
            base.OnPreviewKeyDown(e);
        }

        protected override void OnPreviewTextInput(TextCompositionEventArgs e)
        {
            if (string.IsNullOrEmpty(e.Text)) return;
            for (int i = 0; i < e.Text.Length; i++)
            {
                char ch = e.Text[i];
                if (ch == '\r' || ch == '\n' || ch == '\t' || ch == '\b' || ch == ' ') continue;
                if (ch == '/') { InsertFraction(true); continue; }
                if (ch == '^') { InsertScript(true, false, null); continue; }
                if (ch == '_') { InsertScript(false, true, null); continue; }
                if (ch == '(') { InsertDelim("(", ")"); continue; }
                if (ch == '[') { InsertDelim("[", "]"); continue; }
                if (ch == '|') { InsertDelim("|", "|"); continue; }
                if (ch == '*' || ch == '\u00D7') { InsertChar("\u00D7", "\u00D7", true, false); continue; }
                if (ch == '+' || ch == '-' || ch == '=' || ch == '<' || ch == '>')
                {
                    string disp = ch == '-' ? "\u2212" : ch.ToString();
                    InsertChar(disp, ch.ToString(), true, false);
                    continue;
                }
                bool isLetter = (ch >= 'a' && ch <= 'z') || (ch >= 'A' && ch <= 'Z');
                InsertChar(ch.ToString(), ch.ToString(), false, isLetter);
            }
            e.Handled = true;
        }

        private void Render()
        {
            _liveCaretEl = null;
            _canvasPad.Child = RenderRow(_root, 22.0, true);
        }

        private Border MakeCaret(double fontSize)
        {
            Border caret = new Border
            {
                Width = 1.9,
                Height = Math.Max(14, fontSize * 1.02),
                Background = CaretBrush,
                CornerRadius = new CornerRadius(1),
                Margin = new Thickness(0.5, 0, 0.5, 0),
                VerticalAlignment = VerticalAlignment.Center,
                Opacity = _caretVisible ? 1.0 : 0.0
            };
            _liveCaretEl = caret;
            return caret;
        }

        private UIElement RenderRow(MathRow row, double fontSize, bool isRoot)
        {
            bool rowIsCur = (row == _curRow);

            // Empty slot renders as a directly clickable blue box (just like Photomath/GeoGebra!)
            if (row.IsEmpty)
            {
                double w = isRoot ? 32 : Math.Max(16, fontSize * 0.85);
                double h = isRoot ? 30 : Math.Max(20, fontSize * 1.05);
                Border slot = new Border
                {
                    MinWidth = w,
                    MinHeight = h,
                    Background = rowIsCur ? ActiveSlotBgBrush : SlotBgBrush,
                    BorderBrush = rowIsCur ? ActiveSlotBorderBrush : SlotBorderBrush,
                    BorderThickness = new Thickness(rowIsCur ? 1.6 : 1.0),
                    CornerRadius = new CornerRadius(4),
                    Padding = new Thickness(3, 1, 3, 1),
                    Margin = new Thickness(2, 1, 2, 1),
                    VerticalAlignment = VerticalAlignment.Center,
                    HorizontalAlignment = HorizontalAlignment.Center,
                    Cursor = Cursors.IBeam
                };
                if (rowIsCur)
                {
                    slot.Child = MakeCaret(fontSize * 0.88);
                }
                else if (isRoot)
                {
                    slot.Child = new TextBlock
                    {
                        Text = "点击输入",
                        FontSize = 11,
                        Foreground = new SolidColorBrush(Color.FromRgb(100, 116, 139)),
                        VerticalAlignment = VerticalAlignment.Center,
                        HorizontalAlignment = HorizontalAlignment.Center,
                        Margin = new Thickness(4, 0, 4, 0)
                    };
                }
                MathRow capturedRow = row;
                slot.MouseLeftButtonDown += delegate(object sender, MouseButtonEventArgs e)
                {
                    SetCursor(capturedRow, 0);
                    e.Handled = true;
                };
                return slot;
            }

            StackPanel sp = new StackPanel
            {
                Orientation = Orientation.Horizontal,
                VerticalAlignment = VerticalAlignment.Center
            };

            // Left outer hit zone -> click strictly BEFORE index 0 of this row
            Border leftHit = new Border
            {
                Width = isRoot ? 14 : 6,
                MinHeight = Math.Max(18, fontSize),
                Background = Brushes.Transparent,
                Cursor = Cursors.IBeam
            };
            MathRow capLeft = row;
            leftHit.MouseLeftButtonDown += delegate(object sender, MouseButtonEventArgs e)
            {
                SetCursor(capLeft, 0);
                e.Handled = true;
            };
            sp.Children.Add(leftHit);

            for (int i = 0; i < row.Items.Count; i++)
            {
                if (rowIsCur && _curIndex == i) sp.Children.Add(MakeCaret(fontSize));
                sp.Children.Add(RenderAtom(row.Items[i], row, i, fontSize));
            }
            if (rowIsCur && _curIndex == row.Items.Count) sp.Children.Add(MakeCaret(fontSize));

            // Right outer hit zone -> click strictly AFTER last item (fixes fraction + '=' bug!)
            Border rightHit = new Border
            {
                Width = isRoot ? 46 : 7,
                MinHeight = Math.Max(18, fontSize),
                Background = Brushes.Transparent,
                Cursor = Cursors.IBeam
            };
            MathRow capRight = row;
            int endIdx = row.Items.Count;
            rightHit.MouseLeftButtonDown += delegate(object sender, MouseButtonEventArgs e)
            {
                SetCursor(capRight, endIdx);
                e.Handled = true;
            };
            sp.Children.Add(rightHit);

            // Always show a subtle blue editing box around whichever non-empty child slot is active
            if (!isRoot && rowIsCur)
            {
                return new Border
                {
                    Child = sp,
                    Background = new SolidColorBrush(Color.FromRgb(240, 247, 255)),
                    BorderBrush = new SolidColorBrush(Color.FromRgb(96, 165, 250)),
                    BorderThickness = new Thickness(1.0),
                    CornerRadius = new CornerRadius(4),
                    Padding = new Thickness(1, 0, 1, 0),
                    VerticalAlignment = VerticalAlignment.Center
                };
            }

            return sp;
        }

        private UIElement RenderAtom(MathAtom atom, MathRow parentRow, int idxInRow, double fontSize)
        {
            CharAtom ch = atom as CharAtom;
            if (ch != null)
            {
                TextBlock tb = new TextBlock
                {
                    Text = ch.Display,
                    FontFamily = MathFont,
                    FontSize = Math.Max(9.5, fontSize),
                    FontStyle = ch.IsItalic ? FontStyles.Italic : FontStyles.Normal,
                    Foreground = InkBrush,
                    VerticalAlignment = VerticalAlignment.Center,
                    Margin = ch.IsOperator ? new Thickness(3, 0, 3, 0) : new Thickness(0.5, 0, 0.5, 0),
                    Cursor = Cursors.IBeam
                };
                tb.MouseLeftButtonDown += delegate(object sender, MouseButtonEventArgs e)
                {
                    Point pt = e.GetPosition(tb);
                    bool rightHalf = pt.X >= (tb.ActualWidth * 0.5);
                    SetCursor(parentRow, rightHalf ? idxInRow + 1 : idxInRow);
                    e.Handled = true;
                };
                return tb;
            }

            UIElement inner = null;

            FracAtom frac = atom as FracAtom;
            if (frac != null)
            {
                double subSize = Math.Max(10.0, fontSize * 0.84);
                Grid g = new Grid { VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(3, 0, 3, 0) };
                g.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
                g.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
                g.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });

                Border nWrap = new Border { Child = RenderRow(frac.Num, subSize, false), HorizontalAlignment = HorizontalAlignment.Center, Margin = new Thickness(2, 0, 2, 2) };
                Border bar = new Border { Height = 1.4, Background = InkBrush, HorizontalAlignment = HorizontalAlignment.Stretch };
                Border dWrap = new Border { Child = RenderRow(frac.Den, subSize, false), HorizontalAlignment = HorizontalAlignment.Center, Margin = new Thickness(2, 2, 2, 0) };
                Grid.SetRow(nWrap, 0); Grid.SetRow(bar, 1); Grid.SetRow(dWrap, 2);
                g.Children.Add(nWrap); g.Children.Add(bar); g.Children.Add(dWrap);
                inner = g;
            }
            else if (atom is SqrtAtom)
            {
                SqrtAtom sq = (SqrtAtom)atom;
                StackPanel sp = new StackPanel { Orientation = Orientation.Horizontal, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(2, 0, 2, 0) };
                if (sq.Degree != null)
                {
                    sp.Children.Add(new Border
                    {
                        Child = RenderRow(sq.Degree, Math.Max(8.5, fontSize * 0.56), false),
                        VerticalAlignment = VerticalAlignment.Top,
                        Margin = new Thickness(0, 0, -4, 0)
                    });
                }
                Path hook = new Path
                {
                    Data = Geometry.Parse("M 0,10 L 3,8 L 6,16 L 10,0"),
                    Stroke = InkBrush,
                    StrokeThickness = 1.35,
                    Stretch = Stretch.Fill,
                    Width = Math.Max(8, fontSize * 0.48),
                    VerticalAlignment = VerticalAlignment.Stretch,
                    Margin = new Thickness(0, 0, 0, 1)
                };
                Border bodyWrap = new Border
                {
                    Child = RenderRow(sq.Body, fontSize * 0.94, false),
                    BorderBrush = InkBrush,
                    BorderThickness = new Thickness(0, 1.3, 0, 0),
                    Padding = new Thickness(2, 2, 3, 0),
                    VerticalAlignment = VerticalAlignment.Center
                };
                sp.Children.Add(hook);
                sp.Children.Add(bodyWrap);
                inner = sp;
            }
            else if (atom is ScriptAtom)
            {
                ScriptAtom sc = (ScriptAtom)atom;
                StackPanel sp = new StackPanel { Orientation = Orientation.Horizontal, VerticalAlignment = VerticalAlignment.Center };
                sp.Children.Add(RenderRow(sc.Base, fontSize, false));
                double scSize = Math.Max(9.0, fontSize * 0.68);
                if (sc.Sub != null && sc.Sup != null)
                {
                    Grid g = new Grid { VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(0.5, 0, 1, 0) };
                    g.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
                    g.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
                    Border supW = new Border { Child = RenderRow(sc.Sup, scSize, false), VerticalAlignment = VerticalAlignment.Top, Margin = new Thickness(0, -3, 0, 1) };
                    Border subW = new Border { Child = RenderRow(sc.Sub, scSize, false), VerticalAlignment = VerticalAlignment.Bottom, Margin = new Thickness(0, 1, 0, -2) };
                    Grid.SetRow(supW, 0); Grid.SetRow(subW, 1);
                    g.Children.Add(supW); g.Children.Add(subW);
                    sp.Children.Add(g);
                }
                else if (sc.Sup != null)
                {
                    sp.Children.Add(new Border { Child = RenderRow(sc.Sup, scSize, false), VerticalAlignment = VerticalAlignment.Top, Margin = new Thickness(0.5, -4, 1, 0) });
                }
                else if (sc.Sub != null)
                {
                    sp.Children.Add(new Border { Child = RenderRow(sc.Sub, scSize, false), VerticalAlignment = VerticalAlignment.Bottom, Margin = new Thickness(0.5, 0, 1, -4) });
                }
                inner = sp;
            }
            else if (atom is DelimAtom)
            {
                DelimAtom dm = (DelimAtom)atom;
                inner = WrapWithTallDelims(dm.Left, RenderRow(dm.Body, fontSize, false), dm.Right);
            }
            else if (atom is BigOpAtom)
            {
                BigOpAtom bo = (BigOpAtom)atom;
                Grid g = new Grid { VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(2, 0, 3, 0) };
                g.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
                g.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
                g.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
                double limSize = Math.Max(8.5, fontSize * 0.62);
                if (bo.Upper != null)
                {
                    Border uw = new Border { Child = RenderRow(bo.Upper, limSize, false), HorizontalAlignment = HorizontalAlignment.Center, Margin = new Thickness(0, 0, 0, -1) };
                    Grid.SetRow(uw, 0);
                    g.Children.Add(uw);
                }
                TextBlock sym = new TextBlock
                {
                    Text = bo.DisplaySym,
                    FontFamily = MathFont,
                    FontSize = bo.WordSym == "lim" ? fontSize * 0.95 : fontSize * 1.4,
                    Foreground = InkBrush,
                    HorizontalAlignment = HorizontalAlignment.Center,
                    VerticalAlignment = VerticalAlignment.Center,
                    Margin = new Thickness(1, -2, 1, -2)
                };
                Grid.SetRow(sym, 1);
                g.Children.Add(sym);
                if (bo.Lower != null)
                {
                    Border lw = new Border { Child = RenderRow(bo.Lower, limSize, false), HorizontalAlignment = HorizontalAlignment.Center, Margin = new Thickness(0, -1, 0, 0) };
                    Grid.SetRow(lw, 2);
                    g.Children.Add(lw);
                }
                inner = g;
            }
            else if (atom is MatrixAtom)
            {
                MatrixAtom mat = (MatrixAtom)atom;
                double cellSize = Math.Max(10.0, fontSize * 0.80);
                Grid g = new Grid { VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(2, 1, 2, 1) };
                int cols = mat.Cells.Count > 0 ? mat.Cells[0].Count : 1;
                for (int c = 0; c < cols; c++) g.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
                for (int r = 0; r < mat.Cells.Count; r++) g.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
                for (int r = 0; r < mat.Cells.Count; r++)
                {
                    for (int c = 0; c < mat.Cells[r].Count; c++)
                    {
                        Border cw = new Border
                        {
                            Child = RenderRow(mat.Cells[r][c], cellSize, false),
                            Padding = new Thickness(3, 2, 3, 2),
                            HorizontalAlignment = (mat.IsCases && c == 0) ? HorizontalAlignment.Left : HorizontalAlignment.Center,
                            VerticalAlignment = VerticalAlignment.Center
                        };
                        Grid.SetRow(cw, r);
                        Grid.SetColumn(cw, c);
                        g.Children.Add(cw);
                    }
                }
                inner = WrapWithTallDelims(mat.Left, g, mat.Right);
            }

            if (inner == null) return new Border { Width = 2 };

            bool isSelected = (atom == _selectedAtom);
            Border hitWrap = new Border
            {
                Child = inner,
                Background = isSelected ? ActiveSlotBgBrush : Brushes.Transparent,
                BorderBrush = isSelected ? ActiveSlotBorderBrush : Brushes.Transparent,
                BorderThickness = new Thickness(isSelected ? 1.5 : 0),
                CornerRadius = new CornerRadius(4),
                Padding = isSelected ? new Thickness(2, 1, 2, 1) : new Thickness(0),
                VerticalAlignment = VerticalAlignment.Center,
                Cursor = atom.GetSlots().Count == 0 ? Cursors.IBeam : Cursors.Hand
            };
            hitWrap.MouseLeftButtonDown += delegate(object sender, MouseButtonEventArgs e)
            {
                if (atom.GetSlots().Count == 0)
                {
                    Point pt = e.GetPosition(hitWrap);
                    bool rightHalf = pt.X >= (hitWrap.ActualWidth * 0.5);
                    SetCursor(parentRow, rightHalf ? idxInRow + 1 : idxInRow);
                }
                else
                {
                    _curRow = parentRow;
                    _curIndex = idxInRow + 1;
                    _selectedAtom = atom;
                    _caretVisible = true;
                    try { Focus(); Keyboard.Focus(this); } catch { }
                    Render();
                }
                e.Handled = true;
            };
            return hitWrap;
        }

        private static UIElement WrapWithTallDelims(string left, UIElement body, string right)
        {
            StackPanel sp = new StackPanel { Orientation = Orientation.Horizontal, VerticalAlignment = VerticalAlignment.Center };
            if (!string.IsNullOrEmpty(left)) sp.Children.Add(MakeTallDelim(left));
            sp.Children.Add(body);
            if (!string.IsNullOrEmpty(right)) sp.Children.Add(MakeTallDelim(right));
            return sp;
        }

        private static UIElement MakeTallDelim(string d)
        {
            if (d == "|")
            {
                return new Border { Width = 1.4, Background = InkBrush, VerticalAlignment = VerticalAlignment.Stretch, Margin = new Thickness(2.5, 1, 2.5, 1) };
            }
            if (d == "[")
            {
                return new Border { Width = 4.5, BorderBrush = InkBrush, BorderThickness = new Thickness(1.4, 1.4, 0, 1.4), VerticalAlignment = VerticalAlignment.Stretch, Margin = new Thickness(2, 1, 1, 1) };
            }
            if (d == "]")
            {
                return new Border { Width = 4.5, BorderBrush = InkBrush, BorderThickness = new Thickness(0, 1.4, 1.4, 1.4), VerticalAlignment = VerticalAlignment.Stretch, Margin = new Thickness(1, 1, 2, 1) };
            }
            string pathData = d == "(" ? "M 6,0 C 0,8 0,24 6,32"
                            : d == ")" ? "M 0,0 C 6,8 6,24 0,32"
                            : d == "{" ? "M 6,0 C 2,2 3,12 0,16 C 3,20 2,30 6,32"
                            : d == "}" ? "M 0,0 C 4,2 3,12 6,16 C 3,20 4,30 0,32"
                            : null;
            if (pathData != null)
            {
                return new Path
                {
                    Data = Geometry.Parse(pathData),
                    Stroke = InkBrush,
                    StrokeThickness = 1.35,
                    Stretch = Stretch.Fill,
                    Width = 6,
                    VerticalAlignment = VerticalAlignment.Stretch,
                    Margin = new Thickness(1.5, 1, 1.5, 1)
                };
            }
            return new TextBlock { Text = d, FontFamily = MathFont, FontSize = 18, Foreground = InkBrush, VerticalAlignment = VerticalAlignment.Center };
        }
    }
}
