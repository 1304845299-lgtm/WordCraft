using System;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Shapes;

namespace WordCraft
{
    public class RulerControl : Canvas
    {
        private double _leftChars;
        private double _rightChars;
        private double _firstLineChars;
        private double _hangingChars;
        private const double TotalChars = 36.0;

        public RulerControl()
        {
            Height = 52;
            Background = Brushes.Transparent;
            ClipToBounds = true;
            SizeChanged += delegate { Redraw(); };
        }

        public void UpdateValues(double leftChars, double rightChars, double firstLineChars, double hangingChars)
        {
            _leftChars = Math.Max(0, leftChars);
            _rightChars = Math.Max(0, rightChars);
            _firstLineChars = Math.Max(0, firstLineChars);
            _hangingChars = Math.Max(0, hangingChars);
            Redraw();
        }

        private void Redraw()
        {
            Children.Clear();
            double w = ActualWidth > 40 ? ActualWidth : 310;
            double pad = 10;
            double usable = w - pad * 2;
            if (usable <= 20) return;

            // Outer rounded ruler track
            Rectangle band = new Rectangle();
            band.Width = usable;
            band.Height = 20;
            band.RadiusX = 4;
            band.RadiusY = 4;
            band.Fill = new SolidColorBrush(Color.FromRgb(226, 232, 240));
            band.Stroke = new SolidColorBrush(Color.FromRgb(203, 213, 225));
            band.StrokeThickness = 1;
            SetLeft(band, pad);
            SetTop(band, 14);
            Children.Add(band);

            // Active writable zone highlight
            double startX = pad + Math.Min(usable, (_leftChars / TotalChars) * usable);
            double endX = pad + usable - Math.Min(usable, (_rightChars / TotalChars) * usable);
            if (endX > startX + 2)
            {
                Rectangle active = new Rectangle();
                active.Width = endX - startX;
                active.Height = 18;
                active.RadiusX = 3;
                active.RadiusY = 3;
                active.Fill = Brushes.White;
                SetLeft(active, startX);
                SetTop(active, 15);
                Children.Add(active);
            }

            // Character tick marks
            for (int i = 0; i <= (int)TotalChars; i++)
            {
                double x = pad + (i / TotalChars) * usable;
                bool major = (i % 5 == 0);
                Line tick = new Line();
                tick.X1 = x;
                tick.X2 = x;
                tick.Y1 = major ? 16 : 23;
                tick.Y2 = 33;
                tick.Stroke = new SolidColorBrush(major ? Color.FromRgb(71, 85, 105) : Color.FromRgb(148, 163, 184));
                tick.StrokeThickness = major ? 1.2 : 0.8;
                Children.Add(tick);

                if (major)
                {
                    TextBlock lbl = new TextBlock();
                    lbl.Text = i.ToString();
                    lbl.FontSize = 9;
                    lbl.FontWeight = FontWeights.SemiBold;
                    lbl.Foreground = new SolidColorBrush(Color.FromRgb(100, 116, 139));
                    SetLeft(lbl, x - (i >= 10 ? 5 : 3));
                    SetTop(lbl, 1);
                    Children.Add(lbl);
                }
            }

            // First-line / Hanging marker (top royal blue triangle)
            double effectiveFirst = _hangingChars > 0 ? (_leftChars - _hangingChars) : (_leftChars + _firstLineChars);
            effectiveFirst = Math.Max(0, Math.Min(TotalChars, effectiveFirst));
            double firstX = pad + (effectiveFirst / TotalChars) * usable;
            Polygon topMarker = new Polygon();
            topMarker.Points = new PointCollection(new Point[]
            {
                new Point(firstX - 5, 11),
                new Point(firstX + 5, 11),
                new Point(firstX, 19)
            });
            topMarker.Fill = new SolidColorBrush(Color.FromRgb(37, 99, 235));
            Children.Add(topMarker);

            // Left indent marker (bottom indigo triangle)
            double leftX = pad + (Math.Min(TotalChars, _leftChars) / TotalChars) * usable;
            Polygon leftMarker = new Polygon();
            leftMarker.Points = new PointCollection(new Point[]
            {
                new Point(leftX - 5, 37),
                new Point(leftX + 5, 37),
                new Point(leftX, 29)
            });
            leftMarker.Fill = new SolidColorBrush(Color.FromRgb(79, 70, 229));
            Children.Add(leftMarker);

            // Right indent marker (bottom slate triangle)
            double rightX = pad + usable - (Math.Min(TotalChars, _rightChars) / TotalChars) * usable;
            Polygon rightMarker = new Polygon();
            rightMarker.Points = new PointCollection(new Point[]
            {
                new Point(rightX - 5, 37),
                new Point(rightX + 5, 37),
                new Point(rightX, 29)
            });
            rightMarker.Fill = new SolidColorBrush(Color.FromRgb(71, 85, 105));
            Children.Add(rightMarker);

            TextBlock cap = new TextBlock();
            cap.Text = string.Format("首行 {0:0.##} · 悬挂 {1:0.##} · 左 {2:0.##} · 右 {3:0.##} (字符)",
                _firstLineChars, _hangingChars, _leftChars, _rightChars);
            cap.FontSize = 9.5;
            cap.Foreground = new SolidColorBrush(Color.FromRgb(100, 116, 139));
            SetLeft(cap, pad);
            SetTop(cap, 38);
            Children.Add(cap);
        }
    }
}
