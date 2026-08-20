// GraphRenderer_Simple.cs
// Version SANS gestion des arêtes bidirectionnelles.
// Layout force-directed natif C# (WPF) + flèches + couleurs par catégorie.
//
// .csproj requis :
// <PropertyGroup>
//   <OutputType>Exe</OutputType>
//   <TargetFramework>net8.0-windows</TargetFramework>
//   <UseWPF>true</UseWPF>
// </PropertyGroup>

using System;
using System.Collections.Generic;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Shapes;

public class GraphNode
{
    public string Id { get; set; }
    public double X, Y;
    public double Vx, Vy;
}

public class GraphRenderer
{
    private readonly List<GraphNode> _nodes = new();
    private readonly List<(string A, string B)> _edges;
    private readonly Dictionary<string, GraphNode> _index = new();

    // Catégorie par noeud (exemple arbitraire)
    private readonly Dictionary<string, string> _categories = new()
    {
        ["A"] = "Serveur",
        ["B"] = "Serveur",
        ["C"] = "Client",
        ["D"] = "Client",
        ["E"] = "Base de données",
    };

    private readonly Dictionary<string, Color> _palette = new()
    {
        ["Serveur"] = Color.FromRgb(0x40, 0x80, 0xFF),
        ["Client"] = Color.FromRgb(0xFF, 0x7A, 0x45),
        ["Base de données"] = Color.FromRgb(0x36, 0xC4, 0x8F),
    };
    private readonly Color _defaultColor = Color.FromRgb(0x99, 0x99, 0x99);

    public GraphRenderer(List<(string, string)> edges)
    {
        _edges = edges;
        foreach (var (a, b) in edges)
        {
            AddNode(a);
            AddNode(b);
        }
    }

    private void AddNode(string id)
    {
        if (_index.ContainsKey(id)) return;
        var rnd = new Random(id.GetHashCode());
        var n = new GraphNode { Id = id, X = rnd.Next(0, 600), Y = rnd.Next(0, 600) };
        _nodes.Add(n);
        _index[id] = n;
    }

    private Color GetNodeColor(string nodeId)
    {
        if (_categories.TryGetValue(nodeId, out var cat) && _palette.TryGetValue(cat, out var color))
            return color;
        return _defaultColor;
    }

    // Algorithme force-directed (Fruchterman-Reingold simplifié)
    public void ComputeLayout(int iterations = 300, double width = 700, double height = 700)
    {
        double k = Math.Sqrt((width * height) / _nodes.Count);

        for (int iter = 0; iter < iterations; iter++)
        {
            // Répulsion entre tous les noeuds
            foreach (var v in _nodes)
            {
                double dx = 0, dy = 0;
                foreach (var u in _nodes)
                {
                    if (u == v) continue;
                    double diffX = v.X - u.X, diffY = v.Y - u.Y;
                    double dist = Math.Max(Math.Sqrt(diffX * diffX + diffY * diffY), 0.01);
                    double force = (k * k) / dist;
                    dx += (diffX / dist) * force;
                    dy += (diffY / dist) * force;
                }
                v.Vx = dx; v.Vy = dy;
            }

            // Attraction le long des arêtes
            foreach (var (a, b) in _edges)
            {
                var n1 = _index[a]; var n2 = _index[b];
                double diffX = n1.X - n2.X, diffY = n1.Y - n2.Y;
                double dist = Math.Max(Math.Sqrt(diffX * diffX + diffY * diffY), 0.01);
                double force = (dist * dist) / k;
                double fx = (diffX / dist) * force, fy = (diffY / dist) * force;
                n1.Vx -= fx; n1.Vy -= fy;
                n2.Vx += fx; n2.Vy += fy;
            }

            // Application + limitation au canvas (avec refroidissement)
            double temp = width / 10.0 * (1 - (double)iter / iterations);
            foreach (var v in _nodes)
            {
                double disp = Math.Max(Math.Sqrt(v.Vx * v.Vx + v.Vy * v.Vy), 0.01);
                v.X += (v.Vx / disp) * Math.Min(disp, temp);
                v.Y += (v.Vy / disp) * Math.Min(disp, temp);
                v.X = Math.Min(width - 40, Math.Max(40, v.X));
                v.Y = Math.Min(height - 40, Math.Max(40, v.Y));
            }
        }
    }

    private void DrawArrow(Canvas canvas, GraphNode from, GraphNode to, double nodeRadius = 18)
    {
        double dx = to.X - from.X, dy = to.Y - from.Y;
        double dist = Math.Max(Math.Sqrt(dx * dx + dy * dy), 0.01);
        double ux = dx / dist, uy = dy / dist;

        // Points ajustés pour s'arrêter au bord des cercles (pas au centre)
        var start = new Point(from.X + ux * nodeRadius, from.Y + uy * nodeRadius);
        var end = new Point(to.X - ux * nodeRadius, to.Y - uy * nodeRadius);

        var line = new Line
        {
            X1 = start.X, Y1 = start.Y, X2 = end.X, Y2 = end.Y,
            Stroke = Brushes.Gray,
            StrokeThickness = 1.5
        };
        canvas.Children.Add(line);

        DrawArrowHead(canvas, start, end);
    }

    private void DrawArrowHead(Canvas canvas, Point from, Point to, double length = 12, double width = 7)
    {
        double dx = to.X - from.X, dy = to.Y - from.Y;
        double dist = Math.Max(Math.Sqrt(dx * dx + dy * dy), 0.01);
        double ux = dx / dist, uy = dy / dist;

        var p2 = new Point(to.X - length * ux + width * uy, to.Y - length * uy - width * ux);
        var p3 = new Point(to.X - length * ux - width * uy, to.Y - length * uy + width * ux);

        var arrowHead = new Polygon
        {
            Points = new PointCollection { to, p2, p3 },
            Fill = Brushes.Gray
        };
        canvas.Children.Add(arrowHead);
    }

    private void DrawLegend(Canvas canvas, double canvasWidth)
    {
        double x = canvasWidth - 140, y = 20;
        foreach (var (category, color) in _palette)
        {
            var dot = new Ellipse { Width = 14, Height = 14, Fill = new SolidColorBrush(color) };
            Canvas.SetLeft(dot, x);
            Canvas.SetTop(dot, y);
            canvas.Children.Add(dot);

            var label = new TextBlock { Text = category, FontSize = 12, Foreground = Brushes.Black };
            Canvas.SetLeft(label, x + 20);
            Canvas.SetTop(label, y - 2);
            canvas.Children.Add(label);

            y += 22;
        }
    }

    public void SaveAsPng(string path, double width = 700, double height = 700)
    {
        var canvas = new Canvas
        {
            Width = width,
            Height = height,
            Background = Brushes.White
        };

        // Arêtes (simples, non orientées en paires)
        foreach (var (a, b) in _edges)
        {
            DrawArrow(canvas, _index[a], _index[b]);
        }

        // Noeuds
        foreach (var n in _nodes)
        {
            var ellipse = new Ellipse
            {
                Width = 36, Height = 36,
                Fill = new SolidColorBrush(GetNodeColor(n.Id)),
                Stroke = Brushes.White,
                StrokeThickness = 2
            };
            Canvas.SetLeft(ellipse, n.X - 18);
            Canvas.SetTop(ellipse, n.Y - 18);
            canvas.Children.Add(ellipse);

            var label = new TextBlock
            {
                Text = n.Id,
                Foreground = Brushes.White,
                FontWeight = FontWeights.Bold,
                FontSize = 12
            };
            Canvas.SetLeft(label, n.X - (n.Id.Length * 3.2));
            Canvas.SetTop(label, n.Y - 8);
            canvas.Children.Add(label);
        }

        DrawLegend(canvas, width);

        canvas.Measure(new Size(width, height));
        canvas.Arrange(new Rect(0, 0, width, height));
        canvas.UpdateLayout();

        var rtb = new RenderTargetBitmap((int)width, (int)height, 96, 96, PixelFormats.Pbgra32);
        rtb.Render(canvas);

        var encoder = new PngBitmapEncoder();
        encoder.Frames.Add(BitmapFrame.Create(rtb));
        using var fs = new FileStream(path, FileMode.Create);
        encoder.Save(fs);
    }
}

class Program
{
    [STAThread]
    static void Main()
    {
        var edges = new List<(string, string)>
        {
            ("A", "B"), ("A", "C"), ("B", "D"),
            ("C", "D"), ("D", "E"), ("E", "A")
        };

        var graph = new GraphRenderer(edges);
        graph.ComputeLayout();
        graph.SaveAsPng("graph_simple.png");
        Console.WriteLine("Graphe généré : graph_simple.png");
    }
}
