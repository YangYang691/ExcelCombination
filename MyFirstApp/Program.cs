using System;
using System.Drawing;
using System.Windows.Forms;

public class SnippingToolForm : Form
{
    private Point startPoint;
    private Rectangle selectionRectangle;
    private bool isSelecting = false;

    public SnippingToolForm()
    {
        this.WindowState = FormWindowState.Maximized;
        this.FormBorderStyle = FormBorderStyle.None;
        this.BackColor = Color.Black;
        this.Opacity = 0.5; // Semi-transparent
        this.MouseDown += SnippingToolForm_MouseDown;
        this.MouseMove += SnippingToolForm_MouseMove;
        this.MouseUp += SnippingToolForm_MouseUp;
        this.Paint += SnippingToolForm_Paint;
        this.KeyDown += SnippingToolForm_KeyDown;
        this.Hide();
    }

    protected override void OnShown(EventArgs e)
    {
        base.OnShown(e);
        this.Hide();
        this.Show();
    }

    private void SnippingToolForm_MouseDown(object sender, MouseEventArgs e)
    {
        if (e.Button == MouseButtons.Left)
        {
            startPoint = e.Location;
            isSelecting = true;
        }
    }

    private void SnippingToolForm_MouseMove(object sender, MouseEventArgs e)
    {
        if (isSelecting)
        {
            selectionRectangle = new Rectangle(Math.Min(startPoint.X, e.X), Math.Min(startPoint.Y, e.Y),
                Math.Abs(startPoint.X - e.X), Math.Abs(startPoint.Y - e.Y));
            this.Invalidate();
        }
    }

    private void SnippingToolForm_MouseUp(object sender, MouseEventArgs e)
    {
        if (isSelecting)
        {
            isSelecting = false;
            CaptureSelection();
            this.Close();
        }
    }

    private void SnippingToolForm_Paint(object sender, PaintEventArgs e)
    {
        if (isSelecting)
        {
            using (Pen pen = new Pen(Color.Red, 2))
            {
                e.Graphics.DrawRectangle(pen, selectionRectangle);
            }
        }
    }

    private void CaptureSelection()
    {
        Bitmap screenshot = new Bitmap(selectionRectangle.Width, selectionRectangle.Height);
        using (Graphics g = Graphics.FromImage(screenshot))
        {
            g.CopyFromScreen(selectionRectangle.Location, Point.Empty, selectionRectangle.Size);
        }
        screenshot.Save("screenshot.png"); // Save screenshot
        MessageBox.Show("Screenshot captured!", "Info", MessageBoxButtons.OK, MessageBoxIcon.Information);
    }

    private void SnippingToolForm_KeyDown(object sender, KeyEventArgs e)
    {
        if (e.KeyCode == Keys.Escape)
        {
            this.Close(); // Exit on Escape
        }
    }

    [STAThread]
    static void Main()
    {
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        var tool = new SnippingToolForm();
        tool.Show();
        Application.Run(tool);
    }
}
