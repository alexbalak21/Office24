using System;
using System.Windows.Forms;

class App {
    [STAThread]
    static void Main() {
        Application.EnableVisualStyles();
        var form = new Form { Text = "Office 2024 Installer", Width = 420, Height = 300 };
        var btn = new Button { Text = "Hello", Left = 20, Top = 20, Width = 150, Height = 40 };
        btn.Click += (s, e) => MessageBox.Show("It works");
        form.Controls.Add(btn);
        Application.Run(form);
    }
}