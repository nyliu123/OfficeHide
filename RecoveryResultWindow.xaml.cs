using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows;

namespace DocxAttachmentManager
{
    public partial class RecoveryResultWindow : Window
    {
        internal RecoveryResultWindow(IEnumerable<FileInfo> files)
        {
            InitializeComponent();
            RecoveredList.ItemsSource = files.Select(file => new { file.Name, Size = MainWindow.FormatReadableSize(file.Length) }).ToArray();
        }

        private void CloseResult(object sender, RoutedEventArgs args) => Close();
    }
}
