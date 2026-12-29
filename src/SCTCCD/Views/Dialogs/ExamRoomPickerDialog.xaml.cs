using System.Windows;
using System.Windows.Input;
using SCTCCD.ViewModels;

namespace SCTCCD.Views.Dialogs;

public partial class ExamRoomPickerDialog : Window
{
    private readonly AppShellController _shell;

    public string SelectedRoomName { get; private set; } = string.Empty;
    public bool ApplyToAllSelected => ApplyToAllCheck.IsChecked == true;

    public ExamRoomPickerDialog(AppShellController shell, string? currentRoom = null, bool showApplyToAll = true)
    {
        InitializeComponent();
        _shell = shell;
        ApplyToAllCheck.Visibility = showApplyToAll ? Visibility.Visible : Visibility.Collapsed;
        ReloadRooms(currentRoom);
    }

    private void ReloadRooms(string? preferSelect = null)
    {
        var kw = SearchRoomBox.Text?.Trim() ?? string.Empty;
        var filtered = _shell.Workspace.ExamRooms
            .Where(r => string.IsNullOrWhiteSpace(kw) || r.Contains(kw, StringComparison.OrdinalIgnoreCase))
            .OrderBy(r => r, StringComparer.OrdinalIgnoreCase)
            .ToList();

        RoomsListBox.ItemsSource = filtered;
        if (!string.IsNullOrWhiteSpace(preferSelect))
        {
            var match = filtered.FirstOrDefault(r => r.Equals(preferSelect.Trim(), StringComparison.OrdinalIgnoreCase));
            if (match is not null)
            {
                RoomsListBox.SelectedItem = match;
                RoomsListBox.ScrollIntoView(match);
            }
        }
        else if (filtered.Count > 0 && RoomsListBox.SelectedItem is null)
        {
            RoomsListBox.SelectedIndex = 0;
        }
    }

    private void OnSearchChanged(object sender, System.Windows.Controls.TextChangedEventArgs e)
        => ReloadRooms(RoomsListBox.SelectedItem as string);

    private void OnNewRoomKeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Enter)
        {
            OnCreateRoomClick(sender, e);
            e.Handled = true;
        }
    }

    private void OnCreateRoomClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("thêm phòng thi")) return;
        var room = NewRoomBox.Text?.Trim() ?? string.Empty;
        if (string.IsNullOrWhiteSpace(room))
        {
            MessageBox.Show("Vui lòng nhập tên phòng thi / địa điểm thi.", "Thiếu thông tin", MessageBoxButton.OK, MessageBoxImage.Information);
            NewRoomBox.Focus();
            return;
        }

        if (!_shell.AddExamRoom(room))
        {
            // Nếu đã tồn tại thì chọn luôn phòng đó
            NewRoomBox.Clear();
            ReloadRooms(room);
            return;
        }

        NewRoomBox.Clear();
        ReloadRooms(room);
    }

    private void OnDeleteRoomClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("xóa phòng thi")) return;
        if (RoomsListBox.SelectedItem is not string room || string.IsNullOrWhiteSpace(room))
            return;

        if (MessageBox.Show($"Xóa phòng thi '{room}' khỏi danh mục?", "Xác nhận xóa", MessageBoxButton.YesNo, MessageBoxImage.Question) != MessageBoxResult.Yes)
            return;

        _shell.DeleteExamRoom(room);
        ReloadRooms();
    }

    private void OnRoomListDoubleClick(object sender, MouseButtonEventArgs e)
    {
        if (RoomsListBox.SelectedItem is string room && !string.IsNullOrWhiteSpace(room))
        {
            SelectedRoomName = room;
            DialogResult = true;
        }
    }

    private void OnConfirmClick(object sender, RoutedEventArgs e)
    {
        if (RoomsListBox.SelectedItem is string room && !string.IsNullOrWhiteSpace(room))
        {
            SelectedRoomName = room;
            DialogResult = true;
            return;
        }

        var typed = NewRoomBox.Text?.Trim() ?? string.Empty;
        if (!string.IsNullOrWhiteSpace(typed))
        {
            _shell.AddExamRoom(typed);
            SelectedRoomName = typed;
            DialogResult = true;
            return;
        }

        MessageBox.Show("Vui lòng chọn một phòng thi hoặc tạo mới trước.", "Chưa chọn phòng thi", MessageBoxButton.OK, MessageBoxImage.Information);
    }

    private void OnCancelClick(object sender, RoutedEventArgs e)
    {
        DialogResult = false;
    }
}
