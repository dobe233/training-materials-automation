using System;
using System.Windows;
using System.Windows.Data;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Media3D;
using ExcelTemplateAutomationTool.UI.ViewModels;

namespace ExcelTemplateAutomationTool.UI.Views
{
    public partial class MainWindow : Window
    {
        private bool _isRoomTileDragging;
        private bool _roomTileDragSelection;
        private BuildingRoomViewModel _lastDraggedRoom;

        public MainWindow()
        {
            InitializeComponent();
            DataContext = new MainViewModel();
        }

        // This view has its own CollectionViewSource. Never filter the manual's actual sessions.
        private void FilterCourse(object sender, FilterEventArgs e)
        {
            var query = CourseQuery?.Text.Trim();
            if (string.IsNullOrEmpty(query)) return;
            var row = e.Item as CourseSessionViewModel;
            if (row == null) return;
            string line = string.Join(" ", row.DateText, row.PeriodText, row.CourseName, row.TeachingUnit);
            e.Accepted = line.IndexOf(query, StringComparison.CurrentCultureIgnoreCase) >= 0;
        }

        private void CourseQuery_Changed(object sender, TextChangedEventArgs e)
        {
            (CourseRows?.ItemsSource as System.ComponentModel.ICollectionView)?.Refresh();
        }

        private void OpenMaterial_Click(object sender, RoutedEventArgs e)
        {
            if (sender is Button button && int.TryParse(button.Tag as string, out int index)
                && index >= 1 && index <= 3)
                Workspace.SelectedIndex = index;
        }

        private void TitleBar_MouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            if (e.ClickCount == 2)
            {
                ToggleMaximize();
                return;
            }

            if (e.LeftButton == MouseButtonState.Pressed)
            {
                DragMove();
            }
        }

        private void MinimizeButton_Click(object sender, RoutedEventArgs e)
        {
            SystemCommands.MinimizeWindow(this);
        }

        private void MaximizeButton_Click(object sender, RoutedEventArgs e)
        {
            ToggleMaximize();
        }

        private void CloseButton_Click(object sender, RoutedEventArgs e)
        {
            SystemCommands.CloseWindow(this);
        }

        private void ToggleMaximize()
        {
            if (WindowState == WindowState.Maximized)
            {
                SystemCommands.RestoreWindow(this);
            }
            else
            {
                SystemCommands.MaximizeWindow(this);
            }
        }

        private void FloorSelectButton_Click(object sender, RoutedEventArgs e)
        {
            var button = sender as Button;
            var floor = button?.DataContext as BuildingFloorViewModel;
            var viewModel = DataContext as MainViewModel;
            viewModel?.ToggleFloorSelection(floor);
        }

        private void RoomTile_PreviewMouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            var tile = sender as ToggleButton;
            var room = tile?.DataContext as BuildingRoomViewModel;
            var viewModel = DataContext as MainViewModel;
            if (tile == null || room == null || viewModel == null)
            {
                return;
            }

            if (!room.IsSelectable)
            {
                e.Handled = true;
                return;
            }

            _isRoomTileDragging = true;
            _roomTileDragSelection = !room.IsSelected;
            ApplyRoomTileDragSelection(room);
            e.Handled = true;
        }

        private void LockRoomMenuItem_Click(object sender, RoutedEventArgs e)
        {
            SetRoomLock(sender, true);
        }

        private void UnlockRoomMenuItem_Click(object sender, RoutedEventArgs e)
        {
            SetRoomLock(sender, false);
        }

        private void SetRoomLock(object sender, bool isLocked)
        {
            var menuItem = sender as MenuItem;
            var room = menuItem?.DataContext as BuildingRoomViewModel;
            var viewModel = DataContext as MainViewModel;
            viewModel?.SetRoomLock(room, isLocked);
        }

        private void BuildingRoomMatrix_PreviewMouseMove(object sender, MouseEventArgs e)
        {
            if (!_isRoomTileDragging)
            {
                return;
            }

            if (e.LeftButton != MouseButtonState.Pressed)
            {
                EndRoomTileDrag();
                return;
            }

            var tile = FindVisualParent<ToggleButton>(e.OriginalSource as DependencyObject);
            ApplyRoomTileDragSelection(tile?.DataContext as BuildingRoomViewModel);
        }

        private void BuildingRoomMatrix_PreviewMouseLeftButtonUp(object sender, MouseButtonEventArgs e)
        {
            EndRoomTileDrag();
        }

        private void BuildingRoomMatrix_MouseLeave(object sender, MouseEventArgs e)
        {
            if (e.LeftButton != MouseButtonState.Pressed)
            {
                EndRoomTileDrag();
            }
        }

        protected override void OnPreviewMouseLeftButtonUp(MouseButtonEventArgs e)
        {
            base.OnPreviewMouseLeftButtonUp(e);
            EndRoomTileDrag();
        }

        private void ApplyRoomTileDragSelection(BuildingRoomViewModel room)
        {
            if (room == null || ReferenceEquals(room, _lastDraggedRoom))
            {
                return;
            }

            var previousRoom = _lastDraggedRoom;
            _lastDraggedRoom = room;
            var viewModel = DataContext as MainViewModel;
            viewModel?.ApplyRoomTileRangeSelection(previousRoom, room, _roomTileDragSelection);
        }

        private void EndRoomTileDrag()
        {
            if (!_isRoomTileDragging)
            {
                return;
            }

            _isRoomTileDragging = false;
            _lastDraggedRoom = null;
        }

        private static T FindVisualParent<T>(DependencyObject source) where T : DependencyObject
        {
            while (source != null)
            {
                var match = source as T;
                if (match != null)
                {
                    return match;
                }

                source = GetParent(source);
            }

            return null;
        }

        private static DependencyObject GetParent(DependencyObject source)
        {
            var contentElement = source as ContentElement;
            if (contentElement != null)
            {
                var contentParent = ContentOperations.GetParent(contentElement);
                if (contentParent != null)
                {
                    return contentParent;
                }

                var frameworkContentElement = contentElement as FrameworkContentElement;
                return frameworkContentElement?.Parent;
            }

            if (source is Visual || source is Visual3D)
            {
                return VisualTreeHelper.GetParent(source);
            }

            return LogicalTreeHelper.GetParent(source);
        }
    }
}
