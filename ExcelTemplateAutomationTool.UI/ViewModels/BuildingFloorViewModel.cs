using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Linq;

namespace ExcelTemplateAutomationTool.UI.ViewModels
{
    public sealed class BuildingFloorViewModel : ObservableObject
    {
        public BuildingFloorViewModel(string name, ObservableCollection<BuildingRoomViewModel> rooms)
        {
            Name = name;
            Rooms = rooms;
            foreach (var room in Rooms)
            {
                room.PropertyChanged += RoomPropertyChanged;
            }
        }

        public string Name { get; }

        public ObservableCollection<BuildingRoomViewModel> Rooms { get; }

        public int TotalRoomCount => Rooms.Count;

        public int SelectableRoomCount => Rooms.Count(room => room.IsSelectable);

        public int SelectedRoomCount => Rooms.Count(room => room.IsSelected);

        public int TotalCapacity => Rooms.Sum(room => room.Beds > 0 ? room.Beds : 0);

        public int SelectedCapacity => Rooms.Where(room => room.IsSelected).Sum(room => room.Beds > 0 ? room.Beds : 0);

        public bool IsFullySelected => SelectableRoomCount > 0 &&
                                       Rooms.Where(room => room.IsSelectable).All(room => room.IsSelected);

        public void RefreshSelectionState()
        {
            OnPropertyChanged(nameof(SelectedRoomCount));
            OnPropertyChanged(nameof(SelectedCapacity));
            OnPropertyChanged(nameof(IsFullySelected));
            OnPropertyChanged(nameof(SelectableRoomCount));
        }

        private void RoomPropertyChanged(object sender, PropertyChangedEventArgs e)
        {
            if (e.PropertyName == nameof(BuildingRoomViewModel.IsSelected) ||
                e.PropertyName == nameof(BuildingRoomViewModel.IsSelectable) ||
                e.PropertyName == nameof(BuildingRoomViewModel.Beds))
            {
                RefreshSelectionState();
                OnPropertyChanged(nameof(TotalCapacity));
            }
        }
    }
}
