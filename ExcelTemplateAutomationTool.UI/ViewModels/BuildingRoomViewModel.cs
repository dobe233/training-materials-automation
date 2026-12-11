using ExcelTemplateAutomationTool.Core.Models;

namespace ExcelTemplateAutomationTool.UI.ViewModels
{
    public sealed class BuildingRoomViewModel : ObservableObject
    {
        private readonly BuildingRoom _room;
        private bool _isSelected;
        private bool _isSelectable = true;

        public BuildingRoomViewModel(BuildingRoom room)
        {
            _room = room;
        }

        public BuildingRoom ToModel()
        {
            return new BuildingRoom
            {
                Id = Id,
                BuildingName = BuildingName,
                Campus = Campus,
                FormerName = FormerName,
                SourceFile = SourceFile,
                RoomNumber = RoomNumber,
                Floor = Floor,
                RoomIndex = RoomIndex,
                RoomType = RoomType,
                Beds = Beds,
                IsLocked = IsLocked,
                Notes = Notes
            };
        }

        public bool IsSelected
        {
            get => _isSelected;
            set => SetProperty(ref _isSelected, value);
        }

        public bool IsSelectable
        {
            get => _isSelectable;
            set => SetProperty(ref _isSelectable, value);
        }

        public bool IsLocked
        {
            get => _room.IsLocked;
            set
            {
                if (_room.IsLocked != value)
                {
                    _room.IsLocked = value;
                    OnPropertyChanged();
                    OnPropertyChanged(nameof(IsUnlocked));
                }
            }
        }

        public bool IsUnlocked => !IsLocked;

        public int Id
        {
            get => _room.Id;
            set
            {
                if (_room.Id != value)
                {
                    _room.Id = value;
                    OnPropertyChanged();
                }
            }
        }

        public string BuildingName
        {
            get => _room.BuildingName;
            set
            {
                if (_room.BuildingName != value)
                {
                    _room.BuildingName = value;
                    OnPropertyChanged();
                }
            }
        }

        public string Campus
        {
            get => _room.Campus;
            set
            {
                if (_room.Campus != value)
                {
                    _room.Campus = value;
                    OnPropertyChanged();
                }
            }
        }

        public string FormerName
        {
            get => _room.FormerName;
            set
            {
                if (_room.FormerName != value)
                {
                    _room.FormerName = value;
                    OnPropertyChanged();
                }
            }
        }

        public string SourceFile
        {
            get => _room.SourceFile;
            set
            {
                if (_room.SourceFile != value)
                {
                    _room.SourceFile = value;
                    OnPropertyChanged();
                }
            }
        }


        public string RoomNumber
        {
            get => _room.RoomNumber;
            set
            {
                if (_room.RoomNumber != value)
                {
                    _room.RoomNumber = value;
                    OnPropertyChanged();
                }
            }
        }
        public string Floor
        {
            get => _room.Floor;
            set
            {
                if (_room.Floor != value)
                {
                    _room.Floor = value;
                    OnPropertyChanged();
                }
            }
        }

        public int RoomIndex
        {
            get => _room.RoomIndex;
            set
            {
                if (_room.RoomIndex != value)
                {
                    _room.RoomIndex = value;
                    OnPropertyChanged();
                }
            }
        }

        public string RoomType
        {
            get => _room.RoomType;
            set
            {
                if (_room.RoomType != value)
                {
                    _room.RoomType = value;
                    OnPropertyChanged();
                }
            }
        }

        public int Beds
        {
            get => _room.Beds;
            set
            {
                if (_room.Beds != value)
                {
                    _room.Beds = value;
                    OnPropertyChanged();
                }
            }
        }

        public string Notes
        {
            get => _room.Notes;
            set
            {
                if (_room.Notes != value)
                {
                    _room.Notes = value;
                    OnPropertyChanged();
                }
            }
        }
    }
}
