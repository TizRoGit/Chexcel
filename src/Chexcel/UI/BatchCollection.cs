using System;
using System.Collections.ObjectModel;
using System.Collections.Specialized;
using System.ComponentModel;

namespace Chexcel.UI
{
    /// <summary>
    /// An ObservableCollection that can take many changes as one: inside <see cref="Batch"/> no change is reported,
    /// and at the end the list reports a single reset. Inserting hundreds of explorer rows one change at a time made
    /// the list update itself hundreds of times. A reset clears the list's selection, so select again afterwards.
    /// </summary>
    internal sealed class BatchCollection<T> : ObservableCollection<T>
    {
        private int _depth;
        private bool _changed;

        public IDisposable Batch()
        {
            _depth++;
            return new End(this);
        }

        protected override void OnCollectionChanged(NotifyCollectionChangedEventArgs e)
        {
            if (_depth > 0) { _changed = true; return; }
            base.OnCollectionChanged(e);
        }

        protected override void OnPropertyChanged(PropertyChangedEventArgs e)
        {
            if (_depth > 0) return;
            base.OnPropertyChanged(e);
        }

        private void Finish()
        {
            if (--_depth > 0 || !_changed) return;
            _changed = false;
            base.OnPropertyChanged(new PropertyChangedEventArgs(nameof(Count)));
            base.OnPropertyChanged(new PropertyChangedEventArgs("Item[]"));
            base.OnCollectionChanged(new NotifyCollectionChangedEventArgs(NotifyCollectionChangedAction.Reset));
        }

        private sealed class End : IDisposable
        {
            private BatchCollection<T> _owner;
            public End(BatchCollection<T> owner) => _owner = owner;
            public void Dispose()
            {
                _owner?.Finish();
                _owner = null;
            }
        }
    }
}
