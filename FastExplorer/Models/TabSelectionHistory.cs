namespace FastExplorer.Models;

internal sealed class TabSelectionHistory
{
    private const int Capacity = 100;
    private readonly List<string> _entries = [];
    private int _position = -1;
    private bool _currentRemoved;

    internal string? Peek(int direction)
    {
        int index = _position + direction;
        return !_currentRemoved && index >= 0 && index < _entries.Count ? _entries[index] : null;
    }

    internal void Move(int direction) => _position += direction;

    internal bool Record(string id)
    {
        if (_currentRemoved)
        {
            _currentRemoved = false;
            if (_position >= 0 && _entries[_position] == id) return true;
            _position++;
            if (_position == _entries.Count || _entries[_position] != id)
                _entries.Insert(_position, id);
            return true;
        }
        if (_position >= 0 && _entries[_position] == id) return false;
        _entries.RemoveRange(_position + 1, _entries.Count - _position - 1);
        _entries.Add(id);
        if (_entries.Count > Capacity) _entries.RemoveAt(0);
        _position = _entries.Count - 1;
        return true;
    }

    internal void RemoveUnavailable(Predicate<string> unavailable)
    {
        for (int i = _entries.Count - 1; i >= 0; i--)
        {
            if (!unavailable(_entries[i])) continue;
            if (i == _position) _currentRemoved = true;
            RemoveAt(i);
        }
        for (int i = _entries.Count - 1; i > 0; i--)
        {
            if (_entries[i] == _entries[i - 1]) RemoveAt(i);
        }
    }

    internal void Clear()
    {
        _entries.Clear();
        _position = -1;
        _currentRemoved = false;
    }

    private void RemoveAt(int index)
    {
        _entries.RemoveAt(index);
        if (index <= _position) _position--;
    }
}
