using System;
using System.Collections.Generic;
using System.Linq;
using OutlookPst.Foundation;

namespace OutlookPst.Messaging;

/// <summary>
/// The folders of the store being written: found by their paths and their roles, and made where a path leads to none.
/// </summary>
internal sealed class FolderTree
{
    private const uint FirstIndex = 0x401;

    private readonly List<FolderState> _all = [];
    private readonly Dictionary<string, FolderState> _byPath = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<SpecialFolder, FolderState> _byRole = [];
    // The folders of the file copied or changed that items can go to, by their node IDs: the top of the folders and
    // those below it, search folders left out.
    private readonly Dictionary<uint, FolderState> _ofSource = [];
    // The deleted items folder a new store has from the start; a file copied or changed names its own, if it has one.
    private FolderState? _deletedItems;
    private uint _nextIndex;

    /// <summary>The folders of a new store: the root and the top of the folders.</summary>
    public FolderTree()
    {
        _nextIndex = FirstIndex;
        Root = Remember(new FolderState { Nid = Nid.RootFolder, ParentNid = Nid.RootFolder, Name = "Root" });
        Top = Add(Root, StoreWriter.TopName);
        Top.Key = string.Empty;
    }

    /// <summary>The folders of a file that is copied or changed, as <paramref name="plan"/> leaves them.</summary>
    public FolderTree(ChangePlan plan)
    {
        _nextIndex = Math.Max(FirstIndex, plan.NextFolderIndex);
        Root = plan.Root;
        Top = plan.Top;
        _all.AddRange(plan.RemainingFolders);
        foreach (var (kind, folder) in plan.Roles) _byRole[kind] = folder;
        MapPaths();
    }

    public FolderState Root { get; }

    /// <summary>The folder paths start at, whose folders Outlook shows.</summary>
    public FolderState Top { get; }

    /// <summary>Every folder, but the search root of a new store, which has no tables like the others.</summary>
    public IReadOnlyList<FolderState> All => _all;

    /// <summary>What writing the folders made here takes at most, without the rows of their contents tables.</summary>
    public long BytesToWrite { get; private set; }

    /// <summary>
    /// The folder at a '/'- or '\'-separated path below <see cref="Top"/>, or at a path <see cref="FolderPath"/> built;
    /// it is made if need be. <paramref name="containerClass"/> is given only to a folder made in this
    /// change that is still empty and has neither a class nor a role: never to a folder of the file copied or
    /// changed, nor to Deleted Items.
    /// </summary>
    /// <exception cref="ArgumentException">
    /// The path starts at a folder by its node ID (<see cref="FolderPath.FromNid"/>) that is not one of the folders
    /// of the file copied or changed below the top of its folders.
    /// </exception>
    public FolderState GetOrCreate(string path, string? containerClass = null) => Get(path, containerClass, create: true)!;

    /// <summary>
    /// The folder at <paramref name="path"/>, as <see cref="GetOrCreate"/> finds it; null where it would have to be
    /// made, and <paramref name="create"/> is false.
    /// </summary>
    public FolderState? Get(string path, string? containerClass, bool create)
    {
        var names = FolderPath.Parse(path, out var start);
        var current = start.Kind switch
        {
            FolderPath.StartKind.Role => WithRole(start.Role, create),
            FolderPath.StartKind.Nid => _ofSource.TryGetValue(start.Nid.Value, out var folder) ? folder : throw new ArgumentException(
                $"The file has no folder 0x{start.Nid.Value:X} at or below the top of its folders that can take items.", nameof(path)),
            _ => Top,
        };
        if (current == null) return null;

        string? key = current.Key;
        foreach (var name in names)
        {
            if (key != null) key = FolderPath.Key(key, name);
            var next = ChildOf(current, key, name, create);
            if (next == null) return null;
            current = next;
        }
        GiveContainerClass(current, containerClass);
        return current;
    }

    /// <summary>
    /// The folder <paramref name="name"/> in a folder a path leads to; it is made if need be. As with
    /// <see cref="GetOrCreate"/>, two folders of the same name side by side are one, as Outlook keeps them.
    /// </summary>
    public FolderState GetOrCreateChild(FolderState parent, string name, string? containerClass)
    {
        string key = FolderPath.Key(parent.Key ?? throw new ArgumentException("No path leads to the folder.", nameof(parent)), name);
        var child = ChildOf(parent, key, name, create: true)!;
        GiveContainerClass(child, containerClass);
        return child;
    }

    // The folder at a path; or, below a folder no path leads to (key is null), such as the second of two of the same
    // name, the folder of that name among its own.
    private FolderState? ChildOf(FolderState parent, string? key, string name, bool create)
    {
        FolderState? child;
        if (key != null) _byPath.TryGetValue(key, out child);
        else child = parent.Children.Find(c => c.Source?.IsSearchFolder != true && string.Equals(c.Name, name, StringComparison.OrdinalIgnoreCase));
        if (child != null || !create) return child;

        child = Add(parent, name);
        if (key != null)
        {
            child.Key = key;
            _byPath[key] = child;
        }
        return child;
    }

    /// <summary>The folder with a role; null when no folder has it.</summary>
    public FolderState? WithRole(SpecialFolder kind) => _byRole.TryGetValue(kind, out var folder) ? folder : null;

    // A store always has its deleted items folder; the folder of another role is, if no folder has the role, the one
    // of its English name at the top, which is made if need be and given the role.
    private FolderState? WithRole(SpecialFolder kind, bool create)
    {
        if (WithRole(kind) is { } folder) return folder;
        if (kind == SpecialFolder.DeletedItems && _deletedItems != null) return _deletedItems;
        if (!create) return null;
        folder = GetOrCreate(FolderPath.FromNames(FolderRoles.EnglishName(kind)));
        SetRole(folder, kind);
        return folder;
    }

    /// <summary>
    /// Gives <paramref name="folder"/> the role of one of Outlook's standard folders, so Outlook shows
    /// and uses it as such (the Inbox, Sent Items, the default calendar and so on). A role has one
    /// folder: naming another replaces the earlier one. A folder without a container class gets the
    /// one that goes with the role.
    /// </summary>
    public void SetRole(FolderState folder, SpecialFolder kind)
    {
        ArgumentNullException.ThrowIfNull(folder);
        _byRole[kind] = folder;
        if (string.IsNullOrEmpty(folder.ContainerClass))
            folder.ContainerClass = FolderRoles.ContainerClassOf(kind);
    }

    /// <summary>
    /// The path <see cref="FolderPath.FromNames"/> gives for <paramref name="folder"/>, from the top of the folders;
    /// null for a folder that is not below the top, or one with a name on the way that such a path cannot give.
    /// </summary>
    public string? PathOf(FolderState folder)
    {
        if (folder.Key != null) return FolderPath.FromKey(folder.Key);
        var byNid = new Dictionary<uint, FolderState>();
        foreach (var f in _all) byNid.TryAdd(f.Nid.Value, f);
        var names = new List<string>();
        var seen = new HashSet<uint>();
        FolderState? current = folder;
        while (current != null && current != Top && seen.Add(current.Nid.Value))
        {
            names.Add(current.Name);
            current = byNid.TryGetValue(current.ParentNid.Value, out var parent) ? parent : null;
        }
        // A folder whose name a path cannot give, empty or with the separator of paths in it, has no path.
        if (current != Top || !names.TrueForAll(FolderPath.CanName)) return null;
        names.Reverse();
        return FolderPath.FromNames([.. names]);
    }

    /// <summary>The paths of the folders of the file copied or changed (see <see cref="PathOf"/>), by node ID.</summary>
    public Dictionary<uint, string> PathsOfSource()
    {
        var paths = new Dictionary<uint, string>();
        foreach (var (nid, folder) in _ofSource)
            if (PathOf(folder) is { } path) paths[nid] = path;
        return paths;
    }

    // The class the items of a folder ask for (IPF.Contact for a contact) goes only to a folder that does not say
    // yet what it holds: one made in this change, still empty, without a class and without a role. A folder of the
    // file copied or changed, the built-in Deleted Items, or a folder that holds other items keeps what it is.
    private void GiveContainerClass(FolderState folder, string? containerClass)
    {
        if (!string.IsNullOrEmpty(containerClass)
            && string.IsNullOrEmpty(folder.ContainerClass)
            && folder.Source == null
            && folder != _deletedItems
            && folder.MessageCount == 0
            && !_byRole.ContainsValue(folder))
            folder.ContainerClass = containerClass;
    }

    /// <summary>
    /// Makes the deleted items folder a new store has from the start. A mailbox's own "Deleted Items" lands in it
    /// instead of next to it.
    /// </summary>
    public void AddDeletedItems() => _deletedItems = GetOrCreateChild(Top, FolderRoles.DeletedItemsName, null);

    /// <summary>
    /// The deleted items folder a new store ends up with. A folder named as such takes the place of the built-in one,
    /// which is dropped unless something was put in it.
    /// </summary>
    public FolderState ResolveDeletedItems()
    {
        if (_deletedItems == null) throw new InvalidOperationException("Only a new store has a deleted items folder of its own.");
        var named = WithRole(SpecialFolder.DeletedItems);
        if (named == null || named == _deletedItems) return _deletedItems;
        if (_deletedItems.MessageCount == 0 && _deletedItems.Children.Count == 0)
        {
            _all.Remove(_deletedItems);
            Top.Children.Remove(_deletedItems);
            _byPath.Remove(_deletedItems.Key!);
        }
        return _deletedItems = named;
    }

    /// <summary>Makes a folder in another, whether or not that has one of the name.</summary>
    public FolderState Add(FolderState parent, string name)
    {
        var folder = Remember(new FolderState { Nid = new Nid(NidType.NormalFolder, _nextIndex++), ParentNid = parent.Nid, Name = name });
        parent.Children.Add(folder);
        return folder;
    }

    private FolderState Remember(FolderState folder)
    {
        _all.Add(folder);
        BytesToWrite += StoreSize.OfFolder(folder.Name);
        return folder;
    }

    // Remembers the folders of the source under the top of the folders by their paths. Search folders take no messages.
    private void MapPaths()
    {
        Top.Key = string.Empty;
        _ofSource[Top.Nid.Value] = Top;
        var pending = new Stack<(FolderState Folder, string Key)>();
        var seen = new HashSet<uint> { Top.Nid.Value };
        pending.Push((Top, string.Empty));
        while (pending.Count > 0)
        {
            var (folder, key) = pending.Pop();
            foreach (var child in folder.Children)
            {
                if (child.Source?.IsSearchFolder == true || !seen.Add(child.Nid.Value)) continue;
                _ofSource[child.Nid.Value] = child;
                // The second of two folders of the same name has no path of its own and is found by its node ID; the
                // folders in it are found by the path, where the first has none of their name.
                string childKey = FolderPath.Key(key, child.Name);
                if (_byPath.TryAdd(childKey, child)) child.Key = childKey;
                pending.Push((child, childKey));
            }
        }
    }
}
