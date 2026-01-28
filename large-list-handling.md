# Large List Handling Patterns

Patterns for working with SharePoint lists that exceed the 5,000 item threshold.

## Pattern 1: Async Search Lookup

Replace standard lookup columns with a search-as-you-type component.

### The Problem

```typescript
// This breaks on large lists
const items = await sp.web.lists
  .getByTitle("Ships")
  .items
  .getAll(); // ❌ Tries to load 90,000 items
```

### The Solution

```typescript
// Only fetch matching items
const searchShips = async (searchTerm: string): Promise<IShip[]> => {
  if (searchTerm.length < 3) return []; // Require minimum input
  
  const items = await sp.web.lists
    .getByTitle("Ships")
    .items
    .filter(`substringof('${searchTerm}', Title)`)
    .select("Id", "Title", "IMONumber")
    .top(50) // Limit results
    .orderBy("Title")();
    
  return items;
};
```

### React Component Pattern

```tsx
const AsyncLookup: React.FC<IAsyncLookupProps> = ({ onSelect }) => {
  const [searchTerm, setSearchTerm] = useState("");
  const [results, setResults] = useState<IShip[]>([]);
  const [loading, setLoading] = useState(false);

  useEffect(() => {
    const search = async () => {
      if (searchTerm.length < 3) {
        setResults([]);
        return;
      }
      
      setLoading(true);
      const items = await searchShips(searchTerm);
      setResults(items);
      setLoading(false);
    };

    // Debounce to avoid hammering the API
    const timeout = setTimeout(search, 300);
    return () => clearTimeout(timeout);
  }, [searchTerm]);

  return (
    <div className="async-lookup">
      <input
        type="text"
        value={searchTerm}
        onChange={(e) => setSearchTerm(e.target.value)}
        placeholder="Type at least 3 characters..."
      />
      
      {loading && <span>Searching...</span>}
      
      {results.length > 0 && (
        <ul className="results">
          {results.map((ship) => (
            <li key={ship.Id} onClick={() => onSelect(ship)}>
              {ship.Title} ({ship.IMONumber})
            </li>
          ))}
        </ul>
      )}
    </div>
  );
};
```

---

## Pattern 2: Indexed Column Queries

Always filter on indexed columns when querying large lists.

### Setup (PowerShell)

```powershell
# Index columns BEFORE the list exceeds 5,000 items
Connect-PnPOnline -Url "https://tenant.sharepoint.com/sites/site" -Interactive

# Add indexes
Add-PnPFieldIndex -List "Ships" -Field "Title"
Add-PnPFieldIndex -List "Ships" -Field "IMONumber"
Add-PnPFieldIndex -List "Ships" -Field "ShipType"
Add-PnPFieldIndex -List "Ships" -Field "Modified"
```

### Query Pattern

```typescript
// ✅ Good - filters on indexed column first
const recentShips = await sp.web.lists
  .getByTitle("Ships")
  .items
  .filter("Modified ge datetime'2024-01-01T00:00:00Z'")
  .top(100)();

// ❌ Bad - filters on non-indexed column
const tankers = await sp.web.lists
  .getByTitle("Ships")
  .items
  .filter("Category eq 'Tanker'") // Will fail if Category not indexed
  .top(100)();
```

---

## Pattern 3: Paginated Data Loading

When you need to display large datasets, load in chunks.

```typescript
const loadAllItems = async (): Promise<IItem[]> => {
  const allItems: IItem[] = [];
  let items = await sp.web.lists
    .getByTitle("LargeList")
    .items
    .filter("Status eq 'Active'") // Must filter on indexed column
    .top(500)
    .getPaged();

  allItems.push(...items.results);

  while (items.hasNext) {
    items = await items.getNext();
    allItems.push(...items.results);
  }

  return allItems;
};
```

### With Progress Callback

```typescript
const loadWithProgress = async (
  onProgress: (loaded: number) => void
): Promise<IItem[]> => {
  const allItems: IItem[] = [];
  let items = await sp.web.lists
    .getByTitle("LargeList")
    .items
    .filter("Status eq 'Active'")
    .top(500)
    .getPaged();

  allItems.push(...items.results);
  onProgress(allItems.length);

  while (items.hasNext) {
    items = await items.getNext();
    allItems.push(...items.results);
    onProgress(allItems.length);
  }

  return allItems;
};

// Usage
await loadWithProgress((count) => {
  console.log(`Loaded ${count} items...`);
});
```

---

## Pattern 4: Cached Reference Data

For lookup lists that don't change often, cache locally.

```typescript
class ReferenceDataService {
  private static shipTypesCache: IShipType[] | null = null;
  private static cacheExpiry: Date | null = null;

  static async getShipTypes(): Promise<IShipType[]> {
    // Return cache if valid
    if (this.shipTypesCache && this.cacheExpiry && new Date() < this.cacheExpiry) {
      return this.shipTypesCache;
    }

    // Fetch fresh data
    const items = await sp.web.lists
      .getByTitle("ShipTypes")
      .items
      .select("Id", "Title")
      .orderBy("Title")();

    // Cache for 1 hour
    this.shipTypesCache = items;
    this.cacheExpiry = new Date(Date.now() + 60 * 60 * 1000);

    return items;
  }

  static clearCache(): void {
    this.shipTypesCache = null;
    this.cacheExpiry = null;
  }
}
```

---

## Anti-Patterns to Avoid

### ❌ Loading All Items on Form Load

```typescript
// This will break or be extremely slow
useEffect(() => {
  const loadData = async () => {
    const allShips = await sp.web.lists.getByTitle("Ships").items.getAll();
    setShips(allShips); // 90,000 items in state = crashed browser
  };
  loadData();
}, []);
```

### ❌ Unindexed Filters

```typescript
// Will fail on large lists
const items = await sp.web.lists
  .getByTitle("Ships")
  .items
  .filter("CustomField eq 'Value'") // CustomField not indexed
  .top(10)(); // Even with top(), the filter fails first
```

### ❌ Sorting Without Index

```typescript
// Will fail on large lists
const items = await sp.web.lists
  .getByTitle("Ships")
  .items
  .orderBy("CustomField") // Must be indexed
  .top(100)();
```

---

## Quick Reference

| Scenario | Solution |
|----------|----------|
| Lookup field on large list | Async search component |
| Display large dataset | Pagination with indexed filter |
| Filter large list | Index the column first |
| Sort large list | Index the column first |
| Reference data (small list) | Cache in memory |
| Count items in large list | Use RenderListDataAsStream |
