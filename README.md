# QBSQL

A small database manager for [QB64](https://qb64.com), loosely modelled on SQL and built on top of the
[INI-Manager](https://github.com/FellippeHeitor/INI-Manager) library. Each database is a single `.ini` file you can read and edit by hand.

> **Status: unfinished prototype (2019).** The storage engine supports creating, inserting, updating,
> deleting and purging data. There is no `SELECT` yet. The interactive command prompt only
> understands `LOAD` and `EXIT`. Everything else is called from QB64 code. See [Known issues](#known-issues).

## Requirements

- QB64
- INI-Manager checked out **next to** this repository. `QBSQL.bas` includes it with a relative path:

  ```
  parent/
  ├── INI-Manager/
  │   └── ini.bm
  └── QBSQL/
      └── QBSQL.bas
  ```

## Quick example

```basic
result = createDatabase("shop", "")
result = createTable("Customers", "id primary:autoincrement:int,name text(30),city text,credit float")

result = insertInto("Customers", "name,city", "'Ann','Berlin';'Bob','Paris'")
result = insertInto("Customers", "", "'Cid','Rome',10.5")          ' all non-autoincrement columns, in order

result = update("Customers", "city='Frankfurt'", "name='Ann'")
result = deleteFrom("Customers", "credit<5,city<>'Rome'")         ' comma = AND

result = pack                                                       ' purge deleted rows
result = commit
```

Every function returns `-1` on success and `0` on failure. When `QBSQL_verbose` is set, it also prints a status message.

## API

### Database

| Function | Description |
|---|---|
| `createDatabase(name$, option$)` | Creates `name.ini`. An existing file is overwritten unless `option$ = "IF NOT EXISTS"`. |
| `loadDatabase(name$, tableCount$)` | Opens an existing database and returns its table count in `tableCount$`. |
| `dropDatabase(name$, option$)` | Deletes the database file. |
| `backupDatabase(name$, destination$)` | Copies the database file byte for byte to `destination$`. |
| `commit` | Writes pending changes to disk. |
| `QBSQL_Initialize` | Turns off INI-Manager's autocommit so changes stay in memory until `commit`. |
| `pack` | Permanently removes rows and tables marked as deleted. |

`.ini` is added to database names automatically.

### Tables

| Function | Description |
|---|---|
| `createTable(table$, definition$)` | Defines columns as `name type`, separated by commas with no spaces. |
| `dropTable(table$)` | Marks the table and all its rows as deleted. |
| `truncateTable(table$)` | Marks all rows as deleted and resets autoincrement counters. |
| `tableExists(table$, index$)` | Returns whether an active table exists, and its internal ID in `index$`. |
| `recordCount&(table$)` | Number of live rows. |
| `recordMax&(table$)` | Highest row ID ever assigned. |

**Column types**

| Type | Stored as |
|---|---|
| `int` | `INT(VAL(value))` |
| `float` | `VAL(value)` |
| `text(n)` | Cut to *n* characters |
| `text` or anything else | Unchanged |

**Constraints** are prefixes on the type and can be combined in any order:

- `primary:`: marks the primary key. It is recorded but not yet enforced.
- `autoincrement:`: the column is filled in automatically and can't be set by hand. It must be `int`.

### Rows

| Function | Example |
|---|---|
| `insertInto(table$, columns$, values$)` | `insertInto("T", "a,b", "'x','y';'z','w'")` |
| `update(table$, set$, where$)` | `update("T", "a='new',b=2", "id=1")` |
| `deleteFrom(table$, where$)` | `deleteFrom("T", "a='x'")` |

Value syntax:

- Items are separated by `,` with **no space after the comma**. The parser doesn't trim, so `a, b` looks for a column named ` b`.
- Values are separated by `,`. In `insertInto`, records are separated by `;`.
- Single quotes around a value are optional and are removed.
- Write a comma inside a value as `\,`.
- An empty `columns$` means "every non-autoincrement column, in schema order".

`WHERE` syntax:

- Conditions are `column<op>value`, separated by commas. All conditions must be true (AND).
- Operators are `=`, `<>`, `<` and `>`.
- `=` and `<>` compare text. `<` and `>` compare numbers.
- An empty `where$` matches every row.

## File format

```ini
[database]
name=shop
tablecount=1          ; live tables
tableindex=1          ; highest table ID ever used

[tables]
1=Customers           ; table ID -> name

[table-1]             ; schema and counters
state=active
columns=3
columnsummary=/id/name/city/
recordcount=2         ; live rows
recordindex=2         ; highest row ID ever used
primarykey=1
column-1-name=id
column-1-type=int
column-1-autoincrement=2    ; last value used
column-2-name=name
column-2-type=text(30)
...

[table-1-1]           ; one section per row: table-<tableID>-<rowID>
state=active
id=1
name=Ann
city=Frankfurt
```

Table and row IDs are never reused. Deletes only set `state=deleted`. `pack` removes those sections later, much like dBase's `DELETE`/`PACK`.

## Known issues

- **No `SELECT`.** Data can be written but not queried.
- **The command prompt is incomplete.** It handles `LOAD` and `EXIT` only. It uses `INPUT`, which splits lines on commas, so it should use `LINE INPUT`.
- **`Replace$` won't compile.** It contains `EXIT SUB` instead of `EXIT FUNCTION`.
- **`WHERE` is limited.** No `OR`, parentheses, `>=`, `<=` or `LIKE`. Too many conditions can exceed the array size, which is set to the column count.
- **Ghost rows after `pack`.** Later `UPDATE` or `DELETE` commands can match purged row IDs and write those sections back.
- **Reserved column name.** A column called `state` clashes with the row's deleted flag.
- **Spaces after commas break parsing** in column lists, `SET`, `WHERE` and `createTable`.
- **`deleteFrom` doesn't decrease `recordcount`.**
- **`update` skips type conversion.**
- **Failed commands leave partial changes.** A failed `createTable` or `insertInto` doesn't undo what it already wrote.
- **No rollback, locking or crash safety.** Each save rewrites the whole file.
- **Performance.** Every read and write searches the whole INI text, so speed drops quickly past a few thousand rows.

## License and author

Fellippe Heitor, 2019.
