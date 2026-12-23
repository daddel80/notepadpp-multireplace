# Samples

Open a text, load the list with the same number (**Load List**, or drag it onto the panel) and click **Replace All**. A list brings its scope and its formula engine along.

| Text | List | Shows |
|---|---|---|
| `01 replace_words.txt` | `01_Replace_Words.mrl` | Normal, whole word, Extended and Regular expression side by side in one list |
| `02 shuffled_product_list.txt` | `02_calc_VAT.mrl` | Lua: a new column, calculated from the net price |
| `03 screen80x25.txt` | `03_Transform_Shapes.mrl` | Lua: a picture, drawn from line and position |
| `04 Country_Info.txt` | `04_Demo_Lookup.mrl` | Lua: a lookup table for each CSV column |
| `05 Replace_CSV.txt` | `05_Replace_CSV.mrl` | Replacing only in some CSV columns |
| `06 Game_of_Life.txt` | `06_Game_of_Life.mrl` | ExprTk: Conway's Game of Life, one generation per click, **Undo** goes back in time |

The lists are in `MultiReplace_Lists`. The tables of list 04 are in `MultiReplace_Lookup_Tables`; it finds them as long as the text stays in this folder.
