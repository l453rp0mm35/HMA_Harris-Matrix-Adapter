HMA - test data (invented, no information about a real excavation)
==================================================================

HMA_TestData_EN.csv contains 74 stratigraphic units with 94 "lies above" relations, 3 contemporary pairs and
3 pairs of identical units. All IDs, names, datings and texts are invented:

  - IDs run from XTESTX_1 to XTESTX_95 (some numbers are unused) and YTESTY_2 to YTESTY_9.
  - 6 periods, 7 objects, 3 areas, 5 cultural periods, 15 categories, 3 C14 dates and 3 coins.
  - A few units deliberately have no period; XTESTX_95 has no relation at all.
  - The file is a text table (CSV) with the delimiter ";" and English column names.

HMA_TestSchema_EN.json is a mapping schema for this table, with colours and box shapes for HMA View.

Quick start: HMA View
---------------------
  1. Start HMA. Choose "File (table / database)" as the source, click "Choose file..." and select
     HMA_TestData_EN.csv.
  2. Next to the mapping schema click "Import..." and select HMA_TestSchema_EN.json.
  3. Open the tab "Preview": it shows the finished matrix. Hover over a line or click a box.
  4. Try "Bands and colours...": the arrows move "Period 1b" above "Period 2", because no relation says which
     of the two is younger. "Shapes..." changes the boxes.
  5. "Save matrix..." writes a PDF, PNG or SVG.

Step by step: HMC or HME
------------------------
  1. Choose HMA_TestData_EN.csv as above. Do not import the schema.
  2. Tab "Columns": click "Detect columns automatically". The columns for HMC and HME are mapped correctly.
  3. Tab "Values": tick "Interface" in the list of category values (these units are interfaces;
     all other categories are deposits).
  4. Choose HMC or HME at the bottom right, look at the tabs "Table" and "Preview", then click "Create matrix".

If you choose HMA View here, the tab "Columns" also shows the fields for its appearance. "Area" and "Cultural period"
are found automatically; choose "C14" for "Footnote black" and "Coin" for "Footnote white".

Optional: add the nodes T and G
-------------------------------
  5. Tab "Values", section "Optional: insert T, G and U":
       - tick "Insert Top surface (T)" and select XTESTX_94 in the list below it;
       - tick "Insert Interface to Geology (G)" and select XTESTX_61 and XTESTX_62 in the list below it.
     T now sits above XTESTX_94 and G below XTESTX_61 and XTESTX_62.
     T and G exist only for HMC and HMA View; HME has no such nodes, so HMA leaves them out there.

Expected result
---------------
  HMC:  71 nodes (three identical pairs are merged), 6 parent groups, 7 sub-groups, 97 edges
        (with T and G: 73 nodes, 100 edges)
  HME:  71 nodes, 94 edges (HME has no "contemporary" relations)
The log reports no errors.
