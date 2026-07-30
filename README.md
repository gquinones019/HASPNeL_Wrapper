# Excel to Prolog Wrapper

A script that transforms an Excel workbook into a Prolog file. 

#### This app:
- Reads an Excel workbook.
- Extracts all the necessary information from the selected sheet of the corresponding Syntaxtic category.
- Outputs a Prolog file with all the requested information. 

#### To install: 

Install the requirements file: 
```bash
pip install -r requirements.txt
```

#### Input

The script expects an Excel workbook named: ```Lexicon.xlsx```


Along with the name of the sheet you to transform:

Ex. ```Nouns```

#### To run:

Open the terminal and import the script:

```bash
python -i wrapper.py
```
or 

```bash
python3 -i wrapper.py
```

Then run:
``` python 
wrap("Lexicon.xlsx", sheet_name)
```

Sheet name would be replaced by the actual Excel sheet you wish to process, such as:

``` python 
wrapper("Lexicon.xlsx", "Nouns")
```

#### Output

The code will generate Prolog files such as:

```nR.prolog```
```category.prolog```
```class.prolog```
```caseR.prolog```
...

among other files, depending on the worksheet being processed.

The inside of a generated Prolog file would look like this:

```
θR('amoeba').
```
These files can be found in the folder titled _outputs_, and under the corresponding Syntatic Category. 

#### Notes:
- Rows are sorted alphabetically by the ```Lexical Item```
- Missing Values are replaced by underscore: ```_```
- Some Excel data-validation warnings may appear when reading the workbook; these do not affect the generated output.

#### Tools used:
- Python 3.13 (tested)
- pandas
- openpyxl
- re
- Path

