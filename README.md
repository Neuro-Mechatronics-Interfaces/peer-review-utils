# Peer-Review Tools #
Python tools for basic peer review formatting/IO. 

## Set Up Environment ##
Make sure `(.venv)` appears to the left of the current line in your Terminal environment: 
```bat
call .venv\Scripts\activate
```
To ensure Python packages are installed in virtual environment, use:
```bat
python -m pip install -r requirements.txt
```

## Extract Comments from .docx ##
To produce detailed csv / columnized rows one per comment (.csv) use:  
```bat
python extract_docx_comments.py "in/manuscript-with-my-comments.docx" --out "out/my-comments-table.csv"
```
Otherwise, to produce a more copy/paste-friendly .txt file, use:
```bat
python extract_docx_comments_wordcom.py "in/manuscript-with-my-comments.docx" --out "out/my-comments-to-paste-in-form.txt"
```

### Tagging Comment Sections ###

The script supports automatic grouping of comments into sections based on an optional tag placed at the very beginning of the comment text. Tags allow you to organize comments into categories such as “Major,” “Methods,” “Syntax,” etc.

#### Tag Format ####

A tag must appear at the very beginning of the comment and follow this format:
```
[!SECTION]
```
- The exclamation mark (!) is required.
- `SECTION` can be any word (case-insensitive).
- The script automatically normalizes it so that only the first letter is capitalized.

#### What the script does with tags ####

1. Strips the tag from the stored comment text.
2. Extracts SECTION and normalizes it → e.g. MAJOR → Major, methods → Methods.
3. Assigns the comment to the corresponding section.

#### Default behavior (no tag) ####
If a comment does not begin with a tag, it is automatically as if you placed the following tag:
```
[!MINOR]
```

#### Output ordering in `.txt` mode ####
When writing .txt output, the script groups comments under section headers:
1. `Major` (always listed first if present)
2. All other sections (alphabetically)
3. `Minor` (if present or if any comment is missing a tag)

