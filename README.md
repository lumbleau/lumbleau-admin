# Lumbleau Online – Admin pages

Version history for the classic ASP pages on the Lumbleau Online web server.
The web server is still where the live pages run. This repository is the
record of **what changed, when, and why**.

## Layout

The folders mirror the web server, so a file's path here matches its path there:

```
Admin/
  ExamPassing.asp
  CourseQuestion.asp
  CourseQuestionAdd.asp
  CourseQuestionEdit.asp
```

Add other pages under the same folder they live in on the server
(e.g. `Admin/Includes/ExamPassing.asp`, `VNLibs/recordview.asp`).

## Recording an edit (no tools needed)

Each time you upload a changed page to the web server:

1. Open this repository on github.com and go to the page's folder (e.g. `Admin`).
2. Click **Add file → Upload files** and drag in the same file(s) you just uploaded to the server.
   A file with the same name replaces the old version. The old one stays in history.
3. In **Commit changes**, write a one-line note on what changed and why
   (e.g. "CourseQuestionEdit: fix typo 'tru' -> 'true' on LicenseState").
4. Click **Commit changes**.

## Seeing what changed

- **One page's history:** open the file, then click **History**.
- **Exact lines changed:** click any entry in History. Removed lines show in red, added lines in green.
- **Get an old version back:** open the file in that old commit, click **Raw**, and save it.
  Upload that copy to the server, then record it here as a new edit.

## Notes

- `.gitattributes` keeps files byte-for-byte (Windows line endings and
  encoding are left untouched), so what you download is exactly what you uploaded.
- Don't commit passwords or connection strings (e.g. a `global.asa` or include
  file with database credentials). If a page contains them, leave it out or
  blank them first. The repo should be **private** regardless.
- The first version of these 4 pages was copied from text, so the "«" in
  "« Back" menu links shows as "�". Replace them with the real files from
  the server on your first upload and the history will be exact from then on.
