# SiteWorks

*Recovered by Copilot, software detective, from a mysterious 3.5" diskette marked only: "SiteWorks".*

What I appear to have found is a preserved **Visual Basic 4.00/16-bit** Windows application from **1996**, written by **David Eriksson** during a summer job for **Norrköping Energi AB**. The evidence suggests this was an in-house web publishing tool from the early days of corporate websites: part site builder, part template engine, part document converter.

In other words: a small but wonderfully specific artifact from the era when "publishing to the web" still felt like a special operation.

## Case summary

SiteWorks manages a website as a tree of pages:

- a **front page**
- **menu pages** with subpages
- **text pages**
- **separate converted documents**

Each page is tied to a template and a set of fields. During export, the program reads template HTML and replaces markers such as:

```html
<!-- SITEWORKS:TITLE -->
<!-- SITEWORKS:USER -->
<!-- SITEWORKS:DATE -->
<!-- SITEWORKS:info=text -->
<!-- SITEWORKS:undersidor=menu -->
```

with generated content.

The strongest clues point to a workflow where a user maintained a structured project, chose templates, filled in page fields, and generated HTML for publication into a designated `WWWKatalog`.

## Reconstructed capabilities

The source indicates that SiteWorks could:

- create and edit a hierarchical website
- manage page metadata such as title, filename, template, and parent page
- generate HTML pages from reusable templates
- build menu structures for subpages
- convert standalone **Word**, **RTF**, and **Excel** files into HTML
- copy template-associated assets, such as images, into the output directory
- optionally protect project files with a period-style password check

This was not a CMS in the modern sense. It was something much more 1996: a desktop tool for assembling and exporting a website with a controlled structure.

## Evidence collected

The repository contains several especially telling artifacts:

| Path | What it appears to be |
| --- | --- |
| `SW.VBP` | The Visual Basic 4 project file |
| `SW.FRM` | Main MDI application window |
| `PROJ.FRM` | Project and page tree window |
| `SIDGUIDE.FRM` | Multi-step page wizard |
| `INSTALLN.FRM` | Settings dialog |
| `KONVSEP.FRM` | Standalone document conversion dialog |
| `SIDOR.BAS` | HTML generation and template expansion |
| `RTF.BAS` | RTF/Word/Excel-to-HTML conversion logic |
| `WEBPAGE.CLS`, `WPFIELD.CLS` | Core page and field model |
| `MALLAR/` | Templates and related assets |
| `MANUAL/MANUAL.DOC` | Original Word 6 manual |
| `SW.EXE` | Compiled executable preserved with the source |

## The project format

SiteWorks project files use the extension **`.sw`**. They are plain **INI-style** text files with sections such as:

- `[SiteWorks]`
- `[Sida0]`, `[Sida1]`, ...

From the code, these files store:

- project title
- user name
- output WWW directory
- page count
- each page's title, filename, template, parent page, and field values

There is also support for password protection via a custom verification code stored in the project file. As any responsible detective must note: this is historically interesting, but **not modern security**.

## The template cache

The `MALLAR/` directory contains the original template system:

- `FRAMSIDA.*` - front page
- `MENYSIDA.*` - section/menu page
- `TEXTSIDA.*` - content page
- `SEPARAT.*` - standalone converted document
- `MALLAR/MENY/*.MAL` - menu renderers for subpage navigation

The bundled templates are branded for **Norrköping Energi AB** and include assets such as `LOGO192.GIF` and `LOGO320.GIF`, which helps date both the purpose and the intended audience of the software.

## Period dependencies

The VB project references these classic 16-bit controls:

- `COMDLG16.OCX`
- `MSOUTL16.OCX`
- `TABCTL16.OCX`
- `THREED16.OCX`

This places SiteWorks firmly in the **Windows 3.x / Windows 95** era. Anyone attempting to build or run it today will likely need a suitably vintage environment, emulator, or virtual machine.

## Notes from the scene

- `SW.VBP` identifies the product as **SiteWorks**.
- The version comments date the main implementation to **1996-06-10 through 1996-07-05**.
- Comments in `DEKL.BAS` show late beta fixes around document conversion, password protection, and template file copying.
- The About box text reads, in effect: *"SiteWorks version \<version\> för Norrköping Energi. Programmering gjord av David Eriksson 1996."*

## Closing statement

This repository is best understood as a **historical software artifact**: a compact snapshot of mid-1990s in-house web publishing, preserved with source, binary, templates, and manual intact.

Case closed, diskette catalogued.
