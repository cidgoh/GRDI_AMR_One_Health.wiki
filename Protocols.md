Protocols for updating GRDI-AMR-One-Health specification and repository resources.

## Release Notes
- [ ] When you start making changes to the specification package after a release, open a new [Release Note Tracking](https://github.com/cidgoh/GRDI_AMR_One_Health/issues/new/choose) issue.
- [ ] If you know what your release version will be, update the `#.#.#` accordingly. Otherwise leave it be for now (see "Repository Release" protocol for versioning information).
- [ ] Log all Updated / Template Fixes:
- [ ] Log all Specification / Reference Guide / Protocol Changes
- [ ] Right before release:
  - [ ] Update the issue release note `#.#.#` (see "Repository Release" protocol for versioning information).
  - [ ] Make sure the issue #number is mentioned in the new release notes
- [ ] After release:
  - [ ] Close the release note issue thread. It will remain linked to the release.

## New Fields
- [ ] Add to **"Field Reference Guide"** in the **"GRDI Master Reference Guide"** gSheet.
  - Indicate if release included `label` and `ID` under "Editor Note" column.
  - Flag changes and contact Rhiannon Cameron to update master specification.
- [ ] Add to **Excel "Template"**.
  - [ ] Add to `"Reference Guide"`
  - [ ] Add to appropriate `"group"` tab
  - [ ] Add to `"Merged Sheet"` tab
  - [ ] Add vocabulary (if applicable) using the protocol below
  - [ ] **TEST:** Input valid values for an entire row in the applicable "group" tab and the "strain and isolate information" tab then double check that they appear on the "Merged Sheet" tab.
- [ ] Log changes in the active "release notes" issue.

## New Vocabulary
- [ ] Add to **"Term Reference Guide"** in the **"GRDI Master Reference Guide"** gSheet.
- [ ] Add to **Excel Template**.
  - [ ] Add column for corresponding field under `"Vocabulary"` tab (if not already present)
    - Add missing data status terms (if applicable)
    - Name the range (or expand existing named change if it didn't automatically capture the new term(s)).
  - [ ] Add/Update field picklist in appropriate `"group"` tab.
    - If this field did not already have a picklist (or an invalid data check) add one:
      - `Data` > `Data Validation` > `Error Alert` > `[check] Show error alert after invalid data is entered`
        - `Style:` Warning
        - `Title:` Invalid Data
        - `Error message:` <br> Please use a value from the picklist associated with this field. <br> You can find valid input using the drop-down menu or in <br> the “Vocabulary” tab.
    - Apply this from row `3-1522` (select range before, or apply after by copy/pasting updated cell) in the applicable column.
  - [ ] **TEST:** Input valid values for an entire row in the applicable "group" tab and the "strain and isolate information" tab then double check that they appear on the "Merged Sheet" tab.
- [ ] Log changes in the active "release notes" issue.

## Repository Release
- [ ] Upload updated **"Excel Template"**.
  - Versioning `x.y.z`
- [ ] Upload updated **"[Reference Guides](https://docs.google.com/spreadsheets/d/1crc7yQtd8aj5LJYyeDMrNWqUO-o9ulKRkSqAub-51gg/edit?usp=sharing)"** (TSV & PDF).
  - Make sure "text wrap" is on before export so all contents are legible in the PDF
  - Do not include "Editor Note" column
  - Clean up formatting (if applicable)
  - Versioning `x.y.z` (same as template)
- [ ] Upload updated **"[Metadata Curation SOP](https://docs.google.com/document/d/1AE53-gF2K-6Zd8SimvHrQN-wEXBeNrDqa_fK54-Dpvs/edit?usp=sharing)"** & **"[DataHarmonizer Curation SOP](https://docs.google.com/document/d/1rF73SMpXa9pFRueYI8t-hV6g-0X9e0IWnS_amrcDz3c/edit?usp=sharing)"**.
  - Versioning `x.y` (same as template, minus "z" changes since those don't come up in the protocol")
- [ ] Upload updated **"[New Term Request SOP](https://docs.google.com/document/d/11pQAMk1nMJBuHNEif0d8s64LarfEvqtSBEWG3ZImv84/edit?usp=sharing)"**.
  - Versioning `x.y` (independent versioning since changes to the specification/template doesn't impact this protocol)
- [ ] **Draft a new release** ([Example](https://github.com/cidgoh/GRDI_AMR_One_Health/releases/tag/v7.7.5)):
  - [ ] Release title: `GRDI-AMR specification package #.#.#`
  - [ ] Choose a tag: `v#.#.#` (create a new tag)
  - [ ] Include **"Contents:"** section that lists the files and their individual version information
     > Data Collection Template #.#.# <br>
     > Field and Term Reference Guides #.#.# <br>
     > Curation Standard Operating Procedure (SOP) #.#.# <br>
     > DataHarmonizer Download and Operation Instructions (SOP) #.# <br>
New Term Request Standard Operating Procedure (SOP) #.#
  - [ ] Include **"Updates:"** section with important information like "fixes", new fields, and a table of fields and their associated changes (e.g., picklist updates, ID/label changes, etc.).
  - [ ] Include `Release Notes` - referencing applicable GitHub `#issue` release notes
     > _More details can be found under release notes issue #___ <br>
  - [ ] Set as the latest release
  - [ ] Publish release
  - [ ] Notify curation team on the CIDGOH SLACK #grdi channel

### Versioning
* **x** = changes to fields
* **y** = changes to values/ontology IDs
* **z** = changes definitions/formats/examples

_Incrementing up one point for any number of changes._