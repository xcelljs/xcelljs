---
layout: home
title: xcelljs
titleTemplate: Edit the cell. Keep the file.
hero:
  name: xcelljs
  text: Edit the cell.<br>Keep the file.
  tagline: Read, edit and write Excel workbooks in TypeScript. Charts and macros stay as they were, and your ExcelJS code moves over.
  image:
    src: /logo.svg
    alt: ''
  actions:
    - theme: brand
      text: Get started
      link: /guide/getting-started
    - theme: alt
      text: Moving from ExcelJS
      link: /migration
    - theme: alt
      text: Try it in the browser
      link: /demo
features:
  - title: Moves from ExcelJS
    details: The compat package has the ExcelJS API. For most code the import is the whole change, and a codemod makes it.
    link: /migration
    linkText: Moving from ExcelJS
  - title: Keeps what it does not know
    details: Charts, pivot tables, macros and anything else in the file are still there after an edit.
  - title: References follow
    details: Insert or delete rows and columns, and the formulas, names, tables and charts on every sheet follow.
  - title: No repair prompts
    details: An edit that would make Excel repair the file is refused, with an error that names the cause.
  - title: Large files
    details: Write and read a million rows one at a time, with the same cells and styles as in memory.
  - title: Runs anywhere
    details: Node.js, Bun, Deno, browsers and edge runtimes, with no runtime dependencies.
---
