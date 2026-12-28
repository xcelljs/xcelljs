---
layout: home
title: xcelljs
titleTemplate: Excel workbooks without breaking them
hero:
  name: xcelljs
  text: Excel workbooks, without breaking them
  tagline: Read, edit, write and stream .xlsx files and CSV in TypeScript. No dependencies.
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
  - title: Keeps what it does not know
    details: Charts, pivot tables, macros and anything else in the file are still there after an edit.
  - title: No repair prompts
    details: An edit that would make Excel repair the file is refused, with an error that names the cause.
  - title: Large files
    details: Write and read a million rows one at a time, with the same cells and styles as in memory.
  - title: Runs anywhere
    details: Node.js, Bun, Deno, browsers and edge runtimes, with no runtime dependencies.
---
