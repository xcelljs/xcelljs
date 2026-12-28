# Coding agents

[`llms.txt`](/llms.txt) tells a coding agent what the types alone do not: how values
are read, that formulas are not calculated, that streams must be read while they are
written, and what xcelljs does not do. Its examples are run by our tests.

It is also in the package, at `node_modules/@xcelljs/core/llms.txt`, so an agent can read the
one for the version you have installed without a network. To point your agent at it, add
a line to its instructions file:

```md
Before using xcelljs, read node_modules/@xcelljs/core/llms.txt.
```
