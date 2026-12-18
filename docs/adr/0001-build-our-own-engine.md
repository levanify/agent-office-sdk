# Build our own Office engine

We will build the spreadsheet, deck and document engines ourselves, using Univer's architecture as a reference, instead of embedding an existing one. We want control of every layer, and no available engine fits: Univer's paid edition cannot be resold inside an SDK, and BetterOffice blocks row and column inserts while people co-edit. The cost is that matching Microsoft Office becomes our job, and the tracing features arrive after the first engines work.
