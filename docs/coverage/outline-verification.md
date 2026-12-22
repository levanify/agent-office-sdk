# W02 and DO-16 · Duplicate heading navigation

Two editors open the same document containing two Sales sections, each with a Profit heading at level three. Each editor selects a different Profit in Outline. Both selections must stay private and navigation must leave the shared revision unchanged. A remote move of one section must carry its child and preserve both selections by paragraph identity. Show the new position to both editors even when the text is identical.

An agent discovers the outline read, checks the ordered heading IDs and their nearest parents through HTTP and MCP, and reads each duplicate by its stable target. A repeated read on the same revision must agree. A continuation from before the move must fail after it. An unrelated tenant cannot read either target. Reopening the document must recover the new order.

The selected heading, outline order and revisions are observable results. Use independent browser contexts, real shared changes and the saved file. Preserve the separate installed SDK requirement, independent Word save and re-import, raw integration observations and measured scrolling on the agreed machine. A passing navigation case alone cannot qualify the feature.
