# Search, permissions and links

Checked 18 December 2026. "Unverified" marks anything I could not confirm from a primary source. "Inference" marks my reasoning. 

## Recommendation

Use one Postgres database for artifacts, grants, search entries and links. Run keyword and vector search inside it, filter by permission in the same SQL query, and rerank the top results. Search finds the artifact; a range read or SQL query gets the number. Do not add a permissions service, a separate search engine or a graph database in version 1.

## 1. One index, four artifact types

Store one kind of row, a **search entry**:

`tenant_id, artifact_id, kind, locator, version, title_path, text, keyword_vector, embedding, content_hash`

`locator` is a stable address that the agent can open: a block ID, `Sheet!A1:F40`, a slide ID, or a site table name. Every type produces entries through one function, `toSearchEntries(artifact)`.

| Type | Index as entries | Read directly instead |
|---|---|---|
| Document | One per section or group of blocks, prefixed with title and heading path | Full section |
| Spreadsheet | One card per sheet and per detected table: name, range, headers, units, a few sample rows, short summary. Add named ranges and labelled outputs, with the formula as text | Cell values, totals, filters, formula tracing |
| Slide | One per slide: title, text, notes, chart titles and series names, plus a generated description of the visuals | Chart data, through its link to the source range |
| Site | Purpose, page text, and one card per table (columns, meaning). Rows only for text tables the developer opts in | Rows, through SQL |

Do not index every cell, and do not index site code for end-user questions (inference).

**Evidence**

- *Find, then compute.* FiCo retrieves workbook summaries, then runs SQL on the full table. It scored 76.2% on DataBench, against 66.3% for a TableRAG-style baseline and 12.8% for RAG over table prefixes. Picking the wrong workbook still cost the baseline 10 points. https://neurips.cc/virtual/2026/160086
- *Sheet-level cards.* Encoding sheet name, shape and headers as one unit improved NDCG@5 by about 45% over zero-shot embeddings, though with a trained model. https://arxiv.org/abs/2605.05811
- *Counter-evidence.* FRTR indexes rows, columns and blocks and reached 74% on 30 enterprise workbooks, against 24% for earlier methods. Messy sheets may need finer entries. https://arxiv.org/html/2601.08741
- *Hybrid search.* On 23,088 financial questions over text and tables, hybrid search plus reranking reached Recall@5 of 0.816 and beat every single-stage method. BM25 beat dense retrieval. https://arxiv.org/abs/2604.01733
- *The opposite result for tables.* TARGET found dense retrieval far ahead of BM25 for finding tables. This is why we need both. https://arxiv.org/abs/2505.11545
- *Reranking can hurt.* The first T²-RAGBench paper found its reranker did worse than plain hybrid search. https://arxiv.org/html/2506.12071v1
- *Context prefixes.* Anthropic reports 49% fewer failed retrievals, or 67% with reranking (vendor result). https://www.anthropic.com/engineering/contextual-retrieval
- *Slides.* On SlideVQA, BM25 over OCR text scored 54.3 NDCG@10. Generated captions with hybrid search and a reranker scored 83.9, slightly above the image model ColPali (82.7) with about a third of the storage. That reranker took over 7 seconds, so a faster one is needed. https://arxiv.org/html/2509.15211v1
- *Formulas versus values.* I found no benchmark comparing them. The split above is a hypothesis.

**Search or direct query?** Use search when the agent does not know where the answer lives, or the question is about meaning. Use a range read or SQL for any number, total, comparison, filter or "all rows where". An answer must cite the range or query it read, not the search snippet, because the snippet may be out of date.

Neither is enough alone: on TAG-Bench, standard text-to-SQL and RAG baselines got at most 20% exact match. https://arxiv.org/abs/2408.14717

## 2. Permission-aware retrieval

**Filter inside the search, then check again before returning text.** Filtering afterwards loses results. With pgvector's default settings, a filter that matches 10% of rows leaves about four results on average; its iterative scans reduce this but are off by default. https://docs.pgedge.com/pgvector/v0-8-5/iterative-index-scans/

**What others say publicly**

- **Notion** stores permissions as metadata on every text span. A permission change patches the metadata and skips re-embedding. https://www.notion.com/blog/two-years-of-vector-search-at-notion. Search results also quoted a help page saying that permissions are checked at query time and connected-source changes appear within about an hour; I could not open that text (unverified).
- **Glean** copies source permissions and group memberships, then evaluates them at query time. It warns against flattening groups into user lists, because those lists go stale. https://developers.glean.com/libraries/indexing-sdk/permissions
- **Microsoft** attaches an access list to each connected item. Connector permission changes used to wait for a daily full crawl by default; they now take roughly 2 to 3 hours. https://learn.microsoft.com/copilot/improve/release-notes. A user in more than 2,049 external groups gets unpredictable results, and above 10,000 queries fail. https://learn.microsoft.com/graph/connecting-external-content-external-groups

These delays come from copying permissions between systems. With grants and entries in one database, a revocation applies to the next query (inference).

**Model.** Grant roles to a user or group on a workspace or an artifact. Artifacts inherit from the workspace unless marked restricted. At request time, expand the user into a list of principals (self, groups, parent groups, everyone-in-tenant). Entries join to grants through `artifact_id`, so a sharing change never touches the index.

**Failure modes to design for**

1. **Copied content.** A slide showing a number from a restricted workbook exposes that number to everyone who can read the slide. Warn at link time, and recheck access on every hop of a source trace (inference).
2. **Site rows.** If a site hides rows from some viewers, indexed rows bypass that rule. Hence opt-in, with row queries running as the asking user (inference).
3. **Shared chats.** In Glean, the response text in a shared conversation is visible to every recipient, even when the sources are not.  https://docs.glean.com/security/security-principles
4. **Ranking leaks.** In Azure AI Search, BM25 statistics include documents the caller cannot see. https://learn.microsoft.com/en-us/azure/search/index-similarity-and-scoring. Elastic warns that restricted users can learn terms and counts from hidden documents. https://www.elastic.co/docs/deploy-manage/users-roles/cluster-or-deployment-auth/controlling-access-at-document-field-level. Do not expose raw scores; separate tenants that need strict isolation.
5. **Row-level security gaps.** Postgres table owners normally bypass it, and policies that read other tables can have race conditions. https://www.postgresql.org/docs/current/ddl-rowsecurity.html
6. **Caches** must be keyed by principal set, and generated summaries built from one artifact only (inference).

## 3. Access control services

"List" means answering "what can this user read?"

| Option | List support | Fit |
|---|---|---|
| Postgres tables + row-level security | A join, in the same query | **Version 1** |
| OpenFGA | Stops at 1,000 objects or 3 seconds by default https://openfga.dev/docs/interacting/relationship-queries | Open-source upgrade path |
| Auth0 FGA | A Permissions Index streams flattened grants into your database. Production needs an enterprise contract; listed regions are US, Europe and Australia https://docs.fga.dev/subscription-plans | Poor fit if Asian residency matters |
| SpiceDB / AuthZed | Lookup suits users with fewer than about 10,000 resources https://authzed.com/docs/spicedb/modeling/protecting-a-list-endpoint. The change stream for larger sets is in early access, Dedicated plan only https://authzed.com/docs/authzed/concepts/authzed-materialize. Cloud from $2/hour https://authzed.com/pricing | Large scale, complex rules |
| WorkOS FGA | Yes; hierarchy plus groups, p95 check under 50 ms claimed https://workos.com/docs/fga | Worth a look if WorkOS is chosen for sign-in. List limits unverified |
| Amazon Verified Permissions (Cedar) | No list-resources call in the API https://docs.aws.amazon.com/verifiedpermissions/latest/apireference/API_Operations.html. $5 per million single checks https://aws.amazon.com/verified-permissions/pricing/ | Action checks, not search |
| Oso Cloud | Can return a list or a database filter https://www.osohq.com/docs | Avoid for now: sold to Tiny, and most of the team went to Temporal https://www-webflow.osohq.com/blog |

OpenFGA's own guide says that listing IDs first fails for Google Drive-like cases. It recommends a local flattened index or filtering by folder. https://openfga.dev/docs/interacting/search-with-permissions. So even with a service, large search needs a local copy of permissions.

Permit.io was not assessed.

Move to a service when several applications must share the same rules, customers define their own roles, or nested sharing outgrows one readable SQL function.

**Performance caution.** HoneyBee, a research system, reports up to 13.5 times lower latency than row-level security for vector search. https://arxiv.org/abs/2505.01538. Put the permission condition in the query explicitly and keep row-level security as a backstop.

## 4. Search and storage

| Option | Hybrid search | Permission filter | Freshness | Cost, location, hosting |
|---|---|---|---|---|
| **Neon** (Lakebase Search) | BM25 + vector in SQL https://neon.com/docs/ai/lakebase-search | SQL join; optional prefilter, off by default https://neon.com/docs/extensions/lakebase-vector | Searchable once written. BM25 statistics lag until vacuum https://neon.com/docs/extensions/lakebase-text | From $0.106 per CU-hour, $0.35/GB-month https://neon.com/pricing. Singapore available; Azure deprecated https://neon.com/docs/introduction/regions. Self-hosted engine: unverified |
| **Supabase** | pgvector + native text search https://supabase.com/docs/guides/ai/hybrid-search. No BM25 extension in its list https://supabase.com/docs/guides/database/extensions | SQL / row-level security | Same transaction (inference) | $25/month plus compute https://supabase.com/pricing. Singapore available |
| **ParadeDB** | BM25 in Postgres | SQL | With Supabase it runs as a separate replica https://supabase.com/partners/integrations/paradedb | $0.29 per unit-hour; self-host or own cloud https://www.paradedb.com/pricing |
| **turbopuffer** | Yes | Store principals on each document; built for tens of thousands of IDs https://turbopuffer.com/docs/permissions | Consistent by default; up to about an hour behind after very large writes https://turbopuffer.com/docs/guarantees | Minimum $16, $256 or $4,096/month; own-cloud on the top plan https://turbopuffer.com/pricing. Singapore available https://turbopuffer.com/docs/regions |
| **Azure AI Search** | Yes | Entra access lists now generally available https://learn.microsoft.com/en-us/azure/search/search-document-level-access-overview. 65,536 values per `search.in` https://learn.microsoft.com/en-us/azure/search/search-query-odata-search-in-function | Custom pushes: you sync permissions | Singapore region: Basic $0.101, S1 $0.336 per unit-hour https://prices.azure.com/api/retail/prices. No self-hosting (unverified) |
| **Pinecone** | Yes | 10,000 values per `$in` https://docs.pinecone.io/guides/search/filter-by-metadata | Eventually consistent https://docs.pinecone.io/guides/index-data/check-data-freshness | Standard from $50/month https://www.pinecone.io/pricing/ |
| **Cloudflare AI Search** | Yes | 5 custom fields, first 64 bytes filterable; 10 instances per cross-search | Sync-based for connected sources | $0.75 per 1,000 hybrid queries https://developers.cloudflare.com/ai-search/platform/limits-pricing/ |
| **OpenAI file search** | Yes | 16 attributes per file, 512-character strings https://platform.openai.com/docs/guides/retrieval | Unverified | $0.10/GB-day, $2.50 per 1,000 calls https://platform.openai.com/docs/pricing |

- Cloudflare AI Search and OpenAI file search leave little room for per-artifact access lists (inference). Cloudflare Vectorize also caps a filter at 2,048 bytes. https://developers.cloudflare.com/vectorize/reference/metadata-filtering/
- Vespa and Elastic add a second system to tune (inference). Vespa's enterprise plan starts at $20,000/month. https://vespa.ai/pricing/. Algolia and Typesense were not assessed in depth.
- Neon's `pg_search` is closed to new projects. https://neon.com/docs/changelog/2026-04-03
- Exit route: Neon's vector extension keeps pgvector's types and SQL, and its text extension uses standard `tsvector`. Elsewhere, `pg_textsearch` offers BM25 under the Postgres licence for versions 17 to 19, but must be preloaded, which a managed host may not allow. https://github.com/timescale/pg_textsearch

## 5. Is a graph database needed?

No. Use one table:

`link(tenant_id, from_artifact, from_locator, from_version, to_artifact, to_locator, to_version, type, created_by)`

Types: `derived_from`, `cites`, `embeds`, `mentions`.

- These links are known facts, recorded when a chart is inserted or a claim is written. Tracing slide → chart → range → source is a short recursive query (inference).
- Keep cell-to-cell dependencies in the spreadsheet engine, which already needs them to calculate. (Inference.)
- Versions on both ends let us flag "this slide uses an older version of the model".

**Evidence on graph retrieval**

- *Mixed on general questions.* In one study, the best graph method scored 71.2% against 65.8% for plain RAG on one multi-hop set, but lost on single-hop questions. Only about 65.8% of answer entities made it into the extracted HotpotQA graph. https://arxiv.org/html/2502.11371v2
- *Costs.* GraphRAG-Bench says graph methods often underperform plain RAG on real tasks, and cites 2.3 times higher average latency. https://arxiv.org/html/2506.05690v3
- *Some gain in finance.* A study with 100 questions on 255 news articles found entity recall up 6.4%, concentrated in questions about relationships between companies. https://arxiv.org/abs/2606.00062

These studies test graphs *extracted from text* by a model, not exact recorded links.

Graphiti needs Neo4j, FalkorDB, Neptune or Relate; Postgres is not listed. https://github.com/getzep/graphiti. Neo4j AuraDB Professional costs $0.09/GB-hour. https://neo4j.com/pricing/. Postgres graph syntax (SQL/PGQ) was pulled from version 19, so plan on recursive SQL. https://neon.com/postgresql/postgresql-19/sql-pgq-graph-queries

## 6. Plan

**Version 1**

1. Postgres with tables for artifacts, grants, groups, search entries and links. Neon is the first candidate because BM25 is built in; Supabase is reasonable if other needs favour it.
2. Each save writes the new version and an indexing job in one transaction. A worker re-embeds only entries whose `content_hash` changed. Keyword search can update in the save itself; vectors follow within seconds (target, untested).
3. Query: expand principals, run permission-filtered keyword and vector search, merge by rank, rerank about 50, recheck access, return text with locators.
4. Three agent tools: `search`, `read(locator)`, and `query(artifact, sql or range)`. All run as the asking user.

**Scale-up, only when measured**

- Partition by tenant. pgvector warns that tenants sharing one index affect each other's recall and speed. https://github.com/pgvector/pgvector
- Move search entries to turbopuffer, or Azure AI Search for Microsoft customers. This needs permission sync; keep the Postgres recheck.
- Move rule evaluation to OpenFGA or SpiceDB, streaming flattened grants back to Postgres.

**Main tradeoff.** One database gives immediate revocation and little to operate, but search shares resources with the application and filtered vector search needs tuning.

**What would change my mind**

- A test with realistic grants (users who see 0.1%, 10% and 90% of a tenant) misses the recall or latency target.
- A first customer requires Azure-only hosting or existing Entra permissions: start with Azure AI Search.
- Most real questions ask how companies are connected across many documents: trial extracted-graph retrieval.
- Row-level entries beat table cards on our own finance workbooks: add them.

**Do first:** write about 100 real finance questions with known source cells, and a test where a restricted user searches for text they must never see.

**Added after the fifth review, 18 December 2026.** One file holds things for different roles: comments need the commenter role, and speaker notes the editor role. So each search entry also names the least role that may see it, and the query filters by that, in the same step as the filter for files. Otherwise a viewer could find a speaker note by searching for a word in it.
