# T10 embedding guide installation

T10 and WORK-H4 require a fresh customer folder to install both public entry points and every transitively required Office package from the supplied archives. The guide names the React and server tarballs directly and resolves internal workspace dependencies through local file overrides. Follow the actual package manifests. Include Board and the Table provider introduced by RT-01. Do not infer coverage from a fixed list of older package names or from the compiler harness, which links dependencies from the checkout.

Run the installation part of the guide on its own, without starting an identity provider, database, Office service or browser. Use a private temporary project, prebuilt SDK archives, Bun 1.5.0 and cached third-party libraries. Validate the types in the extracted guide files. Fail on an incomplete package graph and remove the temporary project on success and failure. The full guide must still set up a fresh organisation, use an independent host sign-in and demonstrate a saved edit and calculated total on the spreadsheet.

Test the documented dependency graph from an empty customer directory. Protect the original guide, bundled dependencies and independent sign-in instructions from accidental omissions. Record separate evidence for the actual archived packages, the live local identity and editor workflow, a guide-only agent and the owner review of unit 5.6. Installation success alone cannot close T10.

## Installation evidence

Revision `6be6f9ba` recorded the [failed comparison](evidence/work-h4-6be6f9ba-guide-archives-red.json). The guide omitted Board and Table. A separate installation of the SDK archives from `b0078251` failed to resolve Board from both public packages. Those archives predate the server’s Table dependency.

Revision `8ff37f10` passed the [isolated dependency test](../../packages/checks/src/server/guide-archives.test.ts) with ten Office packages. The test builds local manifest archives, follows the workspace graph and includes the incoming Table dependency. It uses an empty cache. The real archive trial used copies of the twelve SDK archives from `b0078251` and cached third-party packages, with network access denied. The [guide](../guide/put-it-in-your-app.md) installed and compiled in a new folder. Removing either guide boundary, omitting Board, skipping the compiler step or inserting an invalid type each failed independently. All six runs left no customer project behind.

With freshly built archives under `packaging/dist/archives`, repeat the installation check from the repository root.

```sh
bun --no-env-file --no-install packaging/follow-guide.mjs --install-only
```

## Remaining T10 checks

Repeat the archive check on the integrated revision with the actual Table provider. For the live example, reserve ports 4200, 4310, 4311 and 55433, Docker with Postgres 16, an unused `customer-database` container and volume name, and Chrome. Use a disposable host identity. The default guide runner checks the local app, calculated total, saved edit and selection callback. It stops before the agent section.

[Unit 5.6](../build-units.md#56-plugin-skill-developer-guide-your-review) also requires a fresh agent with access only to the guide and distribution to show a working spreadsheet in its own app with independent sign-in. Record that trial and the owner review separately. T10 and WORK-H4 remain open.

## Independent trial and repeatable check

T10, WORK-H4 and WORK-G1 require the guide to work without access to the checkout. On 22 December 2026 a fresh agent received only the guide and the twelve archives built at `0abfedf5648ca9114e1168ca84146593b26a7472`. In an empty project with Bun 1.5.0, Postgres 16 and a local cache it installed 144 packages, checked 740 files and built the example. The agent set up a disposable organisation, generated its own host sign-in and opened Budget beside the chat in Chrome. B2 and B3 showed 120 and 80. B4 showed 200. Editing B2 to 145 changed B4 to 225. A new browser context showed revision 2 with the edit and SUM formula intact. The services, database, temporary credentials and trial storage were removed. This exercised the local development server. The owner review of unit 5.6 remains outstanding.

The delivered SHA-256 values identify this trial only. Repeat it on the release candidate. Whenever the guide changes, require fresh independent evidence before updating the guide fingerprint in the regression case.

```text
9eaa1f3673c429ab41b74983d6ba1263095d22143a7620e58c965f783df8b1bf  put-it-in-your-app.md
7a2f859bf7f5aebe930f42088b78440a5bf9be791aac6946236d8ae57a3020d5  office-board-0.1.0.tgz
13949cf5ee751dad4f91973926497ea0567559f8f2d9140d7a1c119cbc04cfd5  office-core-0.1.0.tgz
40c704db4fac28b905e2a380ba322105192384caf5f9ddd4fb97d8f78f7d8bf2  office-deck-0.1.0.tgz
35df5de3548d1cd6ef01119e085841d612ab390df86bda53a71f6d505334d626  office-doc-0.1.0.tgz
30e0967fe833a24a271c6ab08bbbf9fd890e8b017d46bc2a2f8ab3496d878175  office-draw-0.1.0.tgz
74e8c0f23bbfa9083d0079a6df892c5ab5adee57e120c7be34712ddf8c25661b  office-office-addins-0.1.0.tgz
64439b4caa5caa888a6d13e8b5f3a1eb790f8f671189353426252aa93ff3a38e  office-ooxml-0.1.0.tgz
f484056be8d8a849aa272360512007f1137c32d3d4dcb8f051a5a2750fb34900  office-pdf-0.1.0.tgz
b9cc969d571385a3b14420f8759949e523f2c7ee849f58bf97d836ae2be11629  office-react-0.1.0.tgz
77c31e9f711b98943bd53e6c6a899861d48e88f07eebfaf8074d9dca57ba4193  office-server-0.1.0.tgz
48e03516edecee84142df607592bb8f4357ef9b447a94ba1465abd63c3e9dcf6  office-sheet-0.1.0.tgz
1c0cd950be2b25f1bb011606b5eaebc3c3c6b6a13f5af4efe985911ccd76f6a7  office-table-0.1.0.tgz
```

On every revision repeat the empty dependency installation and execute the guide's actual signing and first-file scripts in an isolated folder. Substitute only the disposable Office endpoint. Verify the generated link, initial cells, formula, edit, save and fresh sign-in. Another identity must be unable to read the private sheet. Dispose of test keys and temporary storage on failure too.

The original review must require exactly one passing result for each of the installation and signed example cases, matched by path and full title. Reject a missing, failed, duplicated, skipped, renamed or relocated case and unrelated T10 tests. Passing both permits review by the owner. Never grant owner approval from an automated trial.

At `0c1f5090` both guide cases passed with 19 assertions, including refusal of a different signed user's read. The [review case](evidence/work-g1-0c1f5090-onboard.json) then exposed the hard-coded open result even with both cases present. At `2f0fb17f` the three original review suites passed all seven cases with 87 assertions. A complete run on the integrated revision and a separate unit 5.6 owner decision are still required.

## Trials of the first beta

On 23 December 2026 two more fresh agents each received only the guide and twelve new archives.

The first one stopped at the page. It was signed in to the Office server as the administrator, as the guide asks, and opened the page of the example in the same browser. The page worked as the administrator and showed no file. `4a44f7b8` holds the [failing case](../../packages/checks/src/beside-chat/guest-names-the-person.test.ts) and `f456bfd1` the repair. The guide was corrected where that agent had to guess.

The second one followed the guide below with archives built at `23323be8`, in one browser that stayed signed in as the administrator. The page showed the files of Nia, the sheet opened with 120, 80 and 200, a change to 150 gave 230 and was still there after the page was opened again. After both tabs were loaded again, each kept its own person. A second person of the example app got 404 for the file and could not change it. The production build opened and saved the sheet under the content policy of the guide. The agent had to guess how to serve the built page, how to take the person from a session, and how to write the policy for `localhost`. It did not try `https`, two different sites, the container, documents, decks or another browser.

These values identify that trial.

```text
159355c4d47aa09f5835f62909218e86f733d1c89dedf2eb9382e7d1ea7402d7  put-it-in-your-app.md
1880c94eb56d8171d20ad62f3d357617b975440c423381d22cf5afc15d19ba23  office-board-0.1.0.tgz
644ba975083bed5a4bb95eceeb79dd7da1c549a620c86c9e8c3fa72ddf6675c4  office-core-0.1.0.tgz
1eb173e4f24756c1f2e307b8e912aca0514c6ae76dd13c3c3a57b3c1c5c69788  office-deck-0.1.0.tgz
f9f3585adef517689a50df94b39f8d1b124cb44e9f7e42e9ec5bf2f58e9e109f  office-doc-0.1.0.tgz
a7244a4f6791b5f0601ad76d7583b49862f578a2146739a2b973a5e89c5732f4  office-draw-0.1.0.tgz
4676eeb5fb3946eb0ce4d30b9511695d31e0530dab3862ea05a01b1a4ce738e3  office-office-addins-0.1.0.tgz
9ddd57373aae6db57b0e161d0d8132ca9149d0bff4dba8c0a81a69cb3e17d064  office-ooxml-0.1.0.tgz
bb779866f513f336ea1b6b2c51e1f06bf392573bc771cf118cf2d1b0b4e1000e  office-pdf-0.1.0.tgz
f4ed0b23f64a7532a41918b7eac07aaac20156377afb1ce15ec185a90be3925f  office-react-0.1.0.tgz
82939831654a5482afbe81dc9896ac6cfce68981b64dc69e59055dbe5f1153d3  office-server-0.1.0.tgz
0569587cf9aa313eecf31c97587746ce910a85c4a38da0c96a5237a63811419e  office-sheet-0.1.0.tgz
bece3d3a7ada740b600056439a72c5033fe8d833a5d3cc63cb8fcccdf05b5c36  office-table-0.1.0.tgz
```

## Trial of the third beta

On 24 December 2026 a fresh agent received only the guide and the ten archives that are left without Board and Table. It followed the guide up to and including the production build, without a fault or a workaround. It installed 143 packages, and the type check found no errors in 913 files. In the browser the sheet opened with 120, 80 and 200. A change to 150 gave 230 and was still there after the page was loaded again. A second person of the example app got 404 for the file.

It used the package cache of the Mac, and did not serve the production build. It did not try the container, `https`, PDF editing or the agent section. It found these places unclear: links to other pages of this repository are dead for somebody who has only the archives, the guide does not say that the page shows the list of files again after a reload, and it does not say how to try a second person.

These values identify that trial. The first is of the guide with 0.1.0 in place of the version, as the test compares it.

```text
bdb987ceffd3c4783a0bf0139755137ff1ced3e0bea7a4135e248c3751f2d012  put-it-in-your-app.md
dfb5d050b660d9584dd3c3b98cc4b6c61481d4bfd41e6a16d4187649820f1ce9  office-core-0.1.2.tgz
7255095a97343f57c4fabc00fa38f3d85588e727b4454d9f14065b75df2d3cb8  office-deck-0.1.2.tgz
52f67f7b29bb8809e83a7cd299249f5983368207f3f48cfacf4ee2126d0700f6  office-doc-0.1.2.tgz
21da10ebd405225348d5572e8f4827d4e2d581d7d2a6237b58a89966de783458  office-draw-0.1.2.tgz
8ec958384f16cfa6df8c288fe748be69358ac9ef073f600e5266b0e80611a5e8  office-office-addins-0.1.2.tgz
b6ff5baf51b1f66ca5364c54a5f14dbeb9876613ba5e31860cc7783acddd02ac  office-ooxml-0.1.2.tgz
eaf4af5bff56670243bca640621be215b64bb5547cd75f3f42959fd5ef787100  office-pdf-0.1.2.tgz
0286ce4dbdc11569583849b86c15c7a9c2b0ebd46cfb548cde4ff3e54626c864  office-react-0.1.2.tgz
d439fc6406f1df340b90572e48c790bc7b766ba676d2b82efcae599a6a97b366  office-server-0.1.2.tgz
59c7d92e0f3420a2e8aec0fb05a15649b97ef7f01cfd110e2ad473b5a4290d91  office-sheet-0.1.2.tgz
```

## Trial of the move to Effect

On 1 January 2027 a fresh agent received only the guide and the twelve archives built at `6a6e9fc54`. It installed 55 packages, and the type check found no errors in 1,170 files. In a real Chrome the sheet opened with 120, 80 and 200. A change to 150 gave 230 and was still there after the page was loaded again. A second person was refused the file by every action that was tried, and so was an administrator. The page kept working as Nia in a browser that was signed in to Office as somebody else. The production build was served, also with the content policy of the guide, and nothing was blocked. An agent without a paid key changed the sheet live, one that may only read got 403, and `takeBack` worked.

It got stuck once: the guide did not say how people get into the site of the Office server itself. It had to guess how to make an administrator, how to try a second person, how to serve `dist`, and that a file is closed after a reload. The guide was wrong in the number of archives and in the name that the history shows for an agent. It did not announce the request for `/favicon.ico`.

It did not try the container, `https`, public addresses, PDF editing, the variables for the look, the window for sharing, documents, decks, the chat with OpenAI, a token that runs out, or another browser.

These values identify that trial. The first is of the guide with its real version numbers.

```text
d547def67966e4da1738cae83e0a65dbf0328d7d438edd3d6a4580338239c981  put-it-in-your-app.md
e964f32ff662e7e381350d2c1aceea6bfbc109248dd838c4a12a803d4b1dfb9d  agent-access-client-0.5.0.tgz
7c932bd8b350cdcf2ebdc9036a358536d44541dbc1053522f43a1e4f35be1e4f  agent-kit-product-0.2.0.tgz
6cad1a4b0fc1550045c3c320fd500bd0be85dbf1a0289fa2bcf5b58e65f890db  office-core-0.4.0.tgz
f7665485042e2669bdb282143e3e3cbf67a811989d3887b639c029de56a959e7  office-deck-0.4.0.tgz
a5af6778cd777aa8a3a90001315fcff7de7d866fa8c5fc039695a1b7ea6183cf  office-doc-0.4.0.tgz
fd3758308316da0189e82a7016ab68086328a3e1b0f9cc25dfe77ad1d3cd4296  office-draw-0.4.0.tgz
6a49ec96bf66e2e681cda4825bef78568a777936aa98b7a4a0c36c7f4e5fdd08  office-office-addins-0.4.0.tgz
0017fbf85569aef5462e1a23ff2566acde62ddc4feb65c6851edd488623c9c78  office-ooxml-0.4.0.tgz
563967c362a5f7585ef718be094d89dea5c001950d3aa1d6653e48fcd8d7c3d2  office-pdf-0.4.0.tgz
e881318e56fb53d0a451110089c4e96a874c478452ffe5e8e8807fb6c4ab5364  office-react-0.4.0.tgz
68304b07e1e3c938008f2d6f9a563193062dda5ccb2f02802d5fc1b13d6a5309  office-server-0.4.0.tgz
e5916ab8016c300a833f9d35bbb7d9ff00b1caa00ef4b0ec32783111d7cddc20  office-sheet-0.4.0.tgz
```

The guide was changed after that trial, so a second one followed:

- The example answers `/open-office`, where people come from the button **Sign in** of the Office server, and `signInUrl` names it. The token goes to the Office server in a form and never in an address. New sentences say why, how long the token is good, that it works more than once, and who decides about administrators.
- `office-token.ts` can name an administrator.
- New sentences say how to try a second person, how to try `dist`, that a file is closed after a reload, that the first file after a start opens slowly, what the twelfth archive is for, and that the links lead to files in the source.
- The table for going online names `signInUrl`, and says that `office` in `office-token.ts` is the public address.
- The sentence about the name beside the changes of an agent says what the history shows.

Later that day another fresh agent received only the changed guide and the twelve archives built at `4aeb3849c`. It copied the code of the guide by a script and changed nothing in it, apart from the changes of person that the guide asks for. It installed 55 packages, and the type check found no errors in 1,171 files. In a real Chrome 159 the sheet opened with 120, 80 and 200. A change to 150 gave 230 and was still there after the page was loaded again. A second person could neither read nor change the file, over HTTP and over the live connection, and neither could an administrator. The page kept working as Nia in a browser that was signed in to Office as the administrator. The button **Sign in** of the Office site led through `/open-office` back to the file, and a `return` to another site ended at the start page of Office. The history of Chrome held no token, and neither did any file of its profile in plain text. All of this except the second person and the administrator was repeated with the production build and `vite preview`. An agent changed the sheet, and `takeBack` worked. Nothing blocked the page under the content policy of the guide.

It found nothing wrong in the parts that it followed. It had to guess the address of a file on the Office site, how to try two people in one browser, where `office.takeBack` comes from, and how the agent makes a change. The guide does not say that `vite preview` passes on `/open-office` too. It did not try the container, `https`, public addresses, PDF editing, documents, decks, a token that runs out, a read-only agent, the variables for the look, or another browser.

These values identify that trial. The first is of the guide with its real version numbers.

```text
e37da5367d4c28f67d5c69f14339452db95f584c6afd458902bccd63677a2dec  put-it-in-your-app.md
e964f32ff662e7e381350d2c1aceea6bfbc109248dd838c4a12a803d4b1dfb9d  agent-access-client-0.5.0.tgz
7c932bd8b350cdcf2ebdc9036a358536d44541dbc1053522f43a1e4f35be1e4f  agent-kit-product-0.2.0.tgz
3c7f3db6a211496c39570c2bcf926ebb554279f4877cdf008f577aa783bc87d2  office-core-0.4.0.tgz
27f8712292257dc64bf0e4b75b224263c22b96dee47dcd453f8c621bbe8b17ce  office-deck-0.4.0.tgz
974b6f445e3c4e9dd0ebe9dd341759059520e564c3c4d95fda46806daa4bb0ea  office-doc-0.4.0.tgz
c77632eb19acdf7c4bcc08d5a6a3145122d2086c67541963957e638c4e87d528  office-draw-0.4.0.tgz
f970d6a43bf128a4f517712649124defef38b66eb8870debb551cc70b1253282  office-office-addins-0.4.0.tgz
51bfb058ecd5999e84598134cdb05fccb29e01139166dbc890ada662deaffc19  office-ooxml-0.4.0.tgz
9747c2c8f54bb879417c617e03605e20f0d5e7225cd5b12e8f01fad87934f1f0  office-pdf-0.4.0.tgz
c44111feb3af18f0ba01d3d8e447fcf9f7a8c764520741271e3fbcf222ce3f1b  office-react-0.4.0.tgz
0afd4ad0930dc0e1bb1869f442f2da8e202d0746169fcc6c476ee4806beafdd4  office-server-0.4.0.tgz
8774f3423351750722d16e3bdf0befc319ac6cddd3cec17b2271e7e9b88f1c68  office-sheet-0.4.0.tgz
```

One change of `@office/react` came after that trial, in `0e2c80b22`. It touches three files of the connection, and the guide uses none of it. A page that loses the connection in the middle of the answer does not ask for the same new workspace again.

## Trial of 0.5.0

The guide was changed again for 0.5.0. It now says how to see two people in one browser, which address a file has on the Office site and how to link to it, that `vite preview` passes on `/open-office`, that an agent calls Office with its own token, and where `office.takeBack` comes from.

On 1 January 2027 a fresh agent received only the guide and the twelve archives built at `b06997cde`. Every printed command worked the first time. It installed 55 packages, and the type check found no errors in 1,171 files. These parts worked: opening the sheet, changing it and loading the page again; the refusal of a second person; the way into the Office site and a link to a file there; two people in one browser; the production build with `vite preview`; and an agent that changes a cell, which the page takes back.

It had to guess in six places. The guide does not say to choose "Sign out" first when two people share a browser, and that part comes before the page that it needs. The code with `agentToken` has no file name and no whole example, and the guide does not say how the `request` of the agent reaches the page. It also does not say that the first `fetch` needs no `request`, or what `changeId`, `baseRevision`, `seen` and `g1-` mean.

These values identify that trial. The first is of the guide with its real version numbers.

```text
612e556991489f95fb74c4dba172564a6c727eb401275e26e82fb6221d56d3a9  put-it-in-your-app.md
946a0652b6f43450b44767dd309d511dcca91edbc2edc1b805a162994bd01cf4  agent-access-client-0.5.1.tgz
077067f1be648762b8b080dd4e7c631eeb23d0e7d9ea93f0f96fd122bd62e783  agent-kit-product-0.2.2.tgz
6fbb445c498f5ccfdc3fd1d941eceab48fff7c6bc934961bb723d151e7ff27d2  office-core-0.5.0.tgz
bee378965f1b1a5e43ae8e5df8b71f6cf8a35ebe00389a17bf6cbd64869de287  office-deck-0.5.0.tgz
cb820db07af71cd56d54d1df386a6581848edd1a16820fad6d0ad97aa84caecd  office-doc-0.5.0.tgz
d960030861a8dabbacb6fa408f8d4dbea45c1fdc14eaad2ebef809ffb6c8a820  office-draw-0.5.0.tgz
afe592985fe16e93d6bcc004a93d6e24a3faaed7e91bcd742ef7ed24bac63971  office-office-addins-0.5.0.tgz
1ac8a1be5f1fe30466348dcb9ec70113d66cc39a9809dc8a35e33e1434b1b7be  office-ooxml-0.5.0.tgz
7493f94b063938346d13d7aa424aa70bb09a33304f4144cb860d9cda03ccec16  office-pdf-0.5.0.tgz
9dfe1be64bbeb177166f057d6ca5218a4abfa023be217d966616d7bd3f716dd8  office-react-0.5.0.tgz
be56a189a619be2e5e1b29acea7d3453b07188c4dd6a79ec84d7407e68febc55  office-server-0.5.0.tgz
adbc7ba7235fe4e0f353d69e2394d942a88507daebe7ab2c598b8016902cc239  office-sheet-0.5.0.tgz
```

One change of `@office/server` came after these archives were built. When the same new workspace is asked for twice at the same moment, the second answer is `again` in place of an error. The guide uses none of it.

## Trial of the move to Node

On 1 January 2027 a fresh agent received only the guide and the twelve archives built at `7362dda58`, and worked with Node 26.15.1 and npm. It copied the code of the guide by a script, and no code of the guide had to be corrected. It installed 69 packages without a warning, and the type check found no errors in 1,195 files. In a real Chrome the sheet opened with 120, 80 and 200. A change to 150 gave 230 and was still there after the page was loaded again. A second person and the administrator could neither read, change nor download the file, over HTTP and over the live connection. The button **Sign in** of the Office site led through `/open-office` back to the file, and a `return` to another site ended at the start page of Office. The production build was served with the content policy of the guide, and nothing was blocked. An agent without a paid key changed the sheet live, one that may only read was refused, and `takeBack` worked, also after a person had changed the same cell. No token was in an address, in the storage of the page, in the logs or in `dist`.

It found no statement that was false. These places made it guess: the guide gives the code of an agent only in parts, without a file, a command or a whole example. `agents.md`, which it links for the actions, is not among the archives. The example has no button that takes changes back, and the guide does not say how the `request` of the agent gets to the page. The guide does not say how to set the content policy, nor which addresses it needs on `localhost`.

It did not try the chat with OpenAI, the container, `https`, public addresses, PDF editing, sharing, `office.offer`, the variables for the look, a token that runs out, or another browser.

These values identify that trial. The first is of the guide with its real version numbers.

```text
69cef263b7e0334b709db0248b79fda1268fb686a4b2f569271d183c5a01e249  put-it-in-your-app.md
946a0652b6f43450b44767dd309d511dcca91edbc2edc1b805a162994bd01cf4  agent-access-client-0.5.1.tgz
077067f1be648762b8b080dd4e7c631eeb23d0e7d9ea93f0f96fd122bd62e783  agent-kit-product-0.2.2.tgz
3ee11bc9114d860e21d453e0d2ac268c8bd450c48c50caa5021b62a6ac63b3da  office-core-0.5.0.tgz
a36ba07d624ebad70d238039f0a497c9260d5e7bd362d7270eb3efe2cc44a5ad  office-deck-0.5.0.tgz
b1bde39a098044a725ac3cf9bdbbfa637a77ae7578578fcaa5f7281e050d1dc2  office-doc-0.5.0.tgz
5b984c81c59bc74da460533f033772734d436801ede6846ca305461be3f36e6e  office-draw-0.5.0.tgz
3992b7e1615b490dfa5abf7933e82cfea0fdf9ca9801facecbaf2b2dbaf13570  office-office-addins-0.5.0.tgz
f71fb59848945473820c33b6ba87438225c90e6abf1cfd92bed9ee8cafbf5465  office-ooxml-0.5.0.tgz
c2968eb8626986c3a65b0c1f142c60962852ec74638ec93b04f6b93384b53195  office-pdf-0.5.0.tgz
57d146e6d878274269c142d04ee319b6e0c4837ff46a2db91529a1e24f189ddb  office-react-0.5.0.tgz
0c649c7589cc96922db09c63ada5d62714757d9699e94c4fc0b16cfe8ab3c0cc  office-server-0.5.0.tgz
4b94666bb9f991ba4b9660b69b1d0c2108066155804ad68a14fc6eadecd6488f  office-sheet-0.5.0.tgz
```

One change of `@office/server` came after these archives were built. A file worker asks Node for the folder of its compiled code, where it read `NODE_COMPILE_CACHE` itself. The guide uses none of it.
