# SL-28 · D04 D10 · 3D models and static views

Start at `594b77d2db365d983798f2cf4be347c39a99d964`.
[The model requirement](expanded-plan.md#L1632) calls for rotation,
an independent camera and a static fallback on a second host.

## Contract

Register `setModelView` for editors. Creation takes a slide, optional
name, point rectangle, indexed triangle mesh, XYZ rotation in degrees
and perspective camera. A view edit takes a shape address and changes
the rotation, camera or both. The asset has 3–256 vertices with XYZ
coordinates in −1 to 1, one to 256 nondegenerate triangles of zero-based
indices and one RGB colour. Use camera distance 3–12 in model units and
a 15°–90° vertical field of view. Restrict frames to 1–4,096 points per
side and at most 4:1 in either orientation. Reject invalid faces,
invisible results and unknown templates without mutation.

Persist an embedded GLB 2.0 asset without external resources. Keep
camera and rotation in native model view XML. Use deterministic
perspective projection, depth testing and flat shading to generate
a transparent PNG in the same aspect ratio. The model raster and
the static fallback picture must resolve to the same PNG. Targeted
`model3d` inspection exposes the mesh, rotation, camera and fallback
format. View-only changes retain the GLB bytes, including when
several views share one asset. Only the supported embedded mesh
can be edited. Do not run or download external content.

Structural review used the local Open XML SDK model schema and two
retained 3D presentation packages. Their generic model relationship,
model/camera/transform structure, raster and alternate fallback guided
this original implementation. No reference asset is redistributed.

## Checks

Read package relationships independently, inspect the binary header,
mesh and native transforms, verify PNG pixels and render the fallback
in a host without 3D. Compare rotated and zoomed views while requiring
identical asset bytes. Check undo, redo, reopening, copy independence,
invalid and conflicting commands, permission boundaries, retry and
agent/editor workflows. Hold native PowerPoint and release validation
separate from local rendering or internal round trips.

## Focused evidence

- The four SDK cases at `5d70ceaa` rejected the unknown edit. At
  `06eb0d49`, 82 cases across model views, the edit inventory and
  diagram copies passed with 778 assertions. Package checks and
  direct GLB header, vertex and PNG pixel comparisons covered
  rotation, zoom, changing occlusion order and copied views. The
  static page renderer loaded the referenced PNG after both forms
  of reopen. The published command matched the standalone spec.
- The browser at `e57c892e` found zero insertion buttons. At
  `93de7a77`, the PostgreSQL and Chromium case passed 32 assertions
  in 3.99 s. Creation used an independent mesh, with camera controls,
  MCP inspection, denied writes, cross-tenant isolation, concurrent
  retry through HTTP and MCP, undo, redo and a PowerPoint copy.
  The case uses test-local announcement. Production announcement
  remains with the owner.
- Strict engine, server and browser types, changed-file lint and
  formatting passed. History verification covered 20 locally pinned
  claims and 153 files. The coordinator checks new command pins,
  registry and replay on the combined branch.
- Scope is the indexed single-colour mesh and perspective view in
  this contract. Coordinates are stored as float32. Unsupported
  imported models stay untouched. The raster has a longest side of
  256 pixels. This run did not include native PowerPoint or a second
  independent Office host. External appearance and release performance
  remain open.
