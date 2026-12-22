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
