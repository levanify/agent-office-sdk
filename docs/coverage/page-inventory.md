# WORK-G1 · Page insertion and the historical PDF batch

The original A08 bookmark and link-target failures must remain verifiable when PD-19 adds insertion. A live inventory must still exercise rotation, bookmarks and link destinations exactly and account for insertion independently. Never treat a subset assertion as an inventory.

Accept the exact reviewed test module only when every linked case also declares its checked inventory fixture. Compare the original commit, failure IDs and fingerprints, the full new module and the full fixture. Reject a missing or modified fixture, different case, replaced assertion or changed refusal. The normal source checker must independently read both on-disk files and confirm the fixture import. Retain the original and rotation-only checks unchanged. The review runs on local synthetic inputs, has no effects on file authorization, and adds only a bounded scan of the linked cases during proof collection.
