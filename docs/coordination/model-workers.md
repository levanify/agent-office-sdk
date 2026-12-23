# N02 · Focused comparison on 25e4a09c

The worker-limit check failed at f1c89b59 before the CLI recognized a worker count. The independent partition test also identified missing exports at ae6a0cec. Only the assertion failure is used as a first failure.

The fixed CLI and partition tests passed alongside existing model-count checks. The boundary suite also rejected mixed revisions, changed model order, switched workers, mismatched seed intervals and missing, duplicate, reversed or malformed results. The coordinator still records one immutable batch only after checking every reply, all historical intervals and the clean revision. The serial path remains the default.

For a focused comparison on 25e4a09cc99072f24207ec8d259d8f302245e584, one worker and two workers ran the same 20-step chains for seeds 9 and 10 against the ordered collection of twelve private models. The two sets of records were deeply equal. Elapsed time including worker launch was 7.084 s and 5.950 s respectively. The peak sum of sampled worker resident memory at 250 ms intervals was 1,408 MiB and 1,748 MiB. Each run launched fresh processes. This measures the worker path, including child startup, on two particular models under concurrent development load. It does not establish a speedup for other models or the in-process default. Use one worker when memory is constrained.

No workbook contents or model identities are included. These diagnostic samples earn no release credit. The full clean main run still requires 10,000 accepted changes per model, all edit categories and an independent comparison at every step.
