# Fork staging validation

This validation combines GridCraft c4bbb7f2ae4814b1ded52384b4aae8e8883db43e
with the CI proposal from bb6523817f90a31b4135d1dee8e58c77330115f3 and the
shared staging source at 4839908b83d38c22c84ba9f9e56bebe76b75e3fe.

The setup acquires the exact published staging revision before Cargo resolves
the sibling path dependencies. An existing different or dirty checkout fails.
The runtime, broker and fixtures are required. The Windows leg also requires
the scripting providers and runs the editor's native VBA test selection.

This fork-only branch gathers executable evidence for the shared-source
proposals. It is not intended to merge into main or the upstream feature PR.
It does not change the accepted craft-libs dependency sequence, satisfy the
upstream Actions approval, or certify Excel, printer or graphical accessibility
acceptance. Excel and owned OLE resources remain visibly optional unless their
individual required flags are set.

After shared ownership is accepted and the crates merge, a separate integration
must move every craft-libs consumer to one merged revision and update the lockfile.
The official integrated head must then pass the upstream workflows and native
acceptance. Keep the aggregate as the integration index until those gates pass.
