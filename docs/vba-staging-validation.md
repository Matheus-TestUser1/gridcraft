# Fork staging validation

This validation combines GridCraft c4bbb7f2ae4814b1ded52384b4aae8e8883db43e
with the CI proposal from bb6523817f90a31b4135d1dee8e58c77330115f3 and the
shared staging source at 625ff095563a4896a42746d875824cfe49703aab.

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

The updated shared source includes bridge review commit dc4e79ced909a7076208b8e8196215eb1e60362f.
Its 37 tests and all-target Clippy passed on Linux. Windows GNU all-target checks
compiled successfully. Integrated native acceptance is evaluated by this workflow.
Application source includes the exact upstream Rust 1.101 chart correction and
the Windows file-lock regression correction from e82ee80e2017f901e3965db583127a5ad1e97515.

The shared-source follow-up 9b74339bbccdc89325729835ddac16ea2dda1ca0
preserves ComboBox source-order semantics. Its 38 bridge tests passed on Linux.
Both hosted legs select the application's existing craft-fonts revision, retaining
required-font checks for the native editor build.
