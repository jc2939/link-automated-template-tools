using Xunit;

// Several tests redirect Console output, set environment variables, or start the HTTP server.
// Those are process-wide, so tests run one at a time. The suite is small enough that this costs seconds.
[assembly: CollectionBehavior(DisableTestParallelization = true)]