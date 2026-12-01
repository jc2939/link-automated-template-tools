using ProjectLinks.Agent;

// The whole program is one line: hand the command-line arguments to Cli, which decides
// whether to run the HTTP server ("serve", the default) or a one-shot command ("apply",
// "register"). The number returned here becomes the process exit code, which is how the
// test scripts (and Windows) tell whether a run succeeded.
return await Cli.RunAsync(args);
