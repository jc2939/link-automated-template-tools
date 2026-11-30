To run this part:
You need to have .NET installed (I have the latest .NET 10 SDK from https://dotnet.microsoft.com/en-us/download/dotnet/10.0)
Also install the C# and C# Dev Kit VS Code extensions
Use the terminal to navigate to the agent folder
Run "dotnet build" to build all the extra files you need that are gitignored
Do "dotnet run" to start the agent
Somewhere in the output from that you should see "Now listening on http://localhost:17834"
Visit http://localhost:17834/health in a browser and you should see the same stuff as before, this means the agent is running
Go to the link-automated-template-tools folder in another terminal window and do "npm start" to get the addon running
    If you haven't run it before you will need to "npm install" first and possibly update your node version if you are on an old one like I was
    You will also need to run "npx -p @microsoft/m365agentstoolkit-cli atk auth login m365" and sign in your account with an Office license to get the Word license ready to run the addon
Once both the addon and the agent are running open Word and make sure you are signed in with your account (you may need to restart if you just switched accounts)
Then you should see the addon and use it like normal

Creating the exe file:
Navigate to the agent folder
Run the install.bat file and if the exe does not exist it will get created in bin/agent-publish/ProjectLinks.Agent.exe