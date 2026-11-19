# LINK Automated Template Tools Microsoft Add-in
This project is a Microsoft add-in that will make numerous tasks in Microsoft Office less tedious such as auto populating images, data linking, and more.

##  Prerequisites
1. [Node.js](https://nodejs.org/en/download) (v26 or later)

## Usage 
1. Clone the repo.
2. Navigate to where the `package.json` file is by executing `cd link-automated-template-tools`.
3. Run `npm install`.
4. To start the add-in, run `npm start`.
5. To stop the add in, run `npm stop`.

## Updating Add-in Manifest
Office uses very stubborn add-in caching, so changes to manifest.json won't show up without doing these steps:
1. Close any open Office windows
2. Run `npm stop`
3. Press `Win+R` and navigate to `%LOCALAPPDATA%\Microsoft\Office\16.0\Wef\`
4. Delete everything inside that folder
5. Run `npm start` again to refresh the manifest (you may need to open the add-ins menu and re-add the add-in to your home tab)

# Authors
- Caleb Alemu
- Jerry Chen
- Tyler Combs
- Daniel Jara
- Oscar Li
- Ty Platow
