# TOCENSTEIN
![TOCENSTEIN banner](./src/webparts/toCenstein/assets/banner.png)

## ✨ Summary
TOCENSTEIN is a sticky, performant Table of Contents (TOC) web part for SharePoint (SPFx/React).  
It builds a nested TOC from H2/H3/H4 headings, highlights the active section while you scroll, and optionally shows a “sticker” behind the card.
![view image](./src/webparts/toCenstein/assets/view.png)

## Web part properties
![view image](./src/webparts/toCenstein/assets/webparts.png)
#### The web part provides the following properties:

- **Show Headings 1** — whether to show H1 headings.
- **Show Headings 2** — whether to show H2 headings.
- **Show Headings 3** — whether to show H3 headings.
- **Hide in mobile view** — whether to hide the web part on small screens.

## Used SharePoint Framework Version

![version](https://img.shields.io/badge/version-1.21.1-green.svg)

## Applies to

- [SharePoint Framework](https://aka.ms/spfx)

## 🧰 Requirements
- **Node.js 18 LTS** (e.g., 18.19.0)
- **npm** (comes with Node)
- **Gulp CLI**
- Microsoft 365 tenant (for hosted workbench / deployment)

```bash
# Recommended via nvm
nvm install 18.19.0
nvm use 18.19.0
node -v
npm -v
```
## Local testing
- Clone this repository
- In the command line run:
```bash
npm install
gulp serve
```


## Deploy
```bash
gulp clean
gulp bundle --ship
gulp package-solution --ship
```
## 🚀 Features
- 🧭 **Sticky panel** that stays visible while scrolling
- 🔍 **Scroll-spy** (IntersectionObserver) to highlight the current section
- ⚙️ **Smart refresh** in **Edit** mode only (1s poll; re-renders only on real DOM changes)
- 🧩 **Property Pane options**: title, H2/H3/H4 toggles, hide in mobile, show/hide sticker
- 🎨 **Modular SCSS** with a clean “card” lookdetails on the community, open-source projects and other activities from http://aka.ms/m365pnp.

