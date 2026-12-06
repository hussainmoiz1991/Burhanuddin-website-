# Burhanuddin's website: how to put it online

## What's in this folder
- `index.html`: the whole website (tabs: Home, About me, My projects, Photos)
- `photos/`: 6 cropped photos (phone screen bars removed, school badge blurred)
- `CNAME`: tells GitHub the site's domain is burhanuddin.online

## Papa's settings (top of the `<script>` in index.html)
- `SHOW_SCHOOL = false`: change to `true` to show "Habib Public School" on About me.
- `PROJECTS`: copy one `{ ... }` block to add a project card. Put a URL in `link` to show an "Open it" button.
- `PHOTOS`: add `["file.jpg","Caption"]` and drop the file in `photos/`.

## Put it online free (GitHub Pages, ~15 min)
1. github.com, signed in as hussainmoiz1991, New repository: name `burhanuddin-site`, **Public** (free Pages needs public), Create.
2. "uploading an existing file": drag in `index.html`, `CNAME` and the `photos` folder. Commit.
3. Repo Settings > Pages > Source: "Deploy from a branch", Branch `main`, folder `/ (root)`, Save.
4. In the same Pages screen, Custom domain: `burhanuddin.online`, Save.

## Point the domain (at the registrar where you bought burhanuddin.online)
DNS records (delete any old A / parking records for @ first):

| Type  | Host | Value |
|-------|------|-------|
| A     | @    | 185.199.108.153 |
| A     | @    | 185.199.109.153 |
| A     | @    | 185.199.110.153 |
| A     | @    | 185.199.111.153 |
| CNAME | www  | hussainmoiz1991.github.io |

5. Wait 15 min to a few hours. Back in Settings > Pages, tick **Enforce HTTPS** once it lets you.
6. Open https://burhanuddin.online

insiya.online: same steps later with a second repo (`insiya-site`) and its own CNAME file.
