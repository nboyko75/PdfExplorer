git rm --cached -- ./Whl/*
git rm -r --cached -- ./Whl/
rem git add -- .gitignore
git diff --cached --name-status
git commit -m "Stop tracking ignored files"
git push