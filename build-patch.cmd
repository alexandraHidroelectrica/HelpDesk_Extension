cls

call gulp clean

call gulp build --ship

call gulp bundle --ship

call npm version patch --no-git-tag-version

call gulp package-solution --ship

call explorer .\sharepoint\solution\