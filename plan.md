# General Specifications

## Arguments
organizer.ps1 

-sources [paths]
-destinations [paths]
-file [file]
-categories [categories]
--dry-run
--save-databases
--load-databases [database_tag]

### Note
- Categories can be optional, but if it is passed, should be 1-to-1 with destinations, implying that each cast goes in that dest. 
- Example: -destinations ./vids ./imgs -categories videos images
- Database save / load should be in case a dry run is used, so a real run after can be done from the same databases instead of a massive re-hash. Database_tag is some arbitrary way of pointing to the given set of dbs
- file is an exclusive argument. If used, all info on src/dest/cat/dryrun should be pulled from some file. Used for many dirs etc to avoid long typing

## Flow
-  Create hash databases of each image and video file in the destination directory(s). One table will store all destinations, so not to miss duplicates

- Then, create another database for each source directory. Each source dir should get its own database. 
- Once all hashes are formed, the program will scan through the destination, checking each hash. 
- If a duplicate is found, maintain hash in destiantion, prune from all sources, and place in a new, duplicate hash database. Maintain boolean info on which src'es it was detected in, as well as the file it maps to in the dest.
- If there is a new file in the source, leave it in the original database. When this scan is complete, there should only be new files in all source dir databases.
- At this point, the program will copy or dry run each of the unique files. New files will copy into the destination, according to division of filetype (video, image, etc). 
- If and only if files are copied, update the destination hash database with the new files.
- When the program finishes, it will output two text files, one for the total files in the new destination(s) and the total duplicates found. If save-databases is active, it will not delete any databases made.

## Other specs
- With a saved database, user should be able to query like SQL. Comprehensive querying is not required, but a basic sanity check should be able to be performed on source dirs, amount of data, etc.
- OUtput text files should include overall data at the top, including time, size of total duplicates, size added, etc
- CLI should also display active info of listed above