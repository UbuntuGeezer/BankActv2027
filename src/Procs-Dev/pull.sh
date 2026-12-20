#!/bin/bash
# pull.sh - Pull latest data from subsystem clone.
#	8/31/22.	wmk.
#
# Usage. bash  pull.sh
#
# Entry. *hostbase = host system base path (this system)
#		 $u_drive = removable media base path
#		 $subsys = subsystem name (e.g. Accounting)
#		 user current *PWD is *hostbase/*subsys
#		 $u_drive/$subsys contains cloned file system
#
# Exit.	 *hostbase/$subsystem data files updated from cloned file system
#
# Modification History.
# ---------------------
# 8/31/22.	wmk.	original code.
#
# Notes. pull creates temp clone.tar from removable media cloned subsystem
# containing only data files, (exclude Procs-Dev, Projects-Geany *.tar, log*, *.sh)
cd $u_drive/$subsys
echo "  creating temporary retrieval archive..."
tar --create --file $TEMP_PATH/clone.tar \
    --exclude "Procs-Dev*" --exclude "Projects-Geany*" \
    --exclude "*.tar" --exclude "log*" \
	--exclude "include* \
	--exclude "*.sh" \
    *
# now reload newer files from cloned archive.
echo "  reloading newer files from cloned archive..."
cd $hostbase/$subsys
echo $PWD
#exit 0
tar --extract --file $TEMP_PATH/clone.tar
echo "  pull complete."
# end pull.sh
