<head><title> BankActv2027 project documentation. </title></head>
README - BankActv2027 project documentation.<br>
12/20/26. wmk.
<h3>Modification History.</h3>
<pre><code>
12/20/26.     wmk.    original; adapted from 2026 BankActivity repository.
</code></pre>
<h3 id="IX">Document Sections.</h3>
<pre><code><a href="#1.0">link</a> 1.0 Project Description.
</code></pre>
<!--============================================================================-->
<h3 id="1.0">1.0 Project Description.</h3>
Warning: Windows/Linux line ending incompatibilities create issues for .bash
execution of shells. To avoid these problems, when setting up .git for Linux
be sure to issue the 'git config --global core.autocrlf input' command to
correct the .sh line endings for .bash. When setting u .git for Windows be sure
to use the '.git config --global core.autocrlf true' command to correct the
line endings for .bash. The error message<br>
 "-bash: ./ListXs.sh: cannot execute: required file not found<br>
 is a side-effect of incorrect line endings in Linux when attempting to execute
 a shell. To correct the problem, simply use .git co to checkout the shell, then
 attempt to execute the shell again.

The BankActv2027 project tracks and maintains the macros for Module2 within
any BankActvity-2027.ods. The entire project is managed as a \*git\* repository to
allow version control on any modifications to the BankActivity-2027.ods macros.

This project uses the same folder structure as Calc libraries:
<pre><code>
BankActv2027
	src
	    Basic
	        Module2
	    Import
	    Procs-Dev
	    Projects-Geany
	        ArchivingBackups
	        EditBas
	    Release
</code></pre>
The BankActv2027 root folder contains the Module1.bas code extracted directly
from the BankActivity-2027.ods file. There is no "export" facility
within Calc to export the macro definitions from the .ods file, so the
Module1.bas code is "block-copied" from within the running Calc app by using
the Macros/Edit Macros dropdown.

The other folders are as follows:
<pre><code>
src - source code development and maintenance root
Basic - Basic macros parent folder
Import - folder for "transfer in" of code from the running Calc macros code
Procs-Dev - folder for common shells used by the BankActv2027 project
Projects-Geany - Geany projects within the BankActv2027 project
Release - folder for "transfer out" of code from the development source
</code></pre>

The BankActv2027 project is also maintained as a github.com-resident project.
There are two branches defined for BankActv2027; master and Lenovo. (A Windows
branch is intentionally left undefined, since Windows-based systems are not to
be trusted as repositories for accounting data.) Each branch is managed by
different computer systems associated with the branch name. The BankActv2027
code is meant to be universal among the systems using it, but the various
branches allow each system to develop features or fix bugs without affecting
the other systems. When a "commit" from one of the development systems is ready
for distribution, the \*master branch is updated on github. The other systems
may then "pull" from the github.com server to keep their "master" up-to-date.

The BankActv2027 project is incorporated a stand-alone repository. This allows
the Accounting project to be securely maintained on each system while sharing
common code with the other systems. It also allows the Accounting project
within each system to work on any accounting year, then exchange 'financial'
data using \*tar file archiving on flash drives. This avoids uploading any
financial data to the "cloud".

The src/Basic/Module1 folder contains all of the source code for the macros
defined within the BankActivity-2027.ods along with a "generated" Module1.bas
file. The Module1.bas file is created by block copying all of the code from
BankActivity-2027.ods/Module1 (.xba internal to .ods file) into the .bas file.
From there it is broken into individual .bas functions, subroutines and code
blocks using the following structure:
<pre><code>'// <macro-name>.bas
   macro body
'/**/
</code></pre>
The extracted files all include the <macro-name>.bas first line and all lines
up to, and including, the '/**/ line. This file structure allows the macro
source code to be replaced into the BankActivity-2027.ods/Module1 by editing
within Calc.
<br><a href="#IX">Index</a>
