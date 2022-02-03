# File formats, Techniques and Tools

This table shows the various techniques that can be used in malicious
documents to trigger code execution, and the file formats in which they
can be embedded. The last row suggests tools that can detect and analyse
each technique.

This is work in progress, not all combinations have been thoroughly
tested.

<table>
<thead>
<tr class="header">
<th><strong>File Format / Technique</strong></th>
<th><strong>VBA Macros</strong></th>
<th><strong>Excel 4 / XLM Macros</strong></th>
<th><strong>DDE</strong></th>
<th><p><strong>OLE Objects</strong></p>
<p>(ex : CVE-2017-11882, CVE-2018-0802, CVE-2017-0199)</p></th>
<th><strong>Package OLE Objects</strong></th>
<th><p><strong>Remote Template</strong></p>
<p>(<a href="https://attack.mitre.org/techniques/T1221/">T1221</a>)</p></th>
<th><strong>Remote OLE object</strong></th>
<th><strong>customUI (remote macro)</strong></th>
</tr>
</thead>
<tbody>
<tr class="odd">
<td>Word 97-2003 (DOC)</td>
<td>X</td>
<td></td>
<td>X</td>
<td>X</td>
<td>X</td>
<td>X</td>
<td>X</td>
<td></td>
</tr>
<tr class="even">
<td>Word 2007+ (DOCX)</td>
<td></td>
<td></td>
<td>X</td>
<td>X</td>
<td>X</td>
<td>X</td>
<td>X</td>
<td>X</td>
</tr>
<tr class="odd">
<td>Word 2007+ macro-enabled (DOCM)</td>
<td>X</td>
<td></td>
<td>X</td>
<td>X</td>
<td>X</td>
<td>X</td>
<td>X</td>
<td>X</td>
</tr>
<tr class="even">
<td>Excel 97-2003 (XLS)</td>
<td>X</td>
<td>X</td>
<td>X</td>
<td>X</td>
<td>X</td>
<td></td>
<td>X</td>
<td></td>
</tr>
<tr class="odd">
<td>Excel 2007+ (XLSX)</td>
<td></td>
<td></td>
<td>X</td>
<td>X</td>
<td>X</td>
<td></td>
<td>X</td>
<td>X</td>
</tr>
<tr class="even">
<td>Excel 2007+ macro-enabled (XLSM)</td>
<td>X</td>
<td>X</td>
<td>X</td>
<td>X</td>
<td>X</td>
<td></td>
<td>X</td>
<td>X</td>
</tr>
<tr class="odd">
<td><p>Excel 2007+ Binary</p>
<p>(XLSB)</p></td>
<td>X</td>
<td>X</td>
<td>X</td>
<td>X</td>
<td>X</td>
<td></td>
<td>X</td>
<td>X</td>
</tr>
<tr class="even">
<td>PowerPoint 97-2003 (PPT)</td>
<td>X</td>
<td></td>
<td></td>
<td>X</td>
<td>X</td>
<td></td>
<td>X</td>
<td></td>
</tr>
<tr class="odd">
<td>PowerPoint 2007+ (PPTX)</td>
<td></td>
<td></td>
<td></td>
<td>X</td>
<td>X</td>
<td></td>
<td>X</td>
<td>X</td>
</tr>
<tr class="even">
<td>PowerPoint 2007+ macro-enabled (PPTM)</td>
<td>X</td>
<td></td>
<td></td>
<td>X</td>
<td>X</td>
<td></td>
<td>X</td>
<td>X</td>
</tr>
<tr class="odd">
<td>RTF</td>
<td></td>
<td></td>
<td>X</td>
<td>X</td>
<td>X</td>
<td>X</td>
<td>X</td>
<td></td>
</tr>
<tr class="even">
<td>CSV</td>
<td></td>
<td></td>
<td>X</td>
<td></td>
<td></td>
<td></td>
<td></td>
<td></td>
</tr>
<tr class="odd">
<td>SLK</td>
<td></td>
<td>X</td>
<td>X</td>
<td></td>
<td></td>
<td></td>
<td></td>
<td></td>
</tr>
<tr class="even">
<td>MHT</td>
<td>X</td>
<td></td>
<td>?</td>
<td>X</td>
<td>X</td>
<td>?</td>
<td>?</td>
<td></td>
</tr>
<tr class="odd">
<td>Word 2003 XML</td>
<td>X</td>
<td></td>
<td>X</td>
<td>X</td>
<td>X</td>
<td>?</td>
<td>?</td>
<td></td>
</tr>
<tr class="even">
<td>Word 2016 XML</td>
<td>X</td>
<td></td>
<td>X</td>
<td>X</td>
<td>X</td>
<td>?</td>
<td>?</td>
<td>?</td>
</tr>
<tr class="odd">
<td>Publisher (PUB)</td>
<td>X</td>
<td></td>
<td>?</td>
<td>?</td>
<td>?</td>
<td></td>
<td></td>
<td></td>
</tr>
<tr class="even">
<td>Visio (VSDX)</td>
<td>X</td>
<td></td>
<td>?</td>
<td>?</td>
<td>?</td>
<td></td>
<td></td>
<td></td>
</tr>
<tr class="odd">
<td><strong>Tools</strong></td>
<td><p><a href="https://github.com/decalage2/oletools/wiki/olevba">olevba</a></p>
<p><a href="https://github.com/decalage2/oletools/wiki/mraptor">mraptor</a></p>
<p><a href="https://github.com/decalage2/ViperMonkey">ViperMonkey</a></p>
<p><a href="https://blog.didierstevens.com/programs/oledump-py/">oledump</a></p></td>
<td><p><a href="https://github.com/decalage2/oletools/wiki/olevba">olevba</a></p>
<p><a href="https://blog.didierstevens.com/programs/oledump-py/">oledump</a></p>
<p><a href="https://github.com/DissectMalware/XLMMacroDeobfuscator">XLMMacro Deobfuscator</a></p></td>
<td><a href="https://github.com/decalage2/oletools/wiki/msodde">msodde</a></td>
<td><p><a href="https://github.com/decalage2/oletools/wiki/oleobj">oleobj</a></p>
<p><a href="https://github.com/decalage2/oletools/wiki/rtfobj">rtfobj</a></p></td>
<td><p><a href="https://github.com/decalage2/oletools/wiki/oleobj">oleobj</a></p>
<p><a href="https://github.com/decalage2/oletools/wiki/rtfobj">rtfobj</a></p></td>
<td><a href="https://github.com/decalage2/oletools/wiki/oleobj">oleobj</a></td>
<td><a href="https://github.com/decalage2/oletools/wiki/oleobj">oleobj</a></td>
<td><a href="https://github.com/decalage2/oletools/wiki/oleobj">oleobj</a></td>
</tr>
</tbody>
</table>
