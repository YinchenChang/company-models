import re,html,sys
t=open(sys.argv[1]).read()
t=re.sub(r'<svg.*?</svg>','[圖]',t,flags=re.S); t=re.sub(r'<style.*?</style>|<script.*?</script>','',t,flags=re.S)
t=re.sub(r'<table.*?</table>','[表]',t,flags=re.S) if len(sys.argv)<3 else re.sub(r'</t[dh]>',' | ',re.sub(r'</tr>','\n',t))
t=re.sub(r'</(p|h1|h2|h3|li|div|summary|details)>','\n',t); t=re.sub(r'<[^>]+>','',t); t=re.sub(r'\n\s*\n+','\n',t)
print(html.unescape(t))
