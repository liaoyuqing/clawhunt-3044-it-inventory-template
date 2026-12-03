import xml.etree.ElementTree as ET
p = 'deliverables/data-flow-template.drawio'
t = ET.parse(p)
r = t.getroot()
print('root', r.tag, r.attrib.get('host'))
cells = r.findall('.//mxCell')
print('cells', len(cells))
verts = [c for c in cells if c.get('vertex') == '1']
edges = [c for c in cells if c.get('edge') == '1']
print('vertices', len(verts), 'edges', len(edges))
ids = [c.get('id') for c in cells]
print('duplicate_ids', len(ids) - len(set(ids)))
missing = [e.get('id') for e in edges if e.get('source') not in ids or e.get('target') not in ids]
print('dangling_edges', missing)
print('edge_labels', [ (e.get('id'), e.get('value')) for e in edges ])