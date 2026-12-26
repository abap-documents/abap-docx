import unittest
from controls import W,V,transform
class Controls(unittest.TestCase):
 def test_types(self):
    for control,value,match in [
      ('<w:text/>','A & B','A &amp; B'),
      ('<w:date w:fullDate=""/>','2027-01-04','2027-01-04T00:00:00Z'),
      ('<v:checkbox><v:checked v:val="0"/></v:checkbox>',True,'v:val="1"'),
      ('<w:dropDownList><w:listItem w:value="1" w:displayText="Yes"/></w:dropDownList>','1','Yes')]:
        xml=f'<w:sdt xmlns:w="{W}" xmlns:v="{V}"><w:sdtPr><w:tag w:val="K"/>{control}</w:sdtPr><w:sdtContent><w:r><w:t>Replace</w:t></w:r></w:sdtContent></w:sdt>'.encode()
        out,log=transform(xml,{'K':value},'doc')
        self.assertIn(match,out.decode())
        self.assertTrue(log[0]['changed'])
        self.assertEqual(transform(xml,{},'doc')[0],xml)
    blank=transform(xml.replace(b'<w:dropDownList>',b'<w:text/><w:ignored>').replace(b'</w:dropDownList>',b'</w:ignored>'),{'K':'Dear '},'doc')[0]
    self.assertIn('<w:t xml:space="preserve">Dear </w:t>',blank.decode())
    with self.assertRaises(ValueError):transform(xml,{'K':'unknown'},'doc')
