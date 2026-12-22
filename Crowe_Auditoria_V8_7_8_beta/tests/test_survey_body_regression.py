import ast, datetime, html, json, re, unittest
from pathlib import Path
from urllib.parse import urlsplit, parse_qs
from content_security import valid_forms_url

ROOT=Path(__file__).resolve().parents[1]
class SurveyBodyRegression(unittest.TestCase):
 def test_all_bodies_and_core_registration(self):
  app=ast.parse((ROOT/'app.py').read_text()); survey=ast.parse((ROOT/'surveys.py').read_text())
  ns=dict(datetime=datetime,html=html,re=re,urlsplit=urlsplit,parse_qs=parse_qs,MONTHS='enero febrero marzo abril mayo junio julio agosto septiembre octubre noviembre diciembre'.split(),TEMPLATES=json.loads((ROOT/'survey_templates.json').read_text()))
  ns['valid_link']=valid_forms_url
  for tree,names in [(app,{'longdate'}),(survey,{'render_survey_body'})]:
   exec(compile(ast.Module(body=[n for n in tree.body if isinstance(n,ast.FunctionDef) and n.name in names],type_ignores=[]),'<test>','exec'),ns)
  registration=next(n for n in app.body if isinstance(n,ast.Assign) and any(isinstance(t,ast.Name) and t.id=='survey_reminders' for t in n.targets))
  self.assertIn('longdate',[n.value for n in ast.walk(registration) if isinstance(n,ast.Constant)])
  for kind in ns['TEMPLATES']['bodies']:
   keys=['501','5440'] if kind=='TEC' else [kind]
   links={k:'https://forms.office.com/r/Test'+k for k in keys}
   body=ns['render_survey_body'](kind,ns['longdate']('31/12/2026'),links)
   self.assertIn('31 de diciembre de 2026',body)
   self.assertEqual(body.count('<a href='),len(keys))
   for link in links.values():self.assertIn(link,body)
   with self.assertRaises(ValueError):ns['render_survey_body'](kind,'fecha',{})
  send=next(n for n in ast.walk(survey) if isinstance(n,ast.FunctionDef) and n.name=='send_one')
  calls={n.func.id:n.lineno for n in ast.walk(send) if isinstance(n,ast.Call) and isinstance(n.func,ast.Name)}
  display=next(n.lineno for n in ast.walk(send) if isinstance(n,ast.Call) and isinstance(n.func,ast.Attribute) and n.func.attr=='Display')
  self.assertLess(calls['render_survey_body'],display)
if __name__=='__main__':unittest.main()
