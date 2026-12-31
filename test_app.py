from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch
import app

class StorageTest(TestCase):
    def test_keyword_and_dates(self):
        with TemporaryDirectory() as folder, patch.object(app,'out',Path(folder)/'test.xlsx'):
            row=[None,'000001','예시',None,None,None,10,None,None,'기록']
            app.save('2026-01-01',[row])
            app.save('2026-01-01',[row])
            app.save('2026-01-02',[row])
            app.update_keyword('000001','예시','로봇, 의료기기')
            app.update_keyword(keyword='미할당')
            state=app.state()
            self.assertEqual(len(state['records']),2)
            self.assertIn('미할당',state['keywords'])
            self.assertTrue(all(r[1]=='로봇, 의료기기' for r in state['records']))
            self.assertEqual(app.parse(app.out.read_bytes())[0][9],'기록')
