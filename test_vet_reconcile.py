from vet_reconcile import compare, MATCH, ONLY, DUP, WAIT, REVIEW, stage
from unittest import TestCase

class ReconcileTests(TestCase):
    def setUp(self):
        self.a={'ID':1,'כותרת':'First article','DOI':'https://doi.org/10.5334/uproc.143'}
        self.z={'title':'First article','DOI':'10.5334/UPROC.143'}
    def run_check(self,**kwargs):
        return compare(**dict(dict(master=[self.a],catalog={'ABCDEFGH':self.z},links=[],queue=[]),**kwargs))
    def test_doi(self):
        a,b,c,d=self.run_check()
        self.assertEqual((a[0]['מצב'],c['1'][1],d),(MATCH,'ABCDEFGH',{}))
    def test_conflict(self):
        self.a['DOI']='10.1234/different'
        self.assertEqual(self.run_check()[0][0]['מצב'],REVIEW)
    def test_duplicate(self):
        a,b,c,d=self.run_check(catalog={'A':self.z,'B':self.z})
        self.assertEqual((a[0]['מצב'],b[1]['מצב'],c,d),(REVIEW,DUP,{},{}))
    def test_sample(self):
        self.a['ציטוט_APA7']='Author, A. & Researcher, B.'
        self.assertEqual(self.run_check()[0][0]['מצב'],REVIEW)
    def test_queue(self):
        self.a.update({'כותרת':'Other','DOI':''})
        a,b,c,d=self.run_check(queue=[{'הערה':stage('ABCDEFGH',self.z)[-1]}])
        self.assertEqual((a[0]['מצב'],b[0]['מצב'],d),(ONLY,WAIT,{}))
    def test_manual(self):
        self.z={'title':'file.pdf'}
        a,b,c,d=self.run_check(links=[{'ID':'1','כותרת':'First article','zotero_key':'ABCDEFGH'}])
        self.assertEqual((a[0]['מצב'],c,d),(MATCH,{},{}))
    def test_stale(self):
        a,b,c,d=self.run_check(links=[{'ID':1,'כותרת':'Changed','zotero_key':'BAD'}])
        self.assertEqual((a[0]['מצב'],c),(REVIEW,{}))
    def test_many(self):
        a,b,c,d=self.run_check(catalog={str(i):{'title':str(i)} for i in range(110)})
        self.assertEqual(len(d),110)
    def test_batch(self):
        from vet_reconcile import batch
        m={'1':{'כותרת':'Example','DOI':''}}
        z={'X':self.z}
        self.assertEqual(batch('1 X',m,z,[])['1'][1],'X')
        for invalid in ['1 X\n1 X','1 Y','1 X X','2 X']:
            with self.assertRaises(ValueError):
                batch(invalid,m,z,[])
    def test_copies(self):
        a,b,c,d=self.run_check(catalog={'A':{'title':'test.pdf'},'B':{'title':'test (1).pdf'}})
        self.assertEqual([x['מצב'] for x in b],[DUP,DUP])
