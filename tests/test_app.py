import io, json, os, tempfile, unittest, zipfile
from pathlib import Path
from unittest.mock import patch
os.environ['MEET_NOTES_DATA']=tempfile.mkdtemp(prefix='meetnotes-test-')
import app as m
from fastapi.testclient import TestClient

RAW={'text':'رشد 25 درصد بود. API درست است.', 'words':[
 {'text':'رشد','start':0,'end':1,'type':'word','speaker_id':'s0'},
 {'text':'25 درصد بود.','start':1,'end':3,'type':'word','speaker_id':'s0'},
 {'text':'API درست است.','start':4,'end':6,'type':'word','speaker_id':'s1'}]}
class FakeClient:
    calls=[]
    def __init__(self,*a,**kw): pass
    def __enter__(self): return self
    def __exit__(self,*a): pass
    def post(self,url,**kw):
        self.calls.append(url)
        if 'elevenlabs' in url:
            assert kw['data']['model_id']=='scribe_v2'
            assert kw['data']['diarize']=='true'
            return __import__('httpx').Response(200,json=RAW)
        rows=json.loads(kw['json']['messages'][1]['content'])['segments']
        return __import__('httpx').Response(200,json={'choices':[{'finish_reason':'stop','message':{'content':json.dumps({'segments':rows})}}],'usage':{'total_tokens':55}})

class AppTests(unittest.TestCase):
    def setUp(self):
        for f in m.DATA.iterdir():
            if f.is_file(): f.unlink()
        m.db().close();FakeClient.calls=[]
        self.client=TestClient(m.app)
        self.client.post('/api/settings',json={'provider':'direct','elevenlabs_key':'fake-el','deepseek_key':'fake-ds'})
    def upload(self):
        r=self.client.post('/api/jobs',files={'file':('meeting.wav',b'RIFFtest','audio/wav')},data={'title':'جلسه تست'})
        self.assertEqual(r.status_code,200);return r.json()['id']
    def test_full_flow_and_exports(self):
        jid=self.upload()
        with patch.object(m.httpx,'Client',FakeClient): m.process(m.get_job(jid))
        j=self.client.get('/api/jobs/'+jid).json()
        self.assertEqual(j['status'],'done');self.assertEqual(len(j['segments']),2)
        self.assertNotIn('raw',j)
        edits={str(s['id']):s['clean']+' ویرایش' for s in j['segments']}
        payload={'title':j['title'],'speakers':{k:'نام جدید' for k in j['speakers']},'edits':edits,'revision':0}
        self.assertEqual(self.client.put('/api/jobs/'+jid,json=payload).status_code,200)
        self.assertEqual(self.client.put('/api/jobs/'+jid,json=payload).status_code,409)
        original=self.client.get(f'/api/jobs/{jid}/export?version=original').content.decode('utf-8-sig')
        edited=self.client.get(f'/api/jobs/{jid}/export').content.decode('utf-8-sig')
        self.assertNotIn('ویرایش',original);self.assertIn('ویرایش',edited)
        word=self.client.get(f'/api/jobs/{jid}/export?format=docx')
        with zipfile.ZipFile(io.BytesIO(word.content)) as z:
            xml=z.read('word/document.xml').decode()
            self.assertIn('w:bidi',xml);self.assertIn('w:rtl',xml)
        self.assertEqual(self.client.get('/api/jobs/'+jid+'/audio').content,b'RIFFtest')
        self.assertEqual(self.client.get('/api/settings').json()['elevenlabs_ready'],True)
        self.assertNotIn('fake-el',self.client.get('/api/settings').text)
    def test_cleanup_retry_does_not_retranscribe(self):
        jid=self.upload();j=m.get_job(jid)
        with patch.object(m.httpx,'Client',FakeClient),patch.object(m,'clean_batch',side_effect=m.ProviderError('failed')):
            with self.assertRaises(m.ProviderError):m.process(j)
        j=m.get_job(jid);self.assertTrue(j['raw'])
        with patch.object(m.httpx,'Client',FakeClient):m.process(j)
        self.assertEqual(sum('elevenlabs' in x for x in FakeClient.calls),1)
        self.assertEqual(m.get_job(jid)['status'],'done')
    def test_protected_tokens_fallback(self):
        jid=self.upload();j=m.get_job(jid);j['raw']=RAW
        j['segments']=[{'id':0,'speaker':'s0','start':0,'end':3,'text':'API 25','original':'API 25','clean':None,'edited':None,'review':False}]
        with patch.object(m,'clean_batch',return_value=([{'id':0,'text':'API 26'}],{})):m.process(j)
        s=m.get_job(jid)['segments'][0];self.assertEqual(s['clean'],'API 25');self.assertTrue(s['review'])
    def test_invalid_upload_and_csrf(self):
        self.assertEqual(self.client.post('/api/jobs',files={'file':('x.exe',b'x')}).status_code,400)
        self.assertEqual(self.client.post('/api/jobs',files={'file':('x.wav',b'')}).status_code,400)
        self.assertEqual(self.client.post('/api/settings',headers={'origin':'https://evil.example'},json={}).status_code,403)
        self.assertEqual(self.client.get('/',headers={'host':'evil.example'}).status_code,403)
        self.assertEqual(self.client.get('/api/jobs/unknown').status_code,404)
    def test_retry_needs_explicit_confirmation(self):
        jid=self.upload();j=m.get_job(jid);j['status']='error';m.save(j)
        self.assertEqual(self.client.post(f'/api/jobs/{jid}/retry',json={}).status_code,409)
        self.assertEqual(self.client.post(f'/api/jobs/{jid}/retry',json={'confirm_retranscribe':True}).status_code,200)
    def test_restart_preserves_checkpoint(self):
        jid=self.upload()
        with TestClient(m.app) as c:
            self.assertEqual(c.get('/api/jobs/'+jid).json()['status'],'interrupted')
    def test_avalai_flow(self):
        self.client.post('/api/settings',json={'provider':'avalai','avalai_key':'fake-av'})
        jid=self.upload()
        class Aval(FakeClient):
            def post(inner,url,**kw):
                self.assertEqual(kw['headers']['Authorization'],'Bearer fake-av')
                if url.endswith('/audio/transcriptions'):
                    self.assertEqual(kw['data']['model'],'scribe_v2')
                    self.assertEqual(kw['data']['language'],'fa')
                    return __import__('httpx').Response(200,json={'text':'سلام API','words':[{'word':'سلام','start':1,'end':2,'speaker_id':'s0'},{'word':'API','start':3,'end':4,'speaker_id':'s1'}]})
                self.assertEqual(url,'https://api.avalai.ir/v1/chat/completions')
                self.assertEqual(kw['json']['model'],'deepseek-v4.1-flash')
                return super().post(url,**kw)
        with patch.object(m.httpx,'Client',Aval):m.process(m.get_job(jid))
        j=m.get_job(jid)
        self.assertEqual(j['status'],'done');self.assertEqual(j['segments'][1]['original'],'API')
        self.assertEqual(j['segments'][1]['start'],3)
        self.assertEqual(len(j['speakers']),2)
        self.assertNotIn('fake-av',self.client.get('/api/settings').text)
    def test_missing_speaker_and_time_warning(self):
        self.client.post('/api/settings',json={'provider':'avalai','avalai_key':'fake-av'})
        jid=self.upload()
        class TextOnly(FakeClient):
            def post(inner,url,**kw):
                if url.endswith('/audio/transcriptions'):return __import__('httpx').Response(200,json={'text':'سلام'})
                return super().post(url,**kw)
        with patch.object(m.httpx,'Client',TextOnly):m.process(m.get_job(jid))
        self.assertEqual(len(m.get_job(jid)['warnings']),2)
    def test_connection_does_not_transcribe(self):
        self.client.post('/api/settings',json={'provider':'avalai','avalai_key':'fake-av'})
        class Models(FakeClient):
            def get(inner,*a,**kw):
                return __import__('httpx').Response(200,json={'data':[{'id':'scribe_v2'},{'id':'deepseek-v4.1-flash'}]})
        with patch.object(m.httpx,'Client',Models):
            r=self.client.post('/api/settings/test')
        self.assertTrue(r.json()['scribe_available'])
    def test_bad_llm_shape_rejected(self):
        class Bad(FakeClient):
            def post(self,*a,**kw):
                return __import__('httpx').Response(200,json={'choices':[{'finish_reason':'stop','message':{'content':'{"segments":[]}'}}]})
        with patch.object(m.httpx,'Client',Bad):
            with self.assertRaises(m.ProviderError):m.clean_batch([{'id':1,'text':'سلام'}],{'deepseek_key':'x','deepseek_model':'deepseek-flash'})
if __name__=='__main__':unittest.main()
