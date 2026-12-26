import io
import httpx
import tempfile
import unittest
from pathlib import Path
from openpyxl import load_workbook
from app import Catalog, Bot, make_query, parse_osm, website

FIXTURE={"elements":[
 {"type":"node","id":1,"tags":{"name":"Тестовая мебель","shop":"furniture","website":"https://example.com/","contact:email":"private@example.com","contact:telegram":"@private_user","addr:street":"Тестовая","addr:housenumber":"1"}},
 {"type":"way","id":2,"tags":{"name":"Тестовая мебель","website":"https://www.example.com/"}},
 {"type":"node","id":3,"tags":{"name":"=HYPERLINK(1)","office":"accountant"}},
 {"type":"node","id":4,"tags":{"name":"Закрыто","closed":"yes"}},
 {"type":"node","id":5,"tags":{"name":"Соцсеть","website":"https://t.me/random"}},
]}
TOKEN="123456789:aaaaaaaaaaaaaaaaaaaaaaaaaaaa"
class Response:
 def __init__(self,payload):
  self.payload=payload
  self.is_success=True
 def json(self):return self.payload
 def raise_for_status(self):pass
class FakeSession:
 def __init__(self):self.calls=[]
 def post(self,url,**kw):
  self.calls.append((url,kw))
  if "overpass" in url:return Response(FIXTURE)
  return Response({"ok":True,"result":[]})
class Tests(unittest.TestCase):
 def setUp(self):
  self.tmp=tempfile.TemporaryDirectory()
  self.db=Catalog(Path(self.tmp.name)/"db.sqlite")
  self.fake=FakeSession()
 def tearDown(self):
  self.db.db.close();self.tmp.cleanup()
 def seed(self):
  return self.db.upsert(parse_osm(FIXTURE,"Кухни"))
 def test_query_city_and_niche(self):
  label,q=make_query("кухни")
  self.assertIn("BY-HM",q)
  self.assertIn('["shop"="kitchen"]',q)
  self.assertIn('out tags 1500',q)
 def test_injection(self):
  _,q=make_query('";out;[]')
  self.assertNotIn('";out;',q)
 def test_website(self):
  self.assertEqual(website("javascript:foo"),"")
  self.assertEqual(website("https://t.me/test"),"")
  self.assertEqual(website("https://user:password@evil.com/"),"")
  self.assertEqual(website("example.com/?foo=x"),"https://example.com/")
 def test_parse_no_harvesting(self):
  rows=parse_osm(FIXTURE,"Мебель")
  self.assertEqual(len(rows),4)
  self.assertNotIn("private@example.com",str(rows))
  self.assertNotIn("@private_user",str(rows))
  self.assertEqual(rows[-1]["website"],"")
 def test_dedupe(self):
  self.assertEqual(self.seed(),3)
  self.assertEqual(self.seed(),0)
  self.assertEqual(self.db.stats()["total"],3)
 def test_export_safe_cells(self):
  self.seed()
  book=load_workbook(io.BytesIO(self.db.export()))
  self.assertEqual(book["Компании Минска"].max_row,4)
  vals=[c for row in book["Компании Минска"] for c in row if c.value=="=HYPERLINK(1)"]
  self.assertEqual(vals[0].data_type,"s")
  self.assertIn("OpenStreetMap",book["Источники"]["B2"].value)
 def test_search_cache(self):
  self.assertEqual(self.db.search("кухни","https://overpass.example",self.fake),(4,3,False))
  self.assertEqual(self.db.search("кухни","https://overpass.example",self.fake),(4,0,True))
  self.assertEqual(len(self.fake.calls),1)
  with self.assertRaises(ValueError):
   self.db.search("юристы","https://overpass.example",self.fake)
 def test_http_status_and_retry_after(self):
  class Server:
   def post(self,url,**kw):
    return httpx.Response(429,headers={"Retry-After":"500"},request=httpx.Request("POST",url))
  with self.assertRaisesRegex(ValueError,"HTTP 429"):
   self.db.search("кухни","https://overpass.example",Server())
  self.assertIn("500 сек",self.db.diagnostics())
  with self.assertRaisesRegex(ValueError,"паузе"):
   self.db.search("юристы","https://overpass.example",self.fake)
  self.assertEqual(self.fake.calls,[])
 def test_overload_status(self):
  class Server:
   def post(self,url,**kw):
    return httpx.Response(504,request=httpx.Request("POST",url))
  with self.assertRaisesRegex(ValueError,"HTTP 504"):
   self.db.search("кухни","https://overpass.example",Server())
  self.assertIn("HTTP 504",self.db.diagnostics())
 def test_timeout_and_redaction(self):
  class Server:
   def post(self,url,**kw):
    raise httpx.ReadTimeout("sensitive test string")
  with self.assertRaisesRegex(ValueError,"время ожидания"):
   self.db.search("кухни","https://overpass.example",Server())
  self.assertNotIn("sensitive test string",self.db.diagnostics())
 def test_diagnostics_owner_only(self):
  bot=Bot(self.db,TOKEN,123,"https://overpass.example",self.fake)
  bot.handle({"message":{"chat":{"id":123,"type":"private"},"from":{"id":123},"text":"/diagnostics"}})
  self.assertIn("v1.1",self.fake.calls[-1][1]["json"]["text"])
 def test_partial_source(self):
  with self.assertRaises(RuntimeError):parse_osm({"remark":"timeout","elements":[]},"x")
 def test_contacts_require_evidence(self):
  self.seed()
  with self.assertRaises(ValueError):self.db.contact(1,"email","office@example.com","")
  with self.assertRaises(ValueError):self.db.draft(1)
  self.db.contact(1,"email","office@example.com","Запрос на расчёт от представителя компании")
  self.db.contact(1,"telegram","@company_example","Представитель разрешил отправить расчёт в Telegram")
  self.assertEqual(self.db.stats()["contacts"],2)
  self.assertIn("Суперзаправка",self.db.draft(1))
  self.assertTrue(self.db.block(1))
  self.assertEqual(self.db.stats()["contacts"],0)
  with self.assertRaises(ValueError):self.db.draft(1)
  with self.assertRaises(ValueError):self.db.contact(1,"email","office@example.com","Запрос на расчёт от представителя компании")
 def test_bot_authorization(self):
  bot=Bot(self.db,TOKEN,123,"https://overpass.example",self.fake)
  bot.handle({"message":{"chat":{"id":999,"type":"private"},"from":{"id":999},"text":"/start"}})
  bot.handle({"message":{"chat":{"id":123,"type":"group"},"from":{"id":123},"text":"/start"}})
  self.assertEqual(self.fake.calls,[])
  bot.handle({"message":{"chat":{"id":123,"type":"private"},"from":{"id":123},"text":"/start"}})
  self.assertEqual(self.fake.calls[-1][1]["json"]["chat_id"],123)
 def test_bot_search_and_export(self):
  bot=Bot(self.db,TOKEN,123,"https://overpass.example",self.fake)
  def handle(t):bot.handle({"message":{"chat":{"id":123,"type":"private"},"from":{"id":123},"text":t}})
  handle("🔎 Поиск")
  handle("кухни")
  self.assertEqual(self.db.stats()["total"],3)
  handle("📥 Excel")
  call=self.fake.calls[-1]
  self.assertTrue(call[0].endswith("sendDocument"))
  self.assertEqual(call[1]["data"]["chat_id"],123)
  self.assertTrue(call[1]["files"]["document"][1].startswith(b"PK"))
if __name__=="__main__": unittest.main()
