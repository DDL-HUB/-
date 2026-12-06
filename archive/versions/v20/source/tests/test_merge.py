import unittest
try:
    from build_v20 import opinion_note
except ImportError:
    opinion_note=None

class OpinionNoteTests(unittest.TestCase):
    def setUp(self):self.assertTrue(callable(opinion_note),'真实舆情备注尚未实现')
    def test_title_and_media_come_from_the_same_opinion(self):
        event={'id':'E','mil_title':'军情标题','source_links':{'opinion':['o.txt']}}
        result=opinion_note(event,{'o.txt':'标题：真实舆情标题\n正文：据公开防务媒体报道，某平台在东海活动。'})
        self.assertIn('真实舆情标题',result)
        self.assertIn('公开防务媒体',result)
        self.assertNotIn('军情标题',result)
    def test_missing_opinion_not_replaced_with_military_title(self):
        result=opinion_note({'id':'E','mil_title':'军情标题','source_links':{'opinion':[]}}, {})
        self.assertNotIn('军情标题',result)
        self.assertIn('未确认',result)
    def test_conflicting_or_unlinked_documents_are_not_used(self):
        result=opinion_note({'id':'E','source_links':{'opinion':['good']}},
                            {'bad':'标题：错误来源\n正文：据甲媒体报道，活动。','good':'标题：正确来源\n正文：据乙媒体报道，活动。'})
        self.assertIn('正确来源',result)
        self.assertNotIn('错误来源',result)
