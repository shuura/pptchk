"""Canonical loan-character glosses. Only change explicit entries, never infer a gloss."""
import re

HAN=r'[\u3400-\u9fff]'
Q=r"""[“”‘’「」『』"']"""
ENTRY=re.compile(rf'(?<![\w])(?P<head>{HAN})[ \t]*(?:(?:[：:][ \t]*)?[（(][ \t]*|[：:][ \t]*)'
                 rf'(?P<verb>[同通])[ \t]*(?P<opening>{Q})?[ \t]*(?P<word>{HAN})[ \t]*(?P<closing>{Q})?[ \t]*(?(closing)[,，、：:]?|[,，、：:])[ \t]*'
                 rf'(?P<meaning>[^。．.；;（）()\r\n\v]+?)(?=[。．.；;（）)\r\n\v]|$|\s+{HAN}[：:（(])'
                 r'(?P<end>[。．.]?)[ \t]*(?P<close>[）)]?)(?P<outside>(?(close)[。．.]?|))')

def normalize(text,summary):
    def fix(m):
        meaning=m['meaning'].strip()
        if not meaning or (m.end()<len(text) and text[m.end()] in '（('):return m[0]
        # Do not consume whitespace separating neighbouring entries.
        tail=m[0][len(m[0].rstrip()):]
        h,w=m['head'],m['word']
        return (f'{h}（同“{w}”，{meaning}。）' if summary else f'{h}：同“{w}”，{meaning}。')+tail
    return ENTRY.sub(fix,text)

def summary_pages(data):
    titles={'总结','课堂总结','课堂小结','小结','课文总结','学习小结','本课总结','总结回顾','本课小结','课文小结','总结与收获','文言知识','知识小结','知识总结'}
    return {b['slide'] for b in data if any(q['text'].strip() in titles for q in b['paragraphs'])}
