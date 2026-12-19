import os
from pathlib import Path
import sys
import unittest
import fitz
import numpy as np
sys.path.insert(0,str(Path(__file__).resolve().parents[1]))
from graphs import vectorize, polygons

class GraphsTest(unittest.TestCase):
    def test_ring_geometry_has_hole(self):
        image=np.zeros((80,80),dtype=bool)
        image[8:60,8:60]=True;image[20:40,20:40]=False
        rings=polygons(image)
        self.assertEqual(len(rings),2)
    
    def test_vector_replaces_drawing_not_hole(self):
        img=fitz.open();p=img.new_page(width=320,height=230)
        blue=(.12,.20,.63)
        p.draw_line((15,170),(303,170),color=blue,width=1)
        p.draw_line((155,12),(155,218),color=blue,width=1)
        p.draw_line((60,65),(122,110),color=blue,width=1.5)
        p.draw_circle((78,62),5,color=blue,width=1)
        raw=p.get_pixmap(matrix=fitz.Matrix(2,2),alpha=False).tobytes("png")
        d=fitz.open();pg=d.new_page(width=320,height=230)
        x=pg.insert_image(pg.rect,stream=raw)
        self.assertEqual(vectorize(d,blue,0),1)
        self.assertEqual(d.xref_get_key(x,"Subtype")[1],"/Form")
        self.assertEqual(len(pg.get_image_info()),0)
        self.assertGreaterEqual(len(pg.get_drawings()),2)
        pix=pg.get_pixmap()
        self.assertGreater(min(pix.pixel(78,62)),240)
        self.assertLess(min(pix.pixel(78,57)),210)
    
    def test_photographic_texture_left_alone(self):
        rng=np.random.default_rng(42)
        image=rng.integers(50,255,size=(180,240,3),dtype=np.uint8)
        pix=fitz.Pixmap(fitz.csRGB,240,180,image.tobytes(),False)
        d=fitz.open()
        pg=d.new_page(width=240,height=180)
        pg.insert_image(pg.rect,pixmap=pix)
        self.assertEqual(vectorize(d,(0,0,.4),1),0)
        self.assertEqual(len(pg.get_image_info()),1)
    
if __name__=="__main__":unittest.main()
