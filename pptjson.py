#!/usr/bin/env python3
import argparse
import json
import os
import random
import string
import sys

import cairosvg
import cv2
import pptx
import yaml
from PIL import Image
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_AUTO_SIZE, MSO_VERTICAL_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

# add
from pptx.enum.lang import MSO_LANGUAGE_ID
from lxml import etree
from pptx.oxml.xmlchemy import OxmlElement

SHRINK_NONE = MSO_AUTO_SIZE.NONE
SHRINK_TEXT = MSO_AUTO_SIZE.SHAPE_TO_FIT_TEXT
SHRINK_SHAPE = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE

ALIGN_V_TOP = MSO_VERTICAL_ANCHOR.TOP
ALIGN_V_MIDDLE = MSO_VERTICAL_ANCHOR.MIDDLE
ALIGN_V_BOTTOM = MSO_VERTICAL_ANCHOR.BOTTOM
ALIGN_V_MIXED = MSO_VERTICAL_ANCHOR.MIXED

MSO_VERTICAL_ANCHOR.MIDDLE

ALIGN_H_CENTER = PP_ALIGN.CENTER
ALIGN_H_LEFT = PP_ALIGN.LEFT
ALIGN_H_RIGHT = PP_ALIGN.RIGHT
ALIGN_H_JUSTIFY = PP_ALIGN.JUSTIFY_LOW
# ALIGN_H_JUSTIFY = PP_ALIGN.JUSTIFY
ALIGN_H_DISTRIBUTE = PP_ALIGN.DISTRIBUTE
ALIGN_H_THAI_DISTRIBUTE = PP_ALIGN.THAI_DISTRIBUTE
ALIGN_H_MIXED = PP_ALIGN.MIXED

BLUE_DARK1 = RGBColor(30, 4, 91)
BLUE_DARK2 = RGBColor(0, 32, 96)
RED = RGBColor(255, 0, 0)
GREEN = RGBColor(0, 135, 0)
BLACK = RGBColor(0, 0, 0)
WHITE = RGBColor(255, 255, 255)

IMG_BUTTOM = "IMG_BUTTOM"
IMG_BESIDE = "IMG_RIGHT"


def generate_random_string(length=6):
    letters = string.ascii_lowercase
    return "".join(random.choice(letters) for _ in range(length))


def get_image_dpi(image_path):
    try:
        with Image.open(image_path) as img:
            dpi = img.info.get("dpi")
            print("image_path", image_path, "DPI: ", dpi)
            if dpi:
                return dpi
            else:
                return None
    except Exception:
        return None


def get_img_width(image_path, image_position):
    if not image_path:
        # print(f"image_path={image_path}", file=sys.stderr)
        return Inches(0), image_path
    if not os.path.isfile(image_path):
        print(f"File {image_path} does not found", file=sys.stderr)
        return Inches(0), image_path

    if image_position is None:
        image_position == IMG_BUTTOM

    if image_path.lower().endswith(".svg"):
        rand_name = generate_random_string(6)
        output_path = f"./build/{rand_name}.png"
        cairosvg.svg2png(url=image_path, write_to=output_path)
        image_path = output_path

    image_np = cv2.imread(image_path)

    image_width, image_height = 0, 0
    try:
        image_height, image_width, _ = image_np.shape
    except AttributeError as e:
        print("image_path=", image_path, "\n", e)
        return Inches(0), image_path

    # PIL way
    # image = Image.open(image_path)
    # image_width, image_height = image.size

    xy = get_image_dpi(image_path)
    if xy is not None:
        dpi_x, dpi_y = xy[0], xy[1]
    else:
        dpi_x, dpi_y = 100, 100
    image_width_inches = image_width / dpi_x
    image_height_inches = image_height / dpi_y

    width = Inches(4) * image_width_inches / image_height_inches
    if image_position == IMG_BESIDE:
        if width > Inches(5):
            width = Inches(5)
    else:
        if width > Inches(14):
            width = Inches(14)

    return width, image_path


# Standalone functions for text element manipulation
def set_text(shape, text):
    shape.text = text
    return shape


def set_width(shape, inches):
    shape.width = inches
    return shape


def set_height(shape, inches):
    shape.height = inches
    return shape


def set_X(shape, inches):
    shape.top = inches
    return shape


def set_Y(shape, inches):
    shape.left = inches
    return shape


def set_color(shape, rgb):
    for paragraph in shape.text_frame.paragraphs:
        for run in paragraph.runs:
            font = run.font
            font.color.rgb = rgb
    return shape


def set_upper(shape):
    shape.text = shape.text.upper()
    return shape


def set_bold(shape):
    for paragraph in shape.text_frame.paragraphs:
        paragraph.font.bold = True
    return shape


def set_font_size(shape, points):
    for paragraph in shape.text_frame.paragraphs:
        for run in paragraph.runs:
            font = run.font
            font.size = Pt(points)
    return shape


def set_font_name(shape, name):
    for paragraph in shape.text_frame.paragraphs:
        for run in paragraph.runs:
            font = run.font
            font.name = name
            font.language_id = LANG  # MSO_LANGUAGE_ID.ARABIC
    return shape


def set_align_H(shape, alignment):
    for paragraph in shape.text_frame.paragraphs:
        paragraph.alignment = alignment
        paragraph.level = LEVEL
    return shape


def set_align_V(shape, anchor):
    shape.text_frame.vertical_anchor = anchor
    return shape


def set_shrink(shape, auto_size):
    for paragraph in shape.text_frame.paragraphs:
        paragraph.auto_size = auto_size
    return shape


def add_paragraph_to_shape(shape, text="", color=None, font_size=None, font_name=None):
    paragraph = shape.text_frame.add_paragraph()

    # paragraph.alignment = ALIGN_H_JUSTIFY
    paragraph.level = LEVEL
    paragraph.alignment = ALIGN

    run = paragraph.add_run()
    run.text = text
    run.level = LEVEL

    if color:
        run.font.color.rgb = color
    if font_size:
        run.font.size = Pt(font_size)
    if font_name:
        run.font.name = font_name
    return paragraph


def create_slide(pres):
    """Create a new slide and return a dict with shape references."""
    pres.slide_width = Inches(16)
    pres.slide_height = Inches(9)

    slide = pres.slides.add_slide(pres.slide_layouts[0])

    return {
        "presentation": pres,
        "slide": slide,
        "title_shape": slide.shapes.title,
        "subtitle_shape": slide.placeholders[1],
        "subtitle_shape_2": slide.placeholders[5],
        "page_shape_3": slide.placeholders[6],
        "paragraph_shape": slide.placeholders[2],
        "paragraph_shape_2": slide.placeholders[3],
        "paragraph_shape_3": slide.placeholders[4],
        "shapes": slide.shapes,
    }


def add_image_to_slide(slide_dict, image_path=None, image_position=None, left=None, top=None):
    """Add an image to the slide."""
    if image_path is None or image_path == "":
        print(f"image_path={image_path}", file=sys.stderr)
        return slide_dict
    if not os.path.isfile(image_path):
        print(f"File {image_path} does not found", file=sys.stderr)
        return slide_dict

    height = Inches(4)
    width, image_path = get_img_width(image_path, image_position)

    if image_position == IMG_BESIDE:
        slide_dict["shapes"].add_picture(image_path, left=left, top=top, width=width)
    else:
        slide_dict["shapes"].add_picture(image_path, left=left, top=top, width=width, height=height)
    return slide_dict


def save_presentation(pres, path):
    """Save the presentation to the given path."""
    if pres is not None:
        pres.save(path)
    else:
        exit("Presentation not saved")


def Presentation(path):
    return pptx.Presentation(path)


def remove_first_slide(presentation):
    xml_slides = presentation.slides._sldIdLst
    slides = list(xml_slides)
    xml_slides.remove(slides[0])


def load_slides_from_json(json_file_path):
    with open(json_file_path, "r") as f:
        slides_data = json.load(f)

    for slide_data in slides_data:
        add_slide_from_data(slide_data)


def load_slides_from_yaml(yaml_file_path):
    with open(yaml_file_path, "r") as f:
        slides_data = yaml.safe_load(f)

    for slide_data in slides_data:
        add_slide_from_data(slide_data)


def add_slide_from_data(slide_data):
    slide_dict = create_slide(presentation)

    title = slide_data.get("title", "")
    subtitle_1 = slide_data.get("subtitle_1", "")
    subtitle_2 = slide_data.get("subtitle_2", "")
    slide_data.get("page", "")
    paragraphs_1 = slide_data.get("paragraphs_1", [])
    paragraphs_2 = slide_data.get("paragraphs_2", [])
    paragraphs_3 = slide_data.get("paragraphs_3", [])
    image = slide_data.get("image_path", "")
    image_position = slide_data.get("image_position", IMG_BUTTOM)

    img_width, _ = get_img_width(image, image_position)

    if image_position == IMG_BESIDE:
        par_width = int(Inches(15) - img_width - Inches(0.50))

        if par_width < 0:
            print("img_width is bigger")
            par_width = 0
        print(f"IMG_BESIDE: 15 Inches({Inches(15)}) - img_width({img_width}) \tpar_width: {par_width}")

        if ARABIC:
            TEXT_START = int(img_width + Inches(0.5))
            IMG_START = Inches(0.25)
            IMG_TOP = Inches(3)
        else:
            TEXT_START = Inches(1)
            IMG_START = Inches(16) - img_width - Inches(0.25)
            IMG_TOP = Inches(3)
    else:
        par_width = Inches(14.5)
        TEXT_START = Inches(1)
        IMG_START = (Inches(16) - img_width) // 2
        IMG_TOP = Inches(4.3)

    if title:
        title_shape = slide_dict["title_shape"]
        set_text(title_shape, title)
        set_X(title_shape, Inches(0.5))
        set_Y(title_shape, Inches(0.5))
        set_width(title_shape, Inches(15))
        set_height(title_shape, Inches(1))
        set_upper(title_shape)
        set_color(title_shape, RED)
        set_bold(title_shape)
        set_font_size(title_shape, 48)
        set_font_name(title_shape, "Arial")
        set_align_H(title_shape, ALIGN_H_CENTER)
        set_align_V(title_shape, ALIGN_V_TOP)
        set_shrink(title_shape, SHRINK_SHAPE)

    if subtitle_1:
        subtitle_shape = slide_dict["subtitle_shape"]
        set_text(subtitle_shape, subtitle_1)
        set_X(subtitle_shape, Inches(2))
        set_Y(subtitle_shape, Inches(1))
        set_width(subtitle_shape, Inches(14))
        set_height(subtitle_shape, Inches(1))
        set_bold(subtitle_shape)
        set_color(subtitle_shape, GREEN)
        set_font_size(subtitle_shape, 36)
        set_font_name(subtitle_shape, "Monotype Corsiva")
        set_align_H(subtitle_shape, ALIGN)
        set_align_V(subtitle_shape, ALIGN_V_TOP)
        set_shrink(subtitle_shape, SHRINK_TEXT)

    if paragraphs_1:
        paragraph_shape = slide_dict["paragraph_shape"]
        set_width(paragraph_shape, par_width)
        set_height(paragraph_shape, Inches(6))
        set_X(paragraph_shape, Inches(2.5))
        set_Y(paragraph_shape, TEXT_START)
        set_font_size(paragraph_shape, PARAGAPH_FONT_SIZE)
        set_font_name(paragraph_shape, "Arial")
        set_align_H(paragraph_shape, ALIGN)
        for paragraph in paragraphs_1:
            add_paragraph_to_shape(
                paragraph_shape,
                text=paragraph,
                color=BLACK,
                font_size=PARAGAPH_FONT_SIZE,
                font_name="Arial",
            )

    if image:
        add_image_to_slide(slide_dict, image_path=image, image_position=image_position, left=IMG_START, top=IMG_TOP)

    return slide_dict


def RtoL(shape):
    textb = shape.text_frame._txBody
    for bad in textb.xpath("./a:p/a:pPr"):
        bad.set("rtl", "1")


def set_rtl(presentation):
    for slide in presentation.slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                textb = shape.text_frame._txBody
                for bad in textb.xpath("./a:p/a:pPr"):
                    bad.set("rtl", "1")


def del_empty_palaceholder(presentation):
    for slide in presentation.slides:
        for placeholder in slide.placeholders:
            if not placeholder.text_frame.text:  # check if the text is empty
                placeholder.element.clear()


def parse_args():
    parser = argparse.ArgumentParser(description="Generate PowerPoint presentations from YAML/JSON files")
    parser.add_argument("-f", "-i", "--input-file", required=True, help="Path to input YAML or JSON file")
    parser.add_argument("-o", "--output_file", required=True, help="Path to output PPTX file")
    parser.add_argument("-t", "--template", default="t6.pptx", help="Path to template PPTX file (default: t6.pptx)")
    parser.add_argument("-ar", "--arabic", action="store_true", help="Enable Arabic mode (RTL text)")

    args = parser.parse_args()

    if not os.path.isfile(args.input_file):
        raise FileNotFoundError(f"Input file not found: {args.input_file}")

    if not args.input_file.endswith((".yaml", ".yml", ".json")):
        raise ValueError(f"Input file must be a YAML or JSON file: {args.input_file}")

    if not args.output_file.endswith((".docx")):
        raise ValueError(f"Output file must be end a DOCX file: {args.output_file}")

    if not os.path.isfile(args.template):
        raise FileNotFoundError(f"Template file not found: {args.template}")

    return args


ARABIC = 0  # True/FALSE

if ARABIC:
    # print("ARABIC")
    LANG = MSO_LANGUAGE_ID.ARABIC
    ALIGN = ALIGN_H_RIGHT
else:
    # print("ENGLISH")
    LANG = MSO_LANGUAGE_ID.ENGLISH_US
    LANG = MSO_LANGUAGE_ID.FRENCH
    ALIGN = ALIGN_H_LEFT
LEVEL = 0

PARAGAPH_FONT_SIZE = 26


def main():
    global ARABIC, LANG, ALIGN, presentation

    args = parse_args()

    ARABIC = args.arabic
    if ARABIC:
        # print("ARABIC")
        LANG = MSO_LANGUAGE_ID.ARABIC
        ALIGN = ALIGN_H_RIGHT
    else:
        # print("ENGLISH")
        LANG = MSO_LANGUAGE_ID.ENGLISH_US
        LANG = MSO_LANGUAGE_ID.FRENCH
        ALIGN = ALIGN_H_LEFT

    presentation = Presentation(args.template)

    if args.input_file.endswith(".json"):
        load_slides_from_json(args.input_file)
    else:
        load_slides_from_yaml(args.input_file)

    remove_first_slide(presentation)
    if ARABIC:
        set_rtl(presentation)
    del_empty_palaceholder(presentation)
    save_presentation(presentation, args.output_file)


if __name__ == "__main__":
    main()
