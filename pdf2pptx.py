import pptx
import os
import tempfile
from subprocess import run
from argparse import ArgumentParser
from pathlib import Path
from threading import Thread


parser = ArgumentParser(
    prog='pdf2pptx',
    description='Simple python program to convert pdf to pptx as images.'
    'Because it converts as images, the output cannot include text data.'
)
parser.add_argument('infile', help='PDF file to convert.')
parser.add_argument(
    '-o', '--outfile', default='out.pptx', help='Output pptx file'
)
parser.add_argument('-r', '--raw', default='', help='Reveal js markdown file')
parser.add_argument(
    '-s', '--sep', nargs='+', default='---',
    help='Separators of the markdown file'
)
args = parser.parse_args()


def open_raw(fname):
    is_code = False
    slide_text = [[]]
    for n in Path(fname).read_text().split('\n'):
        if n.startswith('```'):
            is_code = False if is_code else True
        for sep in args.sep:
            if n.startswith(sep) and not is_code:
                slide_text.append([])
            slide_text[-1].append(n)
    return slide_text


def make_pptx(tmp_dir, parallel=True):
    runner = Thread(
        target=run,
        args=(['magick', args.infile, str(Path(tmp_dir) / 'tmp.png')],)
    )
    runner.start()
    if args.raw:
        raw = open_raw(args.raw)
    prs = pptx.Presentation()
    path = Path(tmp_dir)
    runner.join()
    pics = [f'tmp-{f}.png' for f in range(len(os.listdir(tmp_dir)))]
    slides = [
        prs.slides.add_slide(prs.slide_layouts[6])
        for pic in pics
    ]
    for slide, pic in zip(slides, pics):
        slide.shapes.add_picture(
            str(path / pic),
            pptx.util.Inches(0),
            pptx.util.Inches(0)
        )
    if args.raw:
        for slide, note in zip(slides, raw):
            slide.notes_slide.notes_text_frame.text += '\n'.join(note[1:])
    prs.save(args.outfile)


if __name__ == "__main__":
    with tempfile.TemporaryDirectory() as tmp_dir:
        make_pptx(tmp_dir)
