#!/usr/bin/env python3
"""
텍스트를 PowerPoint로 변환하는 스크립트

사용법:
    python text_to_ppt.py input.txt output.pptx
    python text_to_ppt.py input.txt  # output.pptx로 저장

텍스트 형식:
    # 메인 제목      -> 표지 슬라이드
    ## 섹션 제목     -> 새 슬라이드 제목
    일반 텍스트      -> 슬라이드 본문
"""

import sys
from pptx import Presentation
from pptx.util import Inches, Pt


def parse_text(text):
    """텍스트를 슬라이드 구조로 파싱"""
    slides = []
    current_slide = None

    for line in text.strip().split('\n'):
        line = line.rstrip()

        if line.startswith('# ') and not line.startswith('## '):
            # 메인 제목 (표지 슬라이드)
            slides.append({
                'type': 'title',
                'title': line[2:].strip(),
                'content': []
            })
            current_slide = None
        elif line.startswith('## '):
            # 섹션 제목 (새 슬라이드)
            current_slide = {
                'type': 'content',
                'title': line[3:].strip(),
                'content': []
            }
            slides.append(current_slide)
        elif line.strip() and current_slide is not None:
            # 본문 내용
            current_slide['content'].append(line)
        elif line.strip() and not slides:
            # 제목 없이 시작하는 경우
            current_slide = {
                'type': 'content',
                'title': '',
                'content': [line]
            }
            slides.append(current_slide)
        elif line.strip() and current_slide is None and slides:
            # 마지막 슬라이드에 추가
            if slides[-1]['type'] == 'title':
                slides[-1]['content'].append(line)

    return slides


def create_ppt(slides, output_path):
    """슬라이드 데이터로 PPT 생성"""
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    for slide_data in slides:
        if slide_data['type'] == 'title':
            # 표지 슬라이드
            layout = prs.slide_layouts[6]  # 빈 레이아웃
            slide = prs.slides.add_slide(layout)

            # 제목 추가
            title_box = slide.shapes.add_textbox(
                Inches(0.5), Inches(2.5), Inches(12.333), Inches(1.5)
            )
            title_frame = title_box.text_frame
            title_para = title_frame.paragraphs[0]
            title_para.text = slide_data['title']
            title_para.font.size = Pt(44)
            title_para.font.bold = True
            title_para.alignment = 1  # 가운데 정렬

            # 부제목이 있으면 추가
            if slide_data['content']:
                subtitle_box = slide.shapes.add_textbox(
                    Inches(0.5), Inches(4.2), Inches(12.333), Inches(1)
                )
                subtitle_frame = subtitle_box.text_frame
                subtitle_para = subtitle_frame.paragraphs[0]
                subtitle_para.text = '\n'.join(slide_data['content'])
                subtitle_para.font.size = Pt(24)
                subtitle_para.alignment = 1

        else:
            # 내용 슬라이드
            layout = prs.slide_layouts[6]  # 빈 레이아웃
            slide = prs.slides.add_slide(layout)

            # 제목 추가
            if slide_data['title']:
                title_box = slide.shapes.add_textbox(
                    Inches(0.5), Inches(0.4), Inches(12.333), Inches(1)
                )
                title_frame = title_box.text_frame
                title_para = title_frame.paragraphs[0]
                title_para.text = slide_data['title']
                title_para.font.size = Pt(32)
                title_para.font.bold = True

            # 본문 추가
            if slide_data['content']:
                content_box = slide.shapes.add_textbox(
                    Inches(0.5), Inches(1.5), Inches(12.333), Inches(5.5)
                )
                content_frame = content_box.text_frame
                content_frame.word_wrap = True

                for i, line in enumerate(slide_data['content']):
                    if i == 0:
                        para = content_frame.paragraphs[0]
                    else:
                        para = content_frame.add_paragraph()

                    # 불릿 포인트 처리
                    if line.startswith('- '):
                        para.text = line[2:]
                        para.level = 0
                    elif line.startswith('  - '):
                        para.text = line[4:]
                        para.level = 1
                    else:
                        para.text = line

                    para.font.size = Pt(20)
                    para.space_after = Pt(12)

    prs.save(output_path)
    return len(slides)


def main():
    if len(sys.argv) < 2:
        print("사용법: python text_to_ppt.py <입력파일.txt> [출력파일.pptx]")
        print("\n텍스트 형식:")
        print("  # 메인 제목    -> 표지 슬라이드")
        print("  ## 섹션 제목   -> 새 슬라이드")
        print("  일반 텍스트    -> 본문")
        print("  - 항목         -> 불릿 포인트")
        sys.exit(1)

    input_path = sys.argv[1]
    output_path = sys.argv[2] if len(sys.argv) > 2 else 'output.pptx'

    # 텍스트 파일 읽기
    with open(input_path, 'r', encoding='utf-8') as f:
        text = f.read()

    # 파싱 및 PPT 생성
    slides = parse_text(text)

    if not slides:
        print("오류: 슬라이드로 변환할 내용이 없습니다.")
        sys.exit(1)

    num_slides = create_ppt(slides, output_path)
    print(f"완료: {num_slides}개 슬라이드가 '{output_path}'에 저장되었습니다.")


if __name__ == '__main__':
    main()
