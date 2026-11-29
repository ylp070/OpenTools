#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
AllToMarkdown
=============
把一个目录里的 PDF / Word / PPT / Excel / 图片 / 源码 / 压缩包等批量转成 Markdown，
图片抽到各文档旁 assets/ 目录并用相对路径引用；随后自动修复 PDF 提取带来的
行号散落、分页标记、代码块、缩进、标题层级、孤立序号、列表折行等问题。

用法：
  - 双击 EXE / 运行本文件：打开 GUI，选择源目录与目标目录，点“开始转换”。
  - 命令行：python AllToMarkdown.py --source D:/src --target D:/out [--headless]
"""
import argparse
import os
import queue
import re
import shutil
import sys
import threading
import traceback
from pathlib import Path
from urllib.parse import quote

import pymupdf
from docx import Document
from docx.oxml.ns import qn
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from openpyxl import load_workbook

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')

# ---------------------------------------------------------------- 常量
TEXT_EXT = {".cpp", ".h", ".hpp", ".txt", ".ini", ".bat", ".patch", ".ps1", ".py", ".json", ".xml", ".csv"}
LANG = {".cpp": "cpp", ".h": "cpp", ".hpp": "cpp", ".py": "python", ".ps1": "powershell",
        ".bat": "bat", ".json": "json", ".xml": "xml", ".csv": "csv", ".ini": "ini", ".txt": "text"}
BINARY_DESC = {".zip": "archive", ".7z": "archive", ".rar": "archive", ".mp4": "video",
               ".blend": "blender", ".vpk": "game_pak", ".exe": "executable",
               ".dll": "library", ".png": "image", ".jpg": "image", ".jpeg": "image",
               ".webp": "image", ".gif": "image"}
IMG_EXT = {".png", ".jpg", ".jpeg", ".webp", ".gif", ".bmp"}
SKIP_NAMES = {'README.md', '_转换报告.md'}

# ---------------------------------------------------------------- 多语言
LANG_NAMES = {
    'zh_cn': '简体中文',
    'en': 'English',
    'ko': '한국어',
    'ja': '日本語',
    'zh_tw': '繁體中文',
}
CURRENT_LANG = 'zh_cn'

I18N = {
    'title': {'zh_cn': 'AllToMarkdown', 'en': 'AllToMarkdown',
              'ko': 'AllToMarkdown', 'ja': 'AllToMarkdown',
              'zh_tw': 'AllToMarkdown'},
    'help_frame': {'zh_cn': '支持转换的文档格式', 'en': 'Supported Formats',
                   'ko': '지원하는 문서 형식', 'ja': '対応形式', 'zh_tw': '支援轉換的文件格式'},
    'help': {
        'zh_cn': (
            '· PDF (.pdf) — 提取文字与图片；自动修复代码行号、分页、缩进、标题、列表序号\n'
            '· Word (.docx) / PPT (.pptx) / Excel (.xlsx) — 提取文字、表格与图片\n'
            '· 图片 (.png / .jpg / .jpeg / .webp / .gif / .bmp) — 复制到 assets/ 并在 md 中引用\n'
            '· 源码与文本 (.cpp / .h / .hpp / .txt / .ini / .bat / .patch / .py / .json / .xml / .csv) — 放进代码块\n'
            '· 已有 Markdown (.md) — 原样复制；同名不同扩展名会自动区分文件名\n'
            '· 其它二进制 (.zip / .7z / .mp4 / .blend / .vpk 等) — 仅生成清单占位，不转换内容\n'
            '提示：所有图片统一抽到各文档旁的 assets/ 子目录，Markdown 里用相对路径引用。'),
        'en': (
            '· PDF (.pdf) — Extract text and images; auto-fix code line numbers, pagination, indentation, headings, list numbering\n'
            '· Word (.docx) / PPT (.pptx) / Excel (.xlsx) — Extract text, tables and images\n'
            '· Images (.png / .jpg / .jpeg / .webp / .gif / .bmp) — Copied to assets/ and referenced in md\n'
            '· Source & text (.cpp / .h / .hpp / .txt / .ini / .bat / .patch / .py / .json / .xml / .csv) — Placed in code blocks\n'
            '· Existing Markdown (.md) — Copied as-is; same name with different extensions is distinguished\n'
            '· Other binaries (.zip / .7z / .mp4 / .blend / .vpk, etc.) — Manifest stub only, content not converted\n'
            'Note: All images go into assets/ beside each document and are referenced with relative paths.'),
        'ko': (
            '· PDF (.pdf) — 텍스트와 이미지 추출; 코드 줄 번호·페이지·들여쓰기·제목·목록 번호 자동 수정\n'
            '· Word (.docx) / PPT (.pptx) / Excel (.xlsx) — 텍스트, 표, 이미지 추출\n'
            '· 이미지 (.png / .jpg / .jpeg / .webp / .gif / .bmp) — assets/ 에 복사하고 md 에서 참조\n'
            '· 소스·텍스트 (.cpp / .h / .hpp / .txt / .ini / .bat / .patch / .py / .json / .xml / .csv) — 코드 블록에 저장\n'
            '· 기존 Markdown (.md) — 그대로 복사; 이름이 같고 확장자가 다른 파일은 자동 구분\n'
            '· 기타 바이너리 (.zip / .7z / .mp4 / .blend / .vpk 등) — 목록 자리표시자만 생성, 내용 변환 없음\n'
            '참고: 모든 이미지는 각 문서 옆 assets/ 에 추출되며 상대 경로로 참조됩니다.'),
        'ja': (
            '· PDF (.pdf) — テキストと画像を抽出。コード行番号・ページ・インデント・見出し・リスト番号を自動修正\n'
            '· Word (.docx) / PPT (.pptx) / Excel (.xlsx) — テキスト、表、画像を抽出\n'
            '· 画像 (.png / .jpg / .jpeg / .webp / .gif / .bmp) — assets/ にコピーし md で参照\n'
            '· ソースとテキスト (.cpp / .h / .hpp / .txt / .ini / .bat / .patch / .py / .json / .xml / .csv) — コードブロックに保存\n'
            '· 既存 Markdown (.md) — そのままコピー。同名で拡張子が異なるファイルは自動判別\n'
            '· その他のバイナリ (.zip / .7z / .mp4 / .blend / .vpk など) — リストのプレースホルダーのみ生成、内容は変換しない\n'
            '注意: 画像は各ドキュメントの assets/ に抽出され、相対パスで参照されます。'),
        'zh_tw': (
            '· PDF (.pdf) — 擷取文字與圖片；自動修復程式碼行號、分頁、縮排、標題、清單序號\n'
            '· Word (.docx) / PPT (.pptx) / Excel (.xlsx) — 擷取文字、表格與圖片\n'
            '· 圖片 (.png / .jpg / .jpeg / .webp / .gif / .bmp) — 複製到 assets/ 並在 md 中引用\n'
            '· 原始碼與文字 (.cpp / .h / .hpp / .txt / .ini / .bat / .patch / .py / .json / .xml / .csv) — 放進程式碼區塊\n'
            '· 既有 Markdown (.md) — 原樣複製；同名不同副檔名會自動區分\n'
            '· 其他二進位 (.zip / .7z / .mp4 / .blend / .vpk 等) — 僅產生清單佔位，不轉換內容\n'
            '提示：所有圖片統一抽到各文件旁的 assets/ 子目錄，Markdown 使用相對路徑引用。'),
    },
    'src_dir': {'zh_cn': '源目录：', 'en': 'Source:', 'ko': '원본 디렉터리:', 'ja': '元ディレクトリ:', 'zh_tw': '來源目錄：'},
    'dst_dir': {'zh_cn': '目标目录：', 'en': 'Target:', 'ko': '대상 디렉터리:', 'ja': '出力ディレクトリ:', 'zh_tw': '目標目錄：'},
    'browse': {'zh_cn': '浏览…', 'en': 'Browse…', 'ko': '찾아보기…', 'ja': '参照…', 'zh_tw': '瀏覽…'},
    'start': {'zh_cn': '开始转换', 'en': 'Start', 'ko': '변환 시작', 'ja': '変換開始', 'zh_tw': '開始轉換'},
    'cancel': {'zh_cn': '取消', 'en': 'Cancel', 'ko': '취소', 'ja': 'キャンセル', 'zh_tw': '取消'},
    'ready': {'zh_cn': '就绪', 'en': 'Ready', 'ko': '준비됨', 'ja': '準備完了', 'zh_tw': '就緒'},
    'done': {'zh_cn': '完成', 'en': 'Done', 'ko': '완료', 'ja': '完了', 'zh_tw': '完成'},
    'cancelled': {'zh_cn': '已取消', 'en': 'Cancelled', 'ko': '취소됨', 'ja': 'キャンセル済み', 'zh_tw': '已取消'},
    'sel_lang_title': {'zh_cn': '选择语言', 'en': 'Select Language', 'ko': '언어 선택', 'ja': '言語選択', 'zh_tw': '選擇語言'},
    'sel_lang_msg': {'zh_cn': '请选择界面语言：', 'en': 'Choose interface language:',
                     'ko': '인터페이스 언어를 선택하세요:', 'ja': 'インターフェイス言語を選択してください:',
                     'zh_tw': '請選擇介面語言：'},
    'err': {'zh_cn': '错误', 'en': 'Error', 'ko': '오류', 'ja': 'エラー', 'zh_tw': '錯誤'},
    'err_src': {'zh_cn': '请选择有效的源目录', 'en': 'Please select a valid source directory',
                'ko': '유효한 원본 디렉터리를 선택하세요', 'ja': '有効な元ディレクトリを選択してください',
                'zh_tw': '請選擇有效的來源目錄'},
    'err_dst': {'zh_cn': '请选择目标目录', 'en': 'Please select a target directory',
                'ko': '대상 디렉터리를 선택하세요', 'ja': '出力ディレクトリを選択してください',
                'zh_tw': '請選擇目標目錄'},
    'err_same': {'zh_cn': '目标目录不能与源目录相同', 'en': 'Target must differ from source',
                 'ko': '대상 디렉터리는 원본과 달라야 합니다', 'ja': '出力先は元と異なる必要があります',
                 'zh_tw': '目標目錄不能與來源目錄相同'},
    'msg_done': {'zh_cn': '转换完成！', 'en': 'Conversion complete!', 'ko': '변환 완료!',
                 'ja': '変換完了!', 'zh_tw': '轉換完成！'},
    'msg_cancelled': {'zh_cn': '已取消。', 'en': 'Cancelled.', 'ko': '취소되었습니다.',
                      'ja': 'キャンセルしました。', 'zh_tw': '已取消。'},
    'log_found': {'zh_cn': '共发现 {n} 个文件，开始转换…', 'en': 'Found {n} files, starting…',
                  'ko': '{n}개 파일을 찾았습니다. 변환 시작…', 'ja': '{n} 個のファイルが見つかりました。変換開始…',
                  'zh_tw': '共找到 {n} 個檔案，開始轉換…'},
    'log_cancel': {'zh_cn': '已取消', 'en': 'Cancelled', 'ko': '취소됨', 'ja': 'キャンセル', 'zh_tw': '已取消'},
    'log_fail': {'zh_cn': '失败：{path} — {err}', 'en': 'Failed: {path} — {err}',
                 'ko': '실패: {path} — {err}', 'ja': '失敗: {path} — {err}', 'zh_tw': '失敗：{path} — {err}'},
    'log_progress': {'zh_cn': '[{i}/{total}] {name}', 'en': '[{i}/{total}] {name}',
                     'ko': '[{i}/{total}] {name}', 'ja': '[{i}/{total}] {name}', 'zh_tw': '[{i}/{total}] {name}'},
    'log_convert_done': {'zh_cn': '转换完成：成功 {ok}，失败 {fail}',
                         'en': 'Conversion finished: {ok} ok, {fail} failed',
                         'ko': '변환 완료: 성공 {ok}, 실패 {fail}',
                         'ja': '変換完了: 成功 {ok}、失敗 {fail}',
                         'zh_tw': '轉換完成：成功 {ok}，失敗 {fail}'},
    'log_step_start': {'zh_cn': '开始：{name}…', 'en': 'Starting: {name}…',
                       'ko': '시작: {name}…', 'ja': '開始: {name}…', 'zh_tw': '開始：{name}…'},
    'log_step_done': {'zh_cn': '{name} 完成（{n} 处）', 'en': '{name} done ({n})',
                      'ko': '{name} 완료 ({n})', 'ja': '{name} 完了 ({n})', 'zh_tw': '{name} 完成（{n} 處）'},
    'log_all_done': {'zh_cn': '全部完成。', 'en': 'All done.', 'ko': '모두 완료.',
                     'ja': 'すべて完了。', 'zh_tw': '全部完成。'},
    'step1': {'zh_cn': '修复代码行号', 'en': 'Fixing code line numbers', 'ko': '코드 줄 번호 복원',
              'ja': 'コード行番号の復元', 'zh_tw': '修復程式碼行號'},
    'step2': {'zh_cn': '删除分页标记', 'en': 'Removing page headers', 'ko': '페이지 머리글 삭제',
              'ja': 'ページ見出しの削除', 'zh_tw': '刪除分頁標記'},
    'step3': {'zh_cn': '包裹散落代码', 'en': 'Wrapping loose code', 'ko': '흩어진 코드 감싸기',
              'ja': '散在コードのラップ', 'zh_tw': '包裹散落程式碼'},
    'step4': {'zh_cn': '还原代码缩进', 'en': 'Restoring indentation', 'ko': '코드 들여쓰기 복원',
              'ja': 'コードインデントの復元', 'zh_tw': '還原程式碼縮排'},
    'step5': {'zh_cn': '恢复标题层级', 'en': 'Restoring headings', 'ko': '제목 수준 복원',
              'ja': '見出しレベルの復元', 'zh_tw': '還原標題層級'},
    'step6': {'zh_cn': '合并孤立序号', 'en': 'Merging orphan numbers', 'ko': '고아 번호 병합',
              'ja': '孤立番号の結合', 'zh_tw': '合併孤立序號'},
    'step7': {'zh_cn': '合并列表折行', 'en': 'Merging wrapped list items', 'ko': '줄바꿈 목록 병합',
              'ja': '折り返しリストの結合', 'zh_tw': '合併清單折行'},
    'idx_title': {'zh_cn': '转换总索引', 'en': 'Conversion Index', 'ko': '변환 색인',
                  'ja': '変換インデックス', 'zh_tw': '轉換總索引'},
    'idx_root': {'zh_cn': '（根目录）', 'en': '(root)', 'ko': '(루트)', 'ja': '(ルート)', 'zh_tw': '（根目錄）'},
    'idx_sum': {'zh_cn': '共 {ok} 个文件已转换，失败 {fail} 个。',
                'en': '{ok} files converted, {fail} failed.',
                'ko': '{ok}개 변환, {fail}개 실패.', 'ja': '{ok} 件変換、{fail} 件失敗。',
                'zh_tw': '共 {ok} 個檔案已轉換，失敗 {fail} 個。'},
    'rep_title': {'zh_cn': '转换报告', 'en': 'Conversion Report', 'ko': '변환 보고서',
                  'ja': '変換レポート', 'zh_tw': '轉換報告'},
    'rep_ok': {'zh_cn': '成功：{n}', 'en': 'Succeeded: {n}', 'ko': '성공: {n}', 'ja': '成功: {n}', 'zh_tw': '成功：{n}'},
    'rep_fail': {'zh_cn': '失败：{n}', 'en': 'Failed: {n}', 'ko': '실패: {n}', 'ja': '失敗: {n}', 'zh_tw': '失敗：{n}'},
    'rep_scan': {'zh_cn': '疑似扫描版 PDF：{n}', 'en': 'Scanned PDFs: {n}', 'ko': '스캔 PDF: {n}',
                 'ja': 'スキャン PDF: {n}', 'zh_tw': '疑似掃描版 PDF：{n}'},
    'rep_empty': {'zh_cn': '文字极少或无文字 PDF：{n}', 'en': 'PDFs with little/no text: {n}',
                  'ko': '텍스트가 적거나 없는 PDF: {n}', 'ja': 'テキストが少ない/ない PDF: {n}',
                  'zh_tw': '文字極少或無文字 PDF：{n}'},
    'rep_scan_h': {'zh_cn': '疑似扫描版', 'en': 'Scanned PDFs', 'ko': '스캔 PDF', 'ja': 'スキャン PDF', 'zh_tw': '疑似掃描版'},
    'rep_empty_h': {'zh_cn': '文字极少或无文字 PDF', 'en': 'Little or no text', 'ko': '텍스트가 적거나 없음',
                    'ja': 'テキストが少ない/なし', 'zh_tw': '文字極少或無文字 PDF'},
    'rep_warn_h': {'zh_cn': '警告', 'en': 'Warnings', 'ko': '경고', 'ja': '警告', 'zh_tw': '警告'},
    'canceling': {'zh_cn': '正在取消…', 'en': 'Cancelling…', 'ko': '취소 중…', 'ja': 'キャンセル中…', 'zh_tw': '正在取消…'},
    'progress_convert': {'zh_cn': '转换 {name}', 'en': 'Converting {name}', 'ko': '{name} 변환 중',
                          'ja': '{name} を変換中', 'zh_tw': '轉換 {name}'},
    'warn_fix': {'zh_cn': '{path} {name}: {err}', 'en': '{path} {name}: {err}', 'ko': '{path} {name}: {err}',
                 'ja': '{path} {name}: {err}', 'zh_tw': '{path} {name}: {err}'},
    'warn_exc': {'zh_cn': '{path}: {type}: {err}', 'en': '{path}: {type}: {err}', 'ko': '{path}: {type}: {err}',
                 'ja': '{path}: {type}: {err}', 'zh_tw': '{path}: {type}: {err}'},
    'img_alt': {'zh_cn': '图片', 'en': 'Image', 'ko': '이미지', 'ja': '画像', 'zh_tw': '圖片'},
    'slide': {'zh_cn': '幻灯片 {n}', 'en': 'Slide {n}', 'ko': '슬라이드 {n}', 'ja': 'スライド {n}', 'zh_tw': '投影片 {n}'},
    'empty_table': {'zh_cn': '（空表）', 'en': '(empty table)', 'ko': '(빈 표)', 'ja': '（空の表）', 'zh_tw': '（空表）'},
    'warn_ppt_img': {'zh_cn': '{path} 幻灯片 {n} 图片提取失败', 'en': '{path} slide {n}: image extraction failed',
                     'ko': '{path} 슬라이드 {n} 이미지 추출 실패', 'ja': '{path} スライド {n} の画像抽出に失敗',
                     'zh_tw': '{path} 投影片 {n} 圖片擷取失敗'},
    'warn_decode': {'zh_cn': '{path} 含非 UTF-8 字节，已替换解码', 'en': '{path} contains non-UTF-8 bytes, replaced on decode',
                    'ko': '{path} 에 UTF-8 이 아닌 바이트가 있어 치환 디코딩했습니다',
                    'ja': '{path} に UTF-8 以外のバイトを含むため置換デコードしました',
                    'zh_tw': '{path} 含非 UTF-8 位元組，已取代解碼'},
    'bin_stub': {'zh_cn': '此文件为{desc}，无法转换为 Markdown 正文，仅生成清单占位。',
                 'en': 'This file is {desc}; content cannot be converted to Markdown. A manifest stub is generated.',
                 'ko': '이 파일은 {desc} 로 Markdown 본문으로 변환할 수 없어 목록 자리표시자만 생성합니다.',
                 'ja': 'このファイルは{desc}のため Markdown 本文に変換できず、一覧のプレースホルダーのみ生成します。',
                 'zh_tw': '此檔案為{desc}，無法轉換為 Markdown 正文，僅產生清單佔位。'},
    'bin_orig': {'zh_cn': '原路径：', 'en': 'Original path:', 'ko': '원본 경로:', 'ja': '元のパス:', 'zh_tw': '原路徑：'},
    'bin_size': {'zh_cn': '大小：{size} 字节（{mb:.2f} MB）', 'en': 'Size: {size} bytes ({mb:.2f} MB)',
                 'ko': '크기: {size} 바이트 ({mb:.2f} MB)', 'ja': 'サイズ: {size} バイト（{mb:.2f} MB）',
                 'zh_tw': '大小：{size} 位元組（{mb:.2f} MB）'},
    'img_orig': {'zh_cn': '原文件：', 'en': 'Original file:', 'ko': '원본 파일:', 'ja': '元ファイル:', 'zh_tw': '原檔案：'},
    'bin_file': {'zh_cn': '二进制文件', 'en': 'binary file', 'ko': '바이너리 파일', 'ja': 'バイナリファイル', 'zh_tw': '二進位檔案'},
    'archive': {'zh_cn': '压缩包', 'en': 'archive', 'ko': '압축 파일', 'ja': 'アーカイブ', 'zh_tw': '壓縮檔'},
    'video': {'zh_cn': '视频', 'en': 'video', 'ko': '동영상', 'ja': '動画', 'zh_tw': '影片'},
    'blender': {'zh_cn': 'Blender 工程', 'en': 'Blender project', 'ko': 'Blender 프로젝트', 'ja': 'Blender プロジェクト', 'zh_tw': 'Blender 專案'},
    'game_pak': {'zh_cn': '游戏资源包', 'en': 'game resource package', 'ko': '게임 리소스 패키지', 'ja': 'ゲームリソースパック', 'zh_tw': '遊戲資源包'},
    'executable': {'zh_cn': '可执行程序', 'en': 'executable', 'ko': '실행 파일', 'ja': '実行ファイル', 'zh_tw': '執行檔'},
    'library': {'zh_cn': '动态库', 'en': 'dynamic library', 'ko': '동적 라이브러리', 'ja': 'ダイナミックライブラリ', 'zh_tw': '動態庫'},
    'image': {'zh_cn': '图片', 'en': 'image', 'ko': '이미지', 'ja': '画像', 'zh_tw': '圖片'},
}


def tr(key, **kwargs):
    entry = I18N.get(key, {})
    s = entry.get(CURRENT_LANG) or entry.get('zh_cn') or key
    if kwargs:
        try:
            return s.format(**kwargs)
        except Exception:
            pass
    return s


# ---------------------------------------------------------------- 全局（每次 run 重置）
ROOT = None
OUT = None
CONFLICTS = set()


def url(path: Path) -> str:
    return '/'.join(quote(p, safe='') for p in path.parts)


def md_path(src: Path) -> Path:
    rel = src.relative_to(ROOT)
    if str(rel.with_suffix('.md')) in CONFLICTS:
        return OUT / rel.parent / (src.name + '.md')
    return OUT / rel.with_suffix('.md')


def stem_for(src: Path) -> str:
    return src.name if str(src.relative_to(ROOT).with_suffix('.md')) in CONFLICTS else src.stem


def title_for(src: Path) -> str:
    name = src.stem
    if str(src.relative_to(ROOT).with_suffix('.md')) in CONFLICTS:
        name += f'（{src.suffix}）'
    return name


def save_image(blob: bytes, stem: str, name: str, ext: str, md: Path) -> str:
    ext = ext.lower().lstrip('.')
    if ext == 'jpeg':
        ext = 'jpg'
    if not ext:
        ext = 'png'
    assets = md.parent / 'assets' / stem
    assets.mkdir(parents=True, exist_ok=True)
    target = assets / f'{name}.{ext}'
    target.write_bytes(blob)
    return f"assets/{quote(stem, safe='')}/{quote(target.name, safe='')}"


def clean_text(s: str) -> str:
    lines = [ln.rstrip() for ln in s.replace('\r\n', '\n').replace('\r', '\n').split('\n')]
    out, blank = [], False
    for ln in lines:
        if ln.strip() == '':
            if out and not blank:
                out.append('')
            blank = True
        else:
            out.append(ln)
            blank = False
    return '\n'.join(out).strip()


# ---------------------------------------------------------------- 转换器
def convert_pdf(src: Path, md: Path, stats):
    doc = pymupdf.open(src)
    parts = [f'# {title_for(src)}', '']
    total_chars = total_imgs = 0
    for pno, page in enumerate(doc, start=1):
        parts += [f'## 第 {pno} 页', '']
        data = page.get_text('dict', sort=True)
        for bi, block in enumerate(data.get('blocks', []), start=1):
            if block.get('type') == 0:
                lines = []
                for line in block.get('lines', []):
                    lines.append(''.join(span.get('text', '') for span in line.get('spans', [])))
                text = clean_text('\n'.join(lines))
                if text:
                    parts += [text, '']
                    total_chars += len(text)
            elif block.get('type') == 1:
                blob = block.get('image')
                if not blob:
                    continue
                rel = save_image(blob, stem_for(src), f'p{pno}_{bi}', block.get('ext') or 'png', md)
                parts += [f'![{tr("img_alt")}]({rel})', '']
                total_imgs += 1
    doc.close()
    if total_chars < 12 and total_imgs == 0:
        stats['empty'].append(str(src.relative_to(ROOT)))
    if total_chars < 12 and total_imgs > 0:
        stats['scan'].append(str(src.relative_to(ROOT)))
    return '\n'.join(parts) + '\n'


def convert_docx(src: Path, md: Path, stats):
    doc = Document(src)
    parts = [f'# {title_for(src)}', '']
    img_no = 0
    for child in doc.element.body.iterchildren():
        if child.tag == qn('w:p'):
            from docx.text.paragraph import Paragraph
            para = Paragraph(child, doc)
            text = para.text.strip()
            if text:
                style = (para.style.name or '').lower()
                if 'heading 1' in style:
                    text = '# ' + text
                elif 'heading 2' in style:
                    text = '## ' + text
                elif 'heading 3' in style:
                    text = '### ' + text
                parts += [text, '']
            for blip in child.findall('.//' + qn('a:blip')):
                rid = blip.get(qn('r:embed'))
                if not rid or rid not in doc.part.related_parts:
                    continue
                img_no += 1
                rel = save_image(doc.part.related_parts[rid].blob, stem_for(src), f'img_{img_no}', 'png', md)
                parts += [f'![{tr("img_alt")}]({rel})', '']
        elif child.tag == qn('w:tbl'):
            from docx.table import Table
            table = Table(child, doc)
            rows = [[c.text.replace('|', '\\|').replace('\n', ' ') for c in row.cells] for row in table.rows]
            if rows:
                parts += ['| ' + ' | '.join(rows[0]) + ' |', '| ' + ' | '.join(['---'] * len(rows[0])) + ' |']
                for row in rows[1:]:
                    parts.append('| ' + ' | '.join(row) + ' |')
                parts.append('')
    return '\n'.join(parts) + '\n'


def convert_pptx(src: Path, md: Path, stats):
    prs = Presentation(src)
    parts = [f'# {title_for(src)}', '']
    for si, slide in enumerate(prs.slides, start=1):
        parts += [f'## {tr("slide", n=si)}', '']
        for shape in slide.shapes:
            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                try:
                    rel = save_image(shape.image.blob, stem_for(src), f'slide{si}_img{si}_{shape.shape_id}',
                                     shape.image.ext, md)
                    parts += [f'![{tr("img_alt")}]({rel})', '']
                except Exception:
                    stats['warnings'].append(tr('warn_ppt_img', path=src.relative_to(ROOT), n=si))
            if shape.has_text_frame:
                text = clean_text(shape.text_frame.text)
                if text:
                    parts += [text, '']
            if getattr(shape, 'has_table', False):
                rows = [[c.text.replace('|', '\\|') for c in row.cells] for row in shape.table.rows]
                if rows:
                    parts += ['| ' + ' | '.join(rows[0]) + ' |', '| ' + ' | '.join(['---'] * len(rows[0])) + ' |']
                    for row in rows[1:]:
                        parts.append('| ' + ' | '.join(row) + ' |')
                    parts.append('')
    return '\n'.join(parts) + '\n'


def convert_xlsx(src: Path, md: Path, stats):
    wb = load_workbook(src, data_only=True, read_only=True)
    parts = [f'# {title_for(src)}', '']
    for ws in wb.worksheets:
        parts += [f'## {ws.title}', '']
        rows = []
        for row in ws.iter_rows(values_only=True):
            vals = ['' if v is None else str(v).replace('|', '\\|').replace('\n', ' ') for v in row]
            while vals and vals[-1] == '':
                vals.pop()
            if any(vals):
                rows.append(vals)
        if not rows:
            parts.append(tr('empty_table') + '\n')
            continue
        width = max(len(r) for r in rows)
        rows = [r + [''] * (width - len(r)) for r in rows]
        parts += ['| ' + ' | '.join(rows[0]) + ' |', '| ' + ' | '.join(['---'] * width) + ' |']
        for row in rows[1:]:
            parts.append('| ' + ' | '.join(row) + ' |')
        parts.append('')
    wb.close()
    return '\n'.join(parts) + '\n'


def convert_text(src: Path, md: Path, stats):
    data = src.read_bytes()
    text = None
    for enc in ('utf-8-sig', 'utf-8', 'gb18030'):
        try:
            text = data.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        text = data.decode('utf-8', errors='replace')
        stats['warnings'].append(tr('warn_decode', path=src.relative_to(ROOT)))
    lang = LANG.get(src.suffix.lower(), 'text')
    return f'# {src.stem}\n\n```{lang}\n{text.rstrip()}\n```\n'


def convert_binary(src: Path, md: Path, stats):
    size = src.stat().st_size
    desc = tr(BINARY_DESC.get(src.suffix.lower(), 'bin_file'))
    return (f'# {src.name}\n\n> {tr("bin_stub", desc=desc)}\n\n'
            f'- {tr("bin_orig")}`{src.relative_to(ROOT).as_posix()}`\n'
            f'- {tr("bin_size", size=f"{size:,}", mb=size / 1024 / 1024)}\n')


def convert_image_file(src: Path, md: Path, stats):
    rel = save_image(src.read_bytes(), stem_for(src), 'orig', src.suffix.lstrip('.') or 'png', md)
    return f'# {src.stem}\n\n![{src.name}]({rel})\n\n> {tr("img_orig")}`{src.relative_to(ROOT).as_posix()}`\n'


# ---------------------------------------------------------------- 修复器
NUM_LINE = re.compile(r'^\s*(\d{1,4})\s*$')
PAGE_HDR = re.compile(r'^##\s+第\s+\d+\s+页\s*$')


def fix_code_numbers(path: Path) -> tuple[int, int]:
    """代码行 + 孤立行号 → Markdown 代码块"""
    lines = path.read_text(encoding='utf-8').split('\n')
    nums = [(i, int(m.group(1))) for i, ln in enumerate(lines) if (m := NUM_LINE.match(ln))]
    if not nums:
        return 0, 0
    pages = [i for i, ln in enumerate(lines) if PAGE_HDR.match(ln)]
    groups, cur = [], [nums[0]]
    for prev, nxt in zip(nums, nums[1:]):
        pi, pv = prev
        crossed = any(pi < p <= nxt[0] for p in pages)
        if nxt[1] == pv + 1 and not crossed:
            cur.append(nxt)
        else:
            groups.append(cur)
            cur = [nxt]
    groups.append(cur)
    reps = []
    for g in groups:
        start = g[0][0] - 1
        while start > 0 and lines[start - 1].strip() and not NUM_LINE.match(lines[start - 1]) \
                and not PAGE_HDR.match(lines[start - 1]) and not lines[start - 1].strip().startswith('!['):
            start -= 1
        end = g[-1][0]
        code = []
        for idx, _ in g:
            stmt = []
            k = idx - 1
            while k >= start and lines[k].strip() and not NUM_LINE.match(lines[k]) and not PAGE_HDR.match(lines[k]):
                stmt.insert(0, lines[k].rstrip())
                k -= 1
            code.extend(stmt if stmt else [''])
        while code and code[-1].strip() == '':
            code.pop()
        if not code or not any(c.strip() for c in code):
            continue
        text = '\n'.join(code)
        lang = 'ini' if 'Registry Editor' in text else ('text' if ('└─' in text or '│' in text) else 'cpp')
        reps.append((start, end, lang, code))
    for start, end, lang, code in reversed(reps):
        lines[start:end + 1] = ['```' + lang] + code + ['```']
    path.write_text('\n'.join(lines), encoding='utf-8')
    return len(nums), len(reps)


def fix_page_headers(path: Path) -> tuple[int, int]:
    """删除分页标记，合并被分页切断的相邻代码块"""
    lines = path.read_text(encoding='utf-8').split('\n')
    page_count = sum(1 for ln in lines if PAGE_HDR.match(ln.strip()))
    lines = [ln for ln in lines if not PAGE_HDR.match(ln.strip())]
    merged = 0
    i = 0
    while i < len(lines):
        if lines[i].strip() != '```':
            i += 1
            continue
        j = i + 1
        while j < len(lines) and not lines[j].strip():
            j += 1
        if j < len(lines) and re.match(r'^```\w+', lines[j].strip()):
            del lines[i:j + 1]
            merged += 1
            continue
        i += 1
    path.write_text('\n'.join(lines), encoding='utf-8')
    return page_count, merged


HAN = re.compile(r'[\u4e00-\u9fff]')


def _is_code(s: str) -> bool:
    if not s or s.startswith('![') or s.startswith('```'):
        return False
    if re.match(r'^#{1,6}\s', s):
        return False
    if re.match(r'^\d+[\.．]', s) and len(s) < 4:
        return False
    if s.startswith('#'):
        return True
    if s.startswith(('//', '/*', '*/')):
        return True
    if re.match(r'^(UPROPERTY|UFUNCTION|UCLASS|USTRUCT|UENUM)\s*\(', s):
        return True
    if re.match(r'^[A-Za-z_]\w*(<[^>]*>)?\s+[A-Za-z_]\w*\s*[=;(]', s):
        return True
    if re.match(r'^(int32|int64|uint32|void|bool|float|double|FString|FName|FVector)\s+\w+::', s):
        return True
    if re.match(r'^\w+\s*::\s*\w+', s):
        return True
    if re.match(r'^[A-Za-z_]\w*\s*\(', s):
        return True
    if re.match(r'^(if|for|while|switch|else)\s*\(', s):
        return True
    if re.match(r'^return\s+', s):
        return True
    if s in ('{', '}', '};', '{}', ');'):
        return True
    if re.match(r'^\w+->\w+', s):
        return True
    if re.search(r';\s*$', s) and not HAN.search(s.split('//')[0]):
        return True
    return False


def _is_continuation(s: str, prev: str) -> bool:
    if not s or not prev:
        return False
    clean = prev.split('//')[0]
    depth = clean.count('(') - clean.count(')') + clean.count('<') - clean.count('>')
    if depth > 0:
        return True
    return bool(re.search(r'[,+&|=<>?:]$', clean.strip()))


def _is_break(s: str) -> bool:
    return s.startswith('```') or bool(re.match(r'^#{1,6}\s', s)) or s.startswith('![')


def fix_loose_code(path: Path) -> tuple[int, int]:
    """散落 C++ 代码行 → 代码块"""
    lines = path.read_text(encoding='utf-8').split('\n')
    out, i, in_code = [], 0, False
    seg_count = line_count = 0
    while i < len(lines):
        s = lines[i].strip()
        if s.startswith('```'):
            in_code = not in_code
            out.append(lines[i])
            i += 1
            continue
        if in_code or not _is_code(s):
            out.append(lines[i])
            i += 1
            continue
        code = [lines[i].rstrip()]
        j, last_code = i + 1, s
        while j < len(lines):
            t = lines[j].strip()
            if _is_break(t):
                break
            if not t:
                k = j + 1
                while k < len(lines) and not lines[k].strip():
                    k += 1
                if k < len(lines) and (_is_code(lines[k].strip()) or _is_continuation(lines[k].strip(), last_code)):
                    code.append('')
                    j = k
                    continue
                break
            if _is_code(t) or _is_continuation(t, last_code):
                code.append(lines[j].rstrip())
                last_code = t
                j += 1
                continue
            break
        while code and not code[-1].strip():
            code.pop()
        if code:
            out.append('```cpp')
            out.extend(code)
            out.append('```')
            seg_count += 1
            line_count += len(code)
        i = j
    path.write_text('\n'.join(out), encoding='utf-8')
    return seg_count, line_count


OPEN_BRACE = re.compile(r'\{')
CLOSE_BRACE = re.compile(r'\}')
PREPROC = re.compile(r'^\s*#')
LABEL = re.compile(r'^\s*(case\s+.+:|default\s*:|public\s*:|private\s*:|protected\s*:)')


def _strip_strings(s: str) -> str:
    out, i, in_str = [], 0, None
    while i < len(s):
        c = s[i]
        if in_str:
            if c == '\\':
                i += 2
                continue
            if c == in_str:
                in_str = None
            out.append(' ')
            i += 1
            continue
        if c in ('"', "'"):
            in_str = c
            out.append(' ')
            i += 1
            continue
        if c == '/' and i + 1 < len(s) and s[i + 1] == '/':
            break
        out.append(c)
        i += 1
    return ''.join(out)


def _indent_block(code: list[str]) -> list[str]:
    out, level = [], 0
    for ln in code:
        s = ln.strip()
        if not s:
            out.append('')
            continue
        clean = _strip_strings(s)
        opens, closes = len(OPEN_BRACE.findall(clean)), len(CLOSE_BRACE.findall(clean))
        cur = level
        if s.startswith('}') or LABEL.match(s):
            cur = max(0, level - 1)
        if PREPROC.match(s):
            cur = 0
        out.append('    ' * cur + s)
        level = max(0, level + opens - closes)
    return out


def fix_indent(path: Path) -> tuple[int, int]:
    """cpp 代码块按大括号层级还原缩进"""
    lines = path.read_text(encoding='utf-8').split('\n')
    blocks, i = [], 0
    while i < len(lines):
        s = lines[i].strip()
        if s.startswith('```'):
            j = i + 1
            while j < len(lines) and lines[j].strip() != '```':
                j += 1
            blocks.append((i, j, s[3:].strip()))
            i = j + 1
        else:
            i += 1
    changed = 0
    for start, end, lang in reversed(blocks):
        if lang != 'cpp':
            continue
        lines[start + 1:end] = _indent_block(lines[start + 1:end])
        changed += 1
    path.write_text('\n'.join(lines), encoding='utf-8')
    return len(blocks), changed


CN_TITLE = re.compile(r'^([一二三四五六七八九十]+)[.．、]\s*(.*)$')
NUM_TITLE = re.compile(r'^(\d{1,2})[.．]\s*(.+)$')
PAREN_TITLE = re.compile(r'^（(\d+)）\s*(.+)$')
CIRCLE_TITLE = re.compile(r'^([①②③④⑤⑥⑦⑧⑨⑩])\s*(.+)$')


def _classify_title(s: str):
    m = CN_TITLE.match(s)
    if m and m.group(2):
        return '##', s
    m = NUM_TITLE.match(s)
    if m and m.group(2) and len(m.group(2)) > 1 and not m.group(2).isdigit():
        return '###', s
    m = PAREN_TITLE.match(s)
    if m and m.group(2):
        return '####', s
    m = CIRCLE_TITLE.match(s)
    if m and m.group(2):
        return '#####', s
    return None


def fix_headings(path: Path) -> int:
    """纯文本标题 → Markdown 标题层级"""
    lines = path.read_text(encoding='utf-8').split('\n')
    cn_titles = [(i, ln.strip()) for i, ln in enumerate(lines)
                 if CN_TITLE.match(ln.strip()) and CN_TITLE.match(ln.strip()).group(2)]
    body_start = 0
    if cn_titles:
        first = cn_titles[0][1]
        for idx, text in cn_titles[1:]:
            if text == first:
                body_start = idx
                break
    out, in_code, count = [], False, 0
    for i, ln in enumerate(lines):
        s = ln.strip()
        if s.startswith('```'):
            in_code = not in_code
            out.append(ln)
            continue
        if in_code or i < body_start:
            out.append(ln)
            continue
        if not s or s.startswith('#') or s.startswith('![') or s.startswith('//'):
            out.append(ln)
            continue
        r = _classify_title(s)
        if r:
            out.append(f'{r[0]} {r[1]}')
            count += 1
        else:
            out.append(ln)
    path.write_text('\n'.join(out), encoding='utf-8')
    return count


ORPHAN_NUM = re.compile(r'^\s*(\d{1,3}[.．、]|（\d+）|[①②③④⑤⑥⑦⑧⑨⑩])\s*$')
ORPHAN_BREAK = re.compile(r'^(#{1,6}\s|```|!\[|##\s+第)')


def fix_orphan_numbers(path: Path) -> int:
    """孤立序号 + 空行 + 内容 → 合并为列表项"""
    lines = path.read_text(encoding='utf-8').split('\n')
    out, i, in_code, count = [], 0, False, 0
    while i < len(lines):
        s = lines[i].strip()
        if s.startswith('```'):
            in_code = not in_code
            out.append(lines[i])
            i += 1
            continue
        if in_code:
            out.append(lines[i])
            i += 1
            continue
        m = ORPHAN_NUM.match(s)
        if not m:
            out.append(lines[i])
            i += 1
            continue
        j = i + 1
        while j < len(lines) and not lines[j].strip():
            j += 1
        if j >= len(lines):
            out.append(lines[i])
            i += 1
            continue
        content = lines[j].strip()
        if ORPHAN_BREAK.match(content) or ORPHAN_NUM.match(content):
            out.append(lines[i])
            i += 1
            continue
        out.append(f'{m.group(1)} {content}')
        count += 1
        i = j + 1
    path.write_text('\n'.join(out), encoding='utf-8')
    return count


LIST_ITEM = re.compile(r'^\s*(\d{1,3}[.．、])\s+(\S.*)$')
LIST_BREAK = re.compile(r'^(#{1,6}\s|```|!\[|\d{1,3}[.．、]|（\d+）|[①②③④⑤⑥⑦⑧⑨⑩]|[a-zA-Z]\.)')
ANY_END = re.compile(r'[。！？：；,.!?;:）)\]】、，,]$')


def fix_list_wrap(path: Path) -> int:
    """列表项首行 + 空行 + 续行 → 合并"""
    lines = path.read_text(encoding='utf-8').split('\n')
    out, i, in_code, count = [], 0, False, 0
    while i < len(lines):
        sa = lines[i].strip()
        if sa.startswith('```'):
            in_code = not in_code
            out.append(lines[i])
            i += 1
            continue
        if in_code:
            out.append(lines[i])
            i += 1
            continue
        if not LIST_ITEM.match(sa) or i + 2 >= len(lines) or lines[i + 1].strip():
            out.append(lines[i])
            i += 1
            continue
        sb = lines[i + 2].strip()
        if not sb or LIST_BREAK.match(sb) or ANY_END.search(sa) or sb.endswith(('：', ':')) or len(sa) < 25:
            out.append(lines[i])
            i += 1
            continue
        out.append(lines[i].rstrip() + ' ' + sb)
        count += 1
        i += 3
    path.write_text('\n'.join(out), encoding='utf-8')
    return count


# ---------------------------------------------------------------- 主流程
PAGE_SEARCH = re.compile(r'^##\s+第\s+\d+\s+页', re.M)


def run_conversion(source: Path, target: Path, log=print, progress=None, should_stop=None):
    global ROOT, OUT, CONFLICTS
    ROOT, OUT = source.resolve(), target.resolve()
    CONFLICTS = set()
    OUT.mkdir(parents=True, exist_ok=True)

    # 1) 收集文件
    all_files = [p for p in ROOT.rglob('*') if p.is_file()
                 and OUT not in p.parents
                 and not any(part.startswith('Markdown输出') or part == '__pycache__' or part == '工具源码'
                             for part in p.relative_to(ROOT).parts[:-1])
                 and p.suffix != '.pyc' and not p.name.endswith('.bak')]
    seen = {}
    for p in all_files:
        seen.setdefault(str(p.relative_to(ROOT).with_suffix('.md')), []).append(p)
    CONFLICTS.update(k for k, v in seen.items() if len(v) > 1)
    all_files.sort(key=lambda p: str(p.relative_to(ROOT)))

    stats = {'ok': 0, 'fail': 0, 'empty': [], 'scan': [], 'warnings': []}
    built = []
    total = len(all_files)
    log(tr('log_found', n=total))

    # 2) 转换
    for i, src in enumerate(all_files, 1):
        if should_stop and should_stop():
            log(tr('log_cancel'))
            return False
        md = md_path(src)
        try:
            ext = src.suffix.lower()
            if ext == '.pdf':
                body = convert_pdf(src, md, stats)
            elif ext == '.docx':
                body = convert_docx(src, md, stats)
            elif ext == '.pptx':
                body = convert_pptx(src, md, stats)
            elif ext == '.xlsx':
                body = convert_xlsx(src, md, stats)
            elif ext == '.md':
                md.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(src, md)
                body = None
            elif ext in IMG_EXT or ext == '.jpeg@h_1280':
                body = convert_image_file(src, md, stats)
            elif ext in TEXT_EXT:
                body = convert_text(src, md, stats)
            else:
                body = convert_binary(src, md, stats)
            if body is not None:
                md.parent.mkdir(parents=True, exist_ok=True)
                md.write_text(body, encoding='utf-8')
            stats['ok'] += 1
            built.append(md.relative_to(OUT).as_posix())
        except Exception as e:
            stats['fail'] += 1
            stats['warnings'].append(tr('warn_exc', path=src.relative_to(ROOT), type=type(e).__name__, err=e))
            log(tr('log_fail', path=src.relative_to(ROOT), err=e))
        if progress:
            progress(i, total, tr('progress_convert', name=src.name))
        if i % 25 == 0 or i == total:
            log(tr('log_progress', i=i, total=total, name=src.relative_to(ROOT)))

    # 3) 索引与报告
    index = ['# ' + tr('idx_title'), '', tr('idx_sum', ok=stats['ok'], fail=stats['fail']), '']
    grouped = {}
    for b in built:
        grouped.setdefault(b.split('/')[0] if '/' in b else tr('idx_root'), []).append(b)
    for top in sorted(grouped):
        index += [f'## {top}', '']
        index += [f'- [{b}]({url(Path(b))})' for b in sorted(grouped[top])]
        index.append('')
    (OUT / 'README.md').write_text('\n'.join(index), encoding='utf-8')

    rep = ['# ' + tr('rep_title'), '', f"- {tr('rep_ok', n=stats['ok'])}", f"- {tr('rep_fail', n=stats['fail'])}",
           f"- {tr('rep_scan', n=len(stats['scan']))}", f"- {tr('rep_empty', n=len(stats['empty']))}", '']
    if stats['scan']:
        rep += ['## ' + tr('rep_scan_h'), ''] + [f'- {x}' for x in stats['scan']] + ['']
    if stats['empty']:
        rep += ['## ' + tr('rep_empty_h'), ''] + [f'- {x}' for x in stats['empty']] + ['']
    if stats['warnings']:
        rep += ['## ' + tr('rep_warn_h'), ''] + [f'- {x}' for x in stats['warnings']] + ['']
    (OUT / '_转换报告.md').write_text('\n'.join(rep), encoding='utf-8')
    log(tr('log_convert_done', ok=stats['ok'], fail=stats['fail']))

    # 4) 修复流程
    mds = [p for p in OUT.rglob('*.md') if p.name not in SKIP_NAMES and '.bak' not in p.name]
    steps = [
        (tr('step1'), lambda p: fix_code_numbers(p)),
        (tr('step2'), lambda p: fix_page_headers(p)),
        (tr('step3'), lambda p: fix_loose_code(p)),
        (tr('step4'), lambda p: fix_indent(p)),
        (tr('step5'), lambda p: fix_headings(p)),
        (tr('step6'), lambda p: fix_orphan_numbers(p)),
        (tr('step7'), lambda p: fix_list_wrap(p)),
    ]
    total_steps = len(steps) * len(mds)
    done = 0
    totals = [0] * len(steps)
    for si, (name, fn) in enumerate(steps):
        log(tr('log_step_start', name=name))
        for p in mds:
            if should_stop and should_stop():
                log(tr('log_cancel'))
                return False
            try:
                r = fn(p)
                totals[si] += r[0] if isinstance(r, tuple) else r
            except Exception as e:
                stats['warnings'].append(tr('warn_fix', path=p.relative_to(OUT), name=name, err=e))
            done += 1
            if progress:
                progress(done, total_steps, f'{name}: {p.name}')
        log(tr('log_step_done', name=name, n=totals[si]))

    log(tr('log_all_done'))
    return True


# ---------------------------------------------------------------- GUI
def launch_gui():
    global CURRENT_LANG
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    root = tk.Tk()
    root.title('Select Language / 选择语言')
    root.resizable(False, False)

    lang_var = tk.StringVar(value='zh_cn')
    lang_frame = ttk.Frame(root, padding=16)
    lang_frame.pack(fill=tk.BOTH, expand=True)
    ttk.Label(lang_frame, text='Choose interface language / 请选择界面语言：').pack(anchor='w', pady=(0, 10))
    for code, name in LANG_NAMES.items():
        ttk.Radiobutton(lang_frame, text=name, variable=lang_var, value=code).pack(anchor='w', padx=24)

    def on_lang_ok():
        global CURRENT_LANG
        CURRENT_LANG = lang_var.get()
        lang_frame.destroy()
        root.title(tr('title'))
        root.resizable(True, True)
        root.geometry('800x660')
        root.minsize(700, 540)
        build_main()

    ttk.Button(lang_frame, text='OK / 确定', command=on_lang_ok).pack(pady=(12, 4))

    root.update_idletasks()
    sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
    root.minsize(360, 260)
    root.geometry(f'360x260+{(sw - 360) // 2}+{(sh - 260) // 2}')

    def build_main():
        src_var = tk.StringVar()
        dst_var = tk.StringVar()
        msg_queue = queue.Queue()
        running = {'flag': False, 'cancel': False}

        frm = ttk.Frame(root, padding=12)
        frm.pack(fill=tk.BOTH, expand=True)

        def pick_dir(var):
            d = filedialog.askdirectory()
            if d:
                var.set(d)

        # 支持格式说明
        help_box = ttk.LabelFrame(frm, text=tr('help_frame'), padding=8)
        help_box.grid(row=0, column=0, columnspan=3, sticky='ew', pady=(0, 8))
        ttk.Label(help_box, text=tr('help'), justify=tk.LEFT, foreground='#333333').pack(anchor='w')

        ttk.Label(frm, text=tr('src_dir')).grid(row=1, column=0, sticky='w', pady=4)
        ttk.Entry(frm, textvariable=src_var, width=70).grid(row=1, column=1, sticky='ew', pady=4)
        ttk.Button(frm, text=tr('browse'), command=lambda: pick_dir(src_var)).grid(row=1, column=2, pady=4)

        ttk.Label(frm, text=tr('dst_dir')).grid(row=2, column=0, sticky='w', pady=4)
        ttk.Entry(frm, textvariable=dst_var, width=70).grid(row=2, column=1, sticky='ew', pady=4)
        ttk.Button(frm, text=tr('browse'), command=lambda: pick_dir(dst_var)).grid(row=2, column=2, pady=4)

        frm.columnconfigure(1, weight=1)

        btn_frame = ttk.Frame(frm)
        btn_frame.grid(row=3, column=0, columnspan=3, pady=10)
        btn_start = ttk.Button(btn_frame, text=tr('start'))
        btn_start.pack(side=tk.LEFT, padx=6)
        btn_cancel = ttk.Button(btn_frame, text=tr('cancel'), state=tk.DISABLED)
        btn_cancel.pack(side=tk.LEFT, padx=6)

        pb = ttk.Progressbar(frm, mode='determinate')
        pb.grid(row=4, column=0, columnspan=3, sticky='ew', pady=4)
        status = tk.StringVar(value=tr('ready'))
        ttk.Label(frm, textvariable=status).grid(row=5, column=0, columnspan=3, sticky='w')

        log_box = tk.Text(frm, height=18, wrap=tk.WORD)
        log_box.grid(row=6, column=0, columnspan=3, sticky='nsew', pady=6)
        scroll = ttk.Scrollbar(frm, command=log_box.yview)
        scroll.grid(row=6, column=3, sticky='ns')
        log_box.config(yscrollcommand=scroll.set)
        frm.rowconfigure(6, weight=1)

        def log(msg):
            msg_queue.put(('log', str(msg)))

        def worker():
            ok = run_conversion(
                Path(src_var.get()), Path(dst_var.get()),
                log=log,
                progress=lambda i, t, s: msg_queue.put(('progress', (i, t, s))),
                should_stop=lambda: running['cancel'],
            )
            msg_queue.put(('done', ok))

        def start():
            if running['flag']:
                return
            src, dst = src_var.get().strip(), dst_var.get().strip()
            if not src or not Path(src).is_dir():
                messagebox.showerror(tr('err'), tr('err_src'))
                return
            if not dst:
                messagebox.showerror(tr('err'), tr('err_dst'))
                return
            if Path(dst).resolve() == Path(src).resolve():
                messagebox.showerror(tr('err'), tr('err_same'))
                return
            running['flag'] = True
            running['cancel'] = False
            btn_start.config(state=tk.DISABLED)
            btn_cancel.config(state=tk.NORMAL)
            log_box.delete('1.0', tk.END)
            threading.Thread(target=worker, daemon=True).start()

        def cancel():
            running['cancel'] = True
            log(tr('canceling'))

        btn_start.config(command=start)
        btn_cancel.config(command=cancel)

        def poll():
            try:
                while True:
                    kind, val = msg_queue.get_nowait()
                    if kind == 'log':
                        log_box.insert(tk.END, val + '\n')
                        log_box.see(tk.END)
                    elif kind == 'progress':
                        i, t, s = val
                        pb['maximum'] = max(t, 1)
                        pb['value'] = i
                        status.set(f'{i}/{t} — {s}')
                    elif kind == 'done':
                        running['flag'] = False
                        btn_start.config(state=tk.NORMAL)
                        btn_cancel.config(state=tk.DISABLED)
                        status.set(tr('done') if val else tr('cancelled'))
                        messagebox.showinfo(tr('done'), tr('msg_done') if val else tr('msg_cancelled'))
            except queue.Empty:
                pass
            root.after(100, poll)

        root.protocol('WM_DELETE_WINDOW', lambda: (cancel() if running['flag'] else None, root.destroy()))
        poll()

    root.mainloop()


def main():
    ap = argparse.ArgumentParser(description='AllToMarkdown')
    ap.add_argument('--source', help='源目录')
    ap.add_argument('--target', help='目标目录')
    ap.add_argument('--headless', action='store_true', help='无界面命令行模式')
    args = ap.parse_args()
    if args.headless:
        if not args.source or not args.target:
            ap.error('命令行模式需要 --source 和 --target')
        run_conversion(Path(args.source), Path(args.target))
    else:
        launch_gui()


if __name__ == '__main__':
    main()
