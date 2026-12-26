# -*- coding: utf-8 -*-
"""青雁批量工具箱 — 图片批量工具功能页。"""
from __future__ import annotations

from PySide6.QtWidgets import QCheckBox, QFileDialog, QLineEdit, QSpinBox

from app.pages.base import FunctionPage, make_combo as _combo
from engine import advanced_ops, extra_ops, ops


class ImagePage(FunctionPage):
    title = '图片工具'
    kind = 'image'
    # 擦除区域按像素定位, 动图只能处理首帧, 引擎明确不支持 gif,
    # 这里同步去掉声明, 免得放行后又被引擎判"非支持图片"。
    EXPECTED_EXTS = ('.jpg', '.jpeg', '.png', '.bmp', '.webp', '.tif', '.tiff')
    OP_HINTS = {
        '格式转换': '把图片转成 PNG / JPG / WEBP 等格式',
        '压缩': '减小图片体积（可同时限制最大宽度，按比例缩放）',
        '调整尺寸': '按宽或高等比缩放；两边都填且不锁比例则强制拉伸',
        '添加水印': '在图片指定位置印上文字（可调透明度和字号）',
        '旋转': '把图片旋转指定角度',
        '翻转': '把图片水平或垂直镜像翻转',
        '裁剪': '按「左,上,右,下」像素裁掉图片边缘',
        '颜色模式': '转成灰度 / 黑白 / RGBA 等颜色模式',
        '网格分割': '按「行,列」把一张图切成 N 块小图（九宫格等）',
        '擦除区域': '把指定矩形区域用纯色盖掉或打成马赛克（去水印/隐私）',
        '清空元数据': '抹掉 EXIF 拍摄信息（机型/GPS 位置等隐私）',
        '按目标体积(KB)压缩': '自动二分画质并按需缩图，把图片精确压到目标 KB 以内（报名/上传常用）',
        '自动裁剪白边': '自动检测并裁掉图片四周纯色空白边框',
    }
    desc = '图片批量处理：压缩/按KB控大小/尺寸/裁剪去白边/旋转/水印/格式/颜色/分割/擦除/元数据'
    OPS = ('格式转换', '压缩', '按目标体积(KB)压缩', '调整尺寸', '添加水印', '旋转', '翻转', '裁剪',
           '自动裁剪白边', '颜色模式', '网格分割', '擦除区域', '清空元数据')
    REQUIRED_FIELDS = {'擦除区域': (('erase_rect', '擦除区域坐标'),),
                       '裁剪': (('crop', '裁剪边距'),),
                       '网格分割': (('grid', '分割网格'),),
                       '添加水印': (('wm_text', '水印文字'),)}
    OP_FIELDS = {
        '格式转换': ('fmt', 'quality'),
        '压缩': ('quality', 'max_width'),
        '按目标体积(KB)压缩': ('target_kb',),
        '调整尺寸': ('width', 'height', 'keep_ratio'),
        '添加水印': ('wm_text', 'wm_pos', 'wm_opacity', 'wm_size'),
        '旋转': ('angle',),
        '翻转': ('flip',),
        '裁剪': ('crop',),
        '自动裁剪白边': ('trim_tol',),
        '颜色模式': ('color_mode',),
        '网格分割': ('grid',),
        '擦除区域': ('erase_rect', 'erase_mode', 'erase_color'),
    }

    def build_options(self, form):
        self._field(form, 'op', '操作', _combo(self.OPS))
        self._field(form, 'fmt', '目标格式',
                    _combo(('PNG', 'JPG', 'WEBP', 'BMP', 'TIFF')))
        q = QSpinBox()
        q.setRange(10, 100)
        q.setValue(85)
        self._field(form, 'quality', '质量(压缩)', q)
        mw = QSpinBox()
        mw.setRange(0, 20000)
        mw.setValue(0)
        mw.setToolTip('最大宽度, 0=不限')
        self._field(form, 'max_width', '最大宽度', mw)
        tkb = QSpinBox()
        tkb.setRange(10, 51200)
        tkb.setValue(200)
        self._field(form, 'target_kb', '目标上限(KB)', tkb)
        ttol = QSpinBox()
        ttol.setRange(0, 100)
        ttol.setValue(18)
        ttol.setToolTip('颜色容差，越大越宽松')
        self._field(form, 'trim_tol', '边框容差', ttol)
        w = QSpinBox()
        w.setRange(0, 20000)
        self._field(form, 'width', '宽', w)
        h = QSpinBox()
        h.setRange(0, 20000)
        h.setToolTip('(0=按比例)')
        self._field(form, 'height', '高', h)
        self._field(form, 'keep_ratio', '', QCheckBox('锁定比例'))
        self._widgets['keep_ratio'].setChecked(True)
        self._field(form, 'angle', '角度(旋转)',
                    _combo(('-90', '-180', '90', '180', '270')))
        self._field(form, 'flip', '翻转方向', _combo(('水平', '垂直')))
        cr = QLineEdit()
        cr.setPlaceholderText('左,上,右,下 像素')
        self._field(form, 'crop', '裁剪边距', cr)
        self._field(form, 'color_mode', '颜色模式', _combo(('灰度', '黑白', 'RGBA')))
        g = QLineEdit()
        g.setPlaceholderText('行,列 如 3,3')
        self._field(form, 'grid', '分割网格', g)
        er = QLineEdit()
        er.setPlaceholderText('x,y,宽,高 像素')
        self._field(form, 'erase_rect', '擦除区域', er)
        self._field(form, 'erase_mode', '擦除方式', _combo(('纯色', '马赛克')))
        self._color_field(form, 'erase_color', '擦除颜色', default='#FFFFFF', placeholder='#FFFFFF')
        self._field(form, 'wm_text', '水印文字', QLineEdit())
        self._field(form, 'wm_pos', '水印位置',
                    _combo(('右下', '中下', '左下', '右中', '居中', '左中',
                            '右上', '中上', '左上')))
        wo = QSpinBox()
        wo.setRange(5, 100)
        wo.setValue(60)
        self._field(form, 'wm_opacity', '透明%', wo)
        ws_ = QSpinBox()
        ws_.setRange(8, 500)
        ws_.setValue(24)
        self._field(form, 'wm_size', '水印字号', ws_)
        self._dir_field(form, 'out_dir', '输出目录',
                        placeholder='留空=就地输出(原文件保留)',
                        btn_text='输出到…', slot=self.pick_out)
        self.ext_edit.setText('.jpg,.jpeg,.png,.bmp,.webp,.tif,.tiff')

    def pick_out(self):
        d = QFileDialog.getExistingDirectory(self, '选择输出目录')
        if d:
            self._widgets['out_dir'].setText(d)

    def collect_options(self):
        op = self._widgets['op'].currentText()
        op_map = {'格式转换': 'convert', '压缩': 'compress',
                  '按目标体积(KB)压缩': 'compress_kb',
                  '调整尺寸': 'resize', '添加水印': 'watermark',
                  '旋转': 'rotate', '翻转': 'flip', '裁剪': 'crop',
                  '自动裁剪白边': 'trim_border',
                  '颜色模式': 'color', '网格分割': 'split',
                  '擦除区域': 'erase', '清空元数据': 'strip'}
        pos_map = {'右下': 'br', '中下': 'bc', '左下': 'bl', '右中': 'cr',
                   '居中': 'cc', '左中': 'cl', '右上': 'tr', '中上': 'tc',
                   '左上': 'tl'}
        o = {'op': op_map.get(op, ''), 'op_name': op}
        if op == '格式转换':
            o['format'] = self._widgets['fmt'].currentText()
            o['quality'] = self._widgets['quality'].value()
        elif op == '压缩':
            o['quality'] = self._widgets['quality'].value()
            o['max_width'] = self._widgets['max_width'].value()
        elif op == '按目标体积(KB)压缩':
            o['target_kb'] = self._widgets['target_kb'].value()
        elif op == '自动裁剪白边':
            o['trim_tol'] = self._widgets['trim_tol'].value()
        elif op == '调整尺寸':
            o['width'] = self._widgets['width'].value()
            o['height'] = self._widgets['height'].value()
            o['keep_ratio'] = self._widgets['keep_ratio'].isChecked()
        elif op == '添加水印':
            o['wm_text'] = self._widgets['wm_text'].text() or '青雁'
            o['wm_pos'] = pos_map.get(self._widgets['wm_pos'].currentText(), 'br')
            o['wm_opacity'] = self._widgets['wm_opacity'].value()
            o['wm_size'] = self._widgets['wm_size'].value()
        elif op == '旋转':
            o['angle'] = self._widgets['angle'].currentText()
        elif op == '翻转':
            o['flip'] = self._widgets['flip'].currentText()
        elif op == '裁剪':
            o['crop'] = self._widgets['crop'].text()
        elif op == '颜色模式':
            o['color_mode'] = self._widgets['color_mode'].currentText()
        elif op == '网格分割':
            o['grid'] = self._widgets['grid'].text()
        elif op == '擦除区域':
            o['erase_rect'] = self._widgets['erase_rect'].text()
            o['erase_mode'] = self._widgets['erase_mode'].currentText()
            o['erase_color'] = self._widgets['erase_color'].text()
        if 'out_dir' in self._widgets:
            o['out_dir'] = self._widgets['out_dir'].text().strip()
        return o

    def processor(self):
        key = self.collect_options().get('op')
        if key == 'erase':
            return advanced_ops.image_erase
        if key == 'compress_kb':
            return extra_ops.image_compress_to_kb
        if key == 'trim_border':
            return extra_ops.image_trim_border
        return ops.process_image
