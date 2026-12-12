import os
import gettext
import FreeSimpleGUI as sg
import matplotlib.font_manager as fontman
import pandas as pd
import locale

from utils import certificate



def ui_languages():
    # On Linux and macOS gettext picks the language from LANGUAGE, LC_ALL,
    # LC_MESSAGES or LANG by itself. Where none is set (usually Windows),
    # ask the OS for its locale instead.
    if any(os.environ.get(var) for var in ('LANGUAGE', 'LC_ALL', 'LC_MESSAGES', 'LANG')):
        return None
    try:
        locale.setlocale(locale.LC_ALL, '')
    except locale.Error:
        return None
    lang = locale.getlocale()[0]
    return [lang] if lang else None


gt = gettext.translation('main', localedir=os.path.join(os.path.dirname(os.path.abspath(__file__)), 'locale'),
                         languages=ui_languages(), fallback=True)
gt.install()

font_list = sorted(fontman.findSystemFonts(fontpaths=None, fontext='ttf'))

col_left = [[sg.Text(_('Certificate model image')), sg.Input(key='path_model'),
             sg.FileBrowse(_('Search'), target='path_model',
                           file_types=((_('JPG images'), '*.jpg'), (_('PNG images'), '*.png'),))],
            [sg.Text(_('Input sheet')), sg.Input(key='path_sheet'),
             sg.FileBrowse(_('Search'), target='path_sheet')],
            [sg.Text(_('Certificate text')), sg.Multiline(key='certificate_text'),
             sg.In(key='color', visible=False), sg.ColorChooserButton(_('Text color'), target='color')],
            [sg.Text(_('Font')), sg.Combo(font_list, key='font', readonly=True, default_value=font_list[0])],
            [sg.Text(_('Font size')), sg.Slider(range=(12, 172), orientation='h', size=(48, 20),
                                                change_submits=True, key='slider_font')],
            [sg.Text(_('Line spacing')), sg.Slider(range=(1, 50), orientation='h', size=(44, 20),
                                                   default_value=10.0,
                                                   change_submits=True, key='slider_linespacing')],
            [sg.Text(_('Text alignment')), sg.Radio(_('Left'), "alignment", key='align_left'),
             sg.Radio(_('Right'), "alignment", key='align_right'),
             sg.Radio(_('Center'), "alignment", key='align_center'),
             sg.Radio(_('Justified'), "alignment", key='align_justify', default=True), ],
            [sg.Text(_('Position X (%)')), sg.Slider(range=(1, 100), orientation='h', size=(50, 20), resolution=0.5,
                                                     change_submits=False, default_value=15.0, key='slider_x')],
            [sg.Text(_('Position Y (%)')), sg.Slider(range=(1, 100), orientation='h', size=(50, 20), resolution=0.5,
                                                     change_submits=False, default_value=35.0, key='slider_y')],
            [sg.Text(_('Width (%)')), sg.Slider(range=(1, 100), orientation='h', default_value=70.0,
                                                size=(51, 20), resolution=0.5,
                                                change_submits=False, key='width')],
            [sg.Text(_('Output folder')), sg.Input(key='path_output'),
             sg.FolderBrowse(_('Search'), target='path_output')],
            ]

col_right = [[sg.Text(_('Preview:'))],
             [sg.Image(data='', size=(400, 309), key='preview')]]

layout = [
    [sg.Column(col_left), sg.Column(col_right)],
    [sg.Button(_('Generate'), key='Generate'), sg.Button(_('Close'), key='Close')],
]

window = sg.Window(_("Mass certificate generator")).Layout(layout)
# Event Loop

current_values = None
cache = {}

while True:
    event, values = window.Read(timeout=300)
    if current_values is None:
        current_values = values
    if event in (None, 'Close'):
        break

    path = values['path_model']
    path_data = values['path_sheet']
    path_output = values['path_output']

    alignment = [x[0].split('_')[1] for x in values.items() if 'align_' in x[0] and x[1] is True][0]
    color = values['color'].lstrip('#') if values.get('color') else '000000'
    color = tuple(int(color[i:i + 2], 16) for i in (0, 2, 4))

    if path and os.path.exists(path) and not os.path.isdir(path) and current_values != values:
        current_values = values
        if path not in cache.keys():
            cache[path] = certificate.open_image(path)

        example_data = None
        if path_data and os.path.exists(path_data) and not os.path.isdir(path_data) and path_data not in cache.keys():
            if path_data.lower().endswith('.xlsx'):
                cache[path_data] = pd.read_excel(path_data).to_dict('records')
            elif path_data.lower().endswith('.csv'):
                cache[path_data] = pd.read_csv(path_data).to_dict('records')

        if path_data in cache.keys():
            example_data = cache[path_data][0]

        im, size = certificate.generate_certificate(values['certificate_text'], cache[path].copy(), values['slider_x'],
                                                    values['slider_y'], values['width'], int(values['slider_font']),
                                                    int(values['slider_linespacing']), alignment, color, values['font'],
                                                    example_data, True)
        window['preview'].update(data=im, size=size)

    if event == 'Generate':

        if path_data and os.path.exists(path_data) and not os.path.isdir(
                path_data) and path_output and os.path.exists(path_output) and os.path.isdir(path_output):
            for i, x in enumerate(cache[path_data]):
                sg.one_line_progress_meter(_('Processing certificates'), i + 1, len(cache[path_data]), 'meter',
                                        _('Please wait...'))
                cert_data = certificate.generate_certificate(values['certificate_text'], cache[path].copy(),
                                                             values['slider_x'],
                                                             values['slider_y'], values['width'],
                                                             int(values['slider_font']),
                                                             int(values['slider_linespacing']), alignment, color,
                                                             values['font'],
                                                             x, False)
                with open(os.path.join(path_output, "{:04d}.pdf".format(i)), 'wb') as f:
                    f.write(cert_data.read())
