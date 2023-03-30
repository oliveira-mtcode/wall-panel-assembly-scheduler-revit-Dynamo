#!/usr/bin/env python
# -*- coding: utf-8 -*-

from __future__ import print_function

import os
import json
import datetime


def load_config(config_path):
    if not os.path.exists(config_path):
        raise IOError('Config not found: {0}'.format(config_path))
    with open(config_path, 'r') as fp:
        return json.load(fp)


def ensure_directory(dir_path):
    if not os.path.exists(dir_path):
        os.makedirs(dir_path)


def expand_path_variables(path_value):
    if not isinstance(path_value, str):
        return path_value
    documents = os.path.join(os.path.expanduser('~'), 'Documents')
    now_token = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
    expanded = path_value.replace('${DOCUMENTS}', documents).replace('${DATETIME}', now_token)
    return os.path.expandvars(expanded)





