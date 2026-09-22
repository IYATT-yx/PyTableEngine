'''
file: config.py
description: 配置管理器
author: IYATT-yx
copyright: Copyright (c) 2026 IYATT-yx.
           Licensed under the MIT License. See LICENSE file in the project root for full license information.
'''
import configparser
import os
from pathlib import Path

from core import constants

class Config:
    '''统一配置管理器'''

    def __init__(self, configFile: Path=constants.Path.configFile):
        self.configFile = configFile
        self.config = configparser.ConfigParser()
        self.loadConfig()

    def loadConfig(self):
        '''加载配置文件，不存在则自动生成初始模板'''
        if self.configFile.exists():
            self.config.read(self.configFile, encoding='utf-8')
        else:
            self.generateDefaultConfig()

    def generateDefaultConfig(self):
        '''自动生成默认 config.ini'''
        os.makedirs(self.configFile.parent, exist_ok=True)

        self.config['pip'] = {
            'pypi': constants.Site.pypi,
            'proxy': ''
        }
        self.config['market'] = {
            'repo_index': '',
            'proxy': ''
        }
        self.config[constants.Config.disabledPlugins] = {}
        self.save()

    def save(self):
        '''持久化保存至 config.ini'''
        with open(self.configFile, 'w', encoding='utf-8') as f:
            self.config.write(f)

    def getCleanOption(self, section, option):
        '''安全获取配置项：自动去除首尾空格，若为空或全空格则返回 None'''
        if self.config.has_section(section) and option in self.config[section]:
            val = self.config[section][option].strip()
            return val if val else None
        return None

    def getDisabledPlugins(self):
        '''获取被禁用的插件字典列表'''
        if self.config.has_section(constants.Config.disabledPlugins):
            return dict(self.config.items(constants.Config.disabledPlugins))
        return {}

    def setDisabledPlugins(self, pluginId:str, isDisabled:bool):
        '''设置插件禁用状态'''
        if not self.config.has_section(constants.Config.disabledPlugins):
            self.config.add_section(constants.Config.disabledPlugins)

        if isDisabled:
            self.config.set(constants.Config.disabledPlugins, pluginId, 'true')
        else:
            self.config.remove_option(constants.Config.disabledPlugins, pluginId)

        self.save()