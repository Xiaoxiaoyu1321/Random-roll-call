# -*- coding: utf-8 -*-
"""隐藏入口的点击计数(与 Qt 无关,便于单测)。

关于页里藏着统计页的入口:先点标题「关于此软件」若干次,再点版本那一行若干次。
顺序错了就从零开始,避免零散误点也能凑齐次数。
"""


class ClickSequence:
    """两段式点击序列:先 hit_first() 若干次,再 hit_second() 若干次。"""

    def __init__(self, first_steps=10, second_steps=5):
        if first_steps < 1 or second_steps < 1:
            raise ValueError('两段点击次数都必须 >= 1')
        self.first_steps = first_steps
        self.second_steps = second_steps
        self._first_done = 0
        self._second_done = 0

    def reset(self):
        self._first_done = 0
        self._second_done = 0

    def hit_first(self):
        """记录一次第一段点击;返回是否刚好达成第一段。"""
        if self._first_done >= self.first_steps:
            return False
        self._first_done += 1
        self._second_done = 0
        return self._first_done == self.first_steps

    def hit_second(self):
        """记录一次第二段点击;返回是否完成整段序列(完成即自动归零)。"""
        if self._first_done < self.first_steps:
            # 顺序不对:第二段过早点击,整体重来
            self.reset()
            return False
        self._second_done += 1
        if self._second_done >= self.second_steps:
            self.reset()
            return True
        return False

    @property
    def unlocked(self):
        """第一段是否已完成(进入第二段阶段)。"""
        return self._first_done >= self.first_steps

    @property
    def progress(self):
        """当前进度 (第一段已点次数, 第二段已点次数),便于调试。"""
        return self._first_done, self._second_done
