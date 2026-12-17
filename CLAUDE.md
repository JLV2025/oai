# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## 当前状态

- 本目录 `F:\projects\oai` 是 2026-12-17 新建的空项目：尚无代码、构建配置，也还不是 git 仓库。
- 项目用途与技术栈尚未确定。确定后请在本文件补充「项目概述」「常用命令（构建/运行/测试）」「架构」三节，不要凭空编写。

## 工作区上下文

- 本目录位于多项目工作区 `F:\projects` 下，继承上级的 OpenWolf 上下文管理规则：
  - `F:\projects\CLAUDE.md` 引入 OpenWolf 协议（正文在 `F:\projects\.wolf\OPENWOLF.md`）
  - `F:\projects\.claude\rules\openwolf.md` 为项目规则摘要
- 目前 `.wolf/` 数据（`anatomy.md`、`cerebrum.md`、`memory.md`、`buglog.json`）位于上级目录 `F:\projects\.wolf\`；若本项目以后建立自己的 `.wolf/`，以项目内为准。

## 约定

- 对话、注释、文档统一使用简体中文，专业术语和缩写保留原文。
- 代码注释是硬性要求：公共类型/方法写 XML 文档注释，业务规则写行内注释，不要以"代码自解释"为由省略注释。
- 结论优先，过程简述。
