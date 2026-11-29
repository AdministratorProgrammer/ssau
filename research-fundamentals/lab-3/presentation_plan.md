# План доклада (задание 3.1, часть 1)

**Статья:** Yuejia Liang, Jianjun Chen, Run Guo, Kaiwen Shen, Hui Jiang, Man Hou,
Yue Yu, Haixin Duan. *Internet’s Invisible Enemy: Detecting and Measuring Web Cache
Poisoning in the Wild*. ACM CCS 2024.

**Формат:** 12 слайдов, ~8 минут, язык презентации — английский.
Ограничиваемся одним методом (HCache) и одним экспериментом (сканирование
Tranco Top 1 000), чтобы не пострадала целостность повествования.

## 1. Introduction — why poisoning scales (слайды 3–4, ~1:20)

1.1 Problem and research gap — слайд 3
1.2 Threat model: cache key vs. non-key HTTP fields — слайд 4

## 2. Materials and methods — HCache (слайды 5–7, ~2:20)

2.1 Research questions and core idea: mutate what the cache ignores — слайд 5
2.2 Three modules of the pipeline — слайд 6
2.3 Three-request detection and false-positive filtering — слайд 7

## 3. Experimental studies — Internet-wide measurement (слайды 8–10, ~2:30)

3.1 From 1,000 seeds to 51,596 test URLs — слайд 8
3.2 Scale of the threat and attack-vector distribution — слайд 9
3.3 Rank and HTTP/2: where the risk persists — слайд 10

## 4. Discussion of results — impact and defenses (слайд 11, ~1:10)

4.1 DoS, XSS, arbitrary URL redirection — слайд 11
4.2 Mitigation and responsible disclosure — слайд 11

## 5. Conclusion (слайд 12, ~0:40)

5.1 Three takeaways and audience question — слайд 12
5.2 Thanks / Q&A — слайд 12

Служебные слайды: титульный — 1, содержание — 2.
Полный текст выступления (spoken notes) вставлен в заметки каждого слайда PPTX.
