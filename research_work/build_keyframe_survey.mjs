import fs from "node:fs/promises";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const outputDir = "/Users/zhaoliangjie/Documents/keyframe_selection/outputs/video_keyframe_selection_survey";
await fs.mkdir(outputDir, { recursive: true });

const papers = [
  {
    date: "2024-03-01",
    title: "TempCompass: Do Video LLMs Really Understand Videos?",
    authors: "Yuanxin Liu et al.",
    source: "arXiv",
    type: "Benchmark / temporal reasoning",
    category: "Benchmark and evaluation",
    granularity: "video-level temporal aspects",
    taskAware: "No",
    trainingFree: "N/A",
    relevance: "Medium",
    datasets: "TempCompass; evaluates 8 Video LLMs and 3 Image LLMs",
    method: "Builds conflicting videos that share static content but differ in temporal aspects; uses diverse task formats and LLM-based evaluation.",
    contribution: "Shows single-frame bias and weak temporal perception in current Video LLMs.",
    insight: "Good motivation for fine-grained frame selection: keyframes must preserve temporal changes, not just static semantic similarity.",
    limitation: "Evaluation benchmark, not a frame selector.",
    url: "https://arxiv.org/abs/2403.00476",
    code: "https://github.com/llyx97/TempCompass",
    notes: "Useful as a diagnostic benchmark for temporal evidence loss."
  },
  {
    date: "2024-03-25",
    title: "Understanding Long Videos with Multimodal Language Models",
    authors: "Kanchana Ranasinghe et al.",
    source: "arXiv",
    type: "Long-video framework / analysis",
    category: "Long-video understanding",
    granularity: "object-centric textual cues",
    taskAware: "Partly",
    trainingFree: "Yes",
    relevance: "Medium",
    datasets: "Long-video understanding benchmarks; robotics-domain tasks",
    method: "Injects video-specific object-centric information extracted by off-the-shelf vision tools into an LLM framework through natural language.",
    contribution: "Finds that LLM world knowledge can mask weak visual grounding, motivating more reliable visual evidence extraction.",
    insight: "A selector can combine frame evidence with object/action/OCR textual traces, instead of relying on raw frames only.",
    limitation: "Not directly optimizing keyframe choice; uses tool-extracted textual abstraction.",
    url: "https://arxiv.org/abs/2403.16998",
    code: "",
    notes: "Good background for why naive video evidence can be insufficient."
  },
  {
    date: "2024-04-08",
    title: "MA-LMM: Memory-Augmented Large Multimodal Model for Long-Term Video Understanding",
    authors: "Bo He et al.",
    source: "arXiv",
    type: "Memory-augmented Video MLLM",
    category: "Memory and compression",
    granularity: "online memory bank",
    taskAware: "No",
    trainingFree: "Plug-in memory bank",
    relevance: "Medium",
    datasets: "Long-video understanding, video QA, video captioning datasets",
    method: "Processes videos online and stores past video information in a memory bank to avoid exceeding context length.",
    contribution: "Shows memory-bank design can extend temporal horizon without feeding all frames.",
    insight: "Fine-grained selector can operate over stored memories first, then retrieve high-resolution evidence frames.",
    limitation: "Memory update is not explicitly query-conditioned frame selection.",
    url: "https://arxiv.org/abs/2404.05726",
    code: "https://boheumd.github.io/MA-LMM/",
    notes: "Memory methods are natural baselines for long-video keyframe selection."
  },
  {
    date: "2024-04-26",
    title: "MovieChat+: Question-aware Sparse Memory for Long Video Question Answering",
    authors: "Enxin Song et al.",
    source: "arXiv",
    type: "Question-aware sparse memory",
    category: "Memory and compression",
    granularity: "sparse memory tokens",
    taskAware: "Yes",
    trainingFree: "Mostly zero-shot framework",
    relevance: "High",
    datasets: "MovieChat-1K; temporal grounding labels; manual annotations",
    method: "Uses an Atkinson-Shiffrin-style memory mechanism with sparse question-aware memory for long-video QA.",
    contribution: "Early strong example of question-conditioned memory compression for long videos.",
    insight: "Question-aware sparse memory can be combined with explicit keyframe retrieval as a two-stage selector.",
    limitation: "Memory abstraction can lose fine-grained visual details needed by grounding tasks.",
    url: "https://arxiv.org/abs/2404.17176",
    code: "https://github.com/rese1f/MovieChat",
    notes: "The abstract/project also references the MovieChat system and MovieChat-1K benchmark."
  },
  {
    date: "2024-05-14",
    title: "CinePile: A Long Video Question Answering Dataset and Benchmark",
    authors: "Ruchit Rawal et al.",
    source: "arXiv",
    type: "Benchmark / dataset",
    category: "Benchmark and evaluation",
    granularity: "long-form movie evidence",
    taskAware: "N/A",
    trainingFree: "N/A",
    relevance: "Medium",
    datasets: "CinePile: 305K MCQs over long-form video",
    method: "Creates long-form QA requiring visual, multimodal, temporal, human-object, and event reasoning.",
    contribution: "Targets authentic long-form comprehension where random few-frame shortcuts are less reliable.",
    insight: "Useful evaluation source for proving that selected frames capture multi-event evidence.",
    limitation: "Benchmark only; MCQA format can still under-test open-ended evidence fidelity.",
    url: "https://arxiv.org/abs/2405.08813",
    code: "",
    notes: "Later NeuS-QA reports gains on CinePile."
  },
  {
    date: "2024-05-25",
    title: "Streaming Long Video Understanding with Large Language Models",
    authors: "Rui Qian et al.",
    source: "arXiv",
    type: "Streaming Video LLM",
    category: "Memory and compression",
    granularity: "question-related historical memories",
    taskAware: "Yes",
    trainingFree: "No",
    relevance: "High",
    datasets: "Long video benchmarks",
    method: "Uses memory-propagated streaming encoding and adaptive memory selection to keep a constant number of question-related video tokens.",
    contribution: "Decouples video extraction from question answering so different queries can select different memories.",
    insight: "A fine-grained method can select from temporal memories, then drill down to frames around relevant memory timestamps.",
    limitation: "Selects memory representations rather than explicit human-interpretable keyframes.",
    url: "https://arxiv.org/abs/2405.16009",
    code: "",
    notes: "Strong conceptual predecessor for query-conditioned selection."
  },
  {
    date: "2024-05-31",
    title: "Video-MME: The First-Ever Comprehensive Evaluation Benchmark of Multi-modal LLMs in Video Analysis",
    authors: "Chaoyou Fu et al.",
    source: "arXiv",
    type: "Benchmark",
    category: "Benchmark and evaluation",
    granularity: "short / medium / long video QA",
    taskAware: "N/A",
    trainingFree: "N/A",
    relevance: "Medium",
    datasets: "Video-MME: 900 videos, 254 hours, 2700 QA pairs; frames, subtitles, audios",
    method: "Evaluates diverse video types, durations up to 1 hour, and multimodal inputs.",
    contribution: "Became one of the core evaluation benchmarks for keyframe selection papers.",
    insight: "Use with and without subtitles/audio to show whether frame selection alone is sufficient.",
    limitation: "Benchmark; multiple-choice accuracy can hide weak evidence localization.",
    url: "https://arxiv.org/abs/2405.21075",
    code: "https://video-mme.github.io",
    notes: "Most 2025-2026 selectors report Video-MME."
  },
  {
    date: "2024-06-06",
    title: "MLVU: Benchmarking Multi-task Long Video Understanding",
    authors: "Junjie Zhou et al.",
    source: "arXiv",
    type: "Benchmark",
    category: "Benchmark and evaluation",
    granularity: "multi-task long video",
    taskAware: "N/A",
    trainingFree: "N/A",
    relevance: "Medium",
    datasets: "MLVU; movies, surveillance, egocentric, cartoons, games",
    method: "Introduces diverse long-video tasks and evaluates 23 MLLMs across durations and video genres.",
    contribution: "Shows severe degradation on longer videos and highlights context length and image-understanding as bottlenecks.",
    insight: "Good benchmark for testing whether selected frames preserve cross-event context.",
    limitation: "Benchmark, not a selector.",
    url: "https://arxiv.org/abs/2406.04264",
    code: "",
    notes: "Frequently used by LongVU, GenS, Q-Frame, EFS, ReQuest, etc."
  },
  {
    date: "2024-06-11",
    title: "VideoLLaMA 2: Advancing Spatial-Temporal Modeling and Audio Understanding in Video-LLMs",
    authors: "Zesen Cheng et al.",
    source: "arXiv",
    type: "Video LLM",
    category: "Base Video-LLM",
    granularity: "sampled frames plus audio branch",
    taskAware: "No",
    trainingFree: "No",
    relevance: "Low",
    datasets: "MC-VQA, OE-VQA, video captioning, AQA/OE-AVQA",
    method: "Adds a Spatial-Temporal Convolution connector and an Audio Branch to strengthen video/audio understanding.",
    contribution: "Representative open-source Video LLM baseline with stronger temporal/audio modeling.",
    insight: "Useful downstream backbone for testing plug-and-play keyframe selectors.",
    limitation: "Does not focus on adaptive query-specific frame selection.",
    url: "https://arxiv.org/abs/2406.07476",
    code: "https://github.com/DAMO-NLP-SG/VideoLLaMA2",
    notes: "Good baseline model row rather than selector row."
  },
  {
    date: "2024-06-12",
    title: "LVBench: An Extreme Long Video Understanding Benchmark",
    authors: "Weihan Wang et al.",
    source: "arXiv",
    type: "Benchmark",
    category: "Benchmark and evaluation",
    granularity: "hour-scale video tasks",
    taskAware: "N/A",
    trainingFree: "N/A",
    relevance: "Medium",
    datasets: "LVBench",
    method: "Creates tasks for long-term memory and information extraction over very long videos.",
    contribution: "Exposes failure of current multimodal models on extreme long-video comprehension.",
    insight: "Useful stress test for adaptive budget allocation across long temporal spans.",
    limitation: "Benchmark only.",
    url: "https://arxiv.org/abs/2406.08035",
    code: "https://lvbench.github.io",
    notes: "Pairs well with Video-MME/MLVU in evaluation."
  },
  {
    date: "2024-06-12",
    title: "Flash-VStream: Memory-Based Real-Time Understanding for Long Video Streams",
    authors: "Haoji Zhang et al.",
    source: "arXiv",
    type: "Streaming Video LLM",
    category: "Memory and compression",
    granularity: "stream memory",
    taskAware: "Partly",
    trainingFree: "No",
    relevance: "Medium",
    datasets: "VStream-QA; existing video understanding benchmarks",
    method: "Simulates human memory to process extremely long video streams in real time and answer asynchronous user queries.",
    contribution: "Introduces online streaming setting and a memory mechanism with lower latency/VRAM.",
    insight: "Long-video keyframe selection should consider online constraints and asynchronous questions.",
    limitation: "Frame evidence selection is embedded in memory rather than exposed as keyframe list.",
    url: "https://arxiv.org/abs/2406.08085",
    code: "https://invinciblewyq.github.io/vstream-page/",
    notes: "Updated 2025 version appears as Flash-VStream: Efficient Real-Time Understanding for Long Video Streams."
  },
  {
    date: "2024-06-24",
    title: "Long Context Transfer from Language to Vision",
    authors: "Peiyuan Zhang et al.",
    source: "arXiv",
    type: "Long-context LMM / LongVA",
    category: "Long-context backbone",
    granularity: "dense frames / many visual tokens",
    taskAware: "No",
    trainingFree: "No video training for transfer claim",
    relevance: "Medium",
    datasets: "V-NIAH; Video-MME",
    method: "Extends the language backbone context length so LMMs can process thousands of frames / hundreds of thousands of visual tokens.",
    contribution: "Shows more frames can improve long-video performance, but at context and compute cost.",
    insight: "Important counterpoint: instead of selecting fewer frames, scale context; selector should compare against dense-frame long-context backbones.",
    limitation: "Processing many frames remains expensive and not task selective.",
    url: "https://arxiv.org/abs/2406.16852",
    code: "https://github.com/EvolvingLMMs-Lab/LongVA",
    notes: "LongVA is a strong baseline for long-context visual input."
  },
  {
    date: "2024-06-30",
    title: "Hierarchical Memory for Long Video QA",
    authors: "Yiqin Wang et al.",
    source: "arXiv / LOVEU Challenge @ CVPR 2024",
    type: "Challenge solution",
    category: "Memory and compression",
    granularity: "hierarchical STAR Memory",
    taskAware: "Partly",
    trainingFree: "No",
    relevance: "Medium",
    datasets: "MovieChat-1K; LOVEU Challenge Track 1",
    method: "Uses hierarchical STAR Memory from Flash-VStream and fine-tunes on video/audio data.",
    contribution: "Winner solution showing practical memory compression for long-video VQA.",
    insight: "Useful as a competitive baseline and as evidence that hierarchical memory helps.",
    limitation: "Challenge solution; less general method analysis than full papers.",
    url: "https://arxiv.org/abs/2407.00603",
    code: "https://invinciblewyq.github.io/vstream-page/",
    notes: "Relevant because it explicitly frames long-video QA as visual-token compression."
  },
  {
    date: "2024-07-03",
    title: "KeyVideoLLM: Towards Large-scale Video Keyframe Selection",
    authors: "Hao Liang et al.",
    source: "arXiv",
    type: "Keyframe selection",
    category: "Explicit frame/keyframe selection",
    granularity: "frame-level",
    taskAware: "Text-video similarity; weakly task-aware",
    trainingFree: "Yes",
    relevance: "High",
    datasets: "Video QA training/inference settings",
    method: "Selects keyframes using text-video frame similarity for efficient VideoLLM data management.",
    contribution: "Claims high compression rate, robust processing, and improved VideoQA training/inference performance.",
    insight: "Directly relevant baseline for large-scale data-side keyframe selection.",
    limitation: "Text-frame similarity may miss compositional temporal evidence and downstream-task-specific clues.",
    url: "https://arxiv.org/abs/2407.03104",
    code: "",
    notes: "One of the closest 2024 papers to the proposed topic."
  },
  {
    date: "2024-07-10",
    title: "LLaVA-NeXT-Interleave: Tackling Multi-image, Video, and 3D in Large Multimodal Models",
    authors: "Feng Li et al.",
    source: "arXiv",
    type: "Interleaved LMM",
    category: "Base Video-LLM",
    granularity: "multi-frame interleaved input",
    taskAware: "No",
    trainingFree: "No",
    relevance: "Low",
    datasets: "M4-Instruct; LLaVA-Interleave Bench; video and 3D benchmarks",
    method: "Unifies multi-image, multi-frame/video, multi-view/3D, and multi-patch scenarios via interleaved data format.",
    contribution: "Provides a strong open LMM family for video/multi-frame benchmarks.",
    insight: "Useful as a backbone where an external selector supplies better frame combinations.",
    limitation: "Frame selection itself remains outside the main contribution.",
    url: "https://arxiv.org/abs/2407.07895",
    code: "https://github.com/LLaVA-VL/LLaVA-NeXT",
    notes: "LLaVA family is common in selector experiments."
  },
  {
    date: "2024-07-22",
    title: "LongVideoBench: A Benchmark for Long-context Interleaved Video-Language Understanding",
    authors: "Haoning Wu et al.",
    source: "arXiv",
    type: "Benchmark",
    category: "Benchmark and evaluation",
    granularity: "referred-context QA",
    taskAware: "N/A",
    trainingFree: "N/A",
    relevance: "High",
    datasets: "LongVideoBench: 3763 videos, 6678 questions, 17 categories",
    method: "Introduces referring reasoning where a query points to relevant video context and requires reasoning over that context.",
    contribution: "Directly emphasizes retrieval of detailed multimodal information from long inputs.",
    insight: "Excellent benchmark for query-relevant frame selection because the task includes referred context.",
    limitation: "Evaluation benchmark; mostly multiple choice.",
    url: "https://arxiv.org/abs/2407.15754",
    code: "",
    notes: "Core benchmark used by many 2025-2026 frame selectors."
  },
  {
    date: "2024-07-22",
    title: "SlowFast-LLaVA: A Strong Training-Free Baseline for Video Large Language Models",
    authors: "Mingze Xu et al.",
    source: "arXiv",
    type: "Training-free Video LLM baseline",
    category: "Token/frame compression baseline",
    granularity: "slow high-detail frames + fast pooled frames",
    taskAware: "No",
    trainingFree: "Yes",
    relevance: "Medium",
    datasets: "Wide range of video tasks",
    method: "Uses a two-stream SlowFast input design: low-rate spatially detailed pathway and high-rate spatially pooled pathway.",
    contribution: "Strong training-free baseline balancing spatial detail and temporal coverage.",
    insight: "A fine-grained selector can learn/adapt which pathway deserves budget per query.",
    limitation: "Sampling rates and pathways are not query-conditioned.",
    url: "https://arxiv.org/abs/2407.15841",
    code: "https://github.com/apple/ml-slowfast-llava",
    notes: "Good baseline for simple-yet-strong token allocation."
  },
  {
    date: "2024-08-06",
    title: "LLaVA-OneVision: Easy Visual Task Transfer",
    authors: "Bo Li et al.",
    source: "arXiv",
    type: "Open LMM",
    category: "Base Video-LLM",
    granularity: "single/multi-image/video transfer",
    taskAware: "No",
    trainingFree: "No",
    relevance: "Low",
    datasets: "Single-image, multi-image, and video benchmarks",
    method: "Consolidates data/model/visual representation improvements to transfer image abilities to videos.",
    contribution: "Widely used open-source backbone in long-video and selection papers.",
    insight: "Plug-and-play selectors often evaluate on LLaVA-OneVision variants.",
    limitation: "Does not solve task-aware keyframe selection itself.",
    url: "https://arxiv.org/abs/2408.03326",
    code: "https://github.com/LLaVA-VL/LLaVA-NeXT",
    notes: "FRAG and pruning methods commonly use LLaVA-OneVision as a backbone."
  },
  {
    date: "2024-09-05",
    title: "TC-LLaVA: Rethinking the Transfer from Image to Video Understanding with Temporal Considerations",
    authors: "Mingze Gao et al.",
    source: "arXiv",
    type: "Temporal-aware LLaVA adaptation",
    category: "Base Video-LLM",
    granularity: "frame-wise attention and temporal RoPE",
    taskAware: "No",
    trainingFree: "No",
    relevance: "Low",
    datasets: "Video understanding benchmarks",
    method: "Introduces Temporal-Aware Dual RoPE and Frame-wise Block Causal Attention Mask.",
    contribution: "Improves temporal modeling in the LLM core, not just visual projector.",
    insight: "Frame selection and temporal-position modeling should be co-designed; selected frames still need temporal coordinates.",
    limitation: "No explicit frame selection module.",
    url: "https://arxiv.org/abs/2409.03206",
    code: "",
    notes: "Useful architecture reference for preserving temporal order after selection."
  },
  {
    date: "2024-09-22",
    title: "Video-XL: Extra-Long Vision Language Model for Hour-Scale Video Understanding",
    authors: "Yan Shu et al.",
    source: "arXiv",
    type: "Hour-scale Video LMM",
    category: "Memory and compression",
    granularity: "interval visual summarization token",
    taskAware: "Dynamic compression, not query-specific",
    trainingFree: "No",
    relevance: "Medium",
    datasets: "Long-video benchmarks",
    method: "Uses Visual Summarization Tokens and dynamic compression based on information density.",
    contribution: "Processes thousands of frames on a single A100 with interval-level summarization.",
    insight: "Information-density-based interval budgeting is relevant to adaptive keyframe allocation.",
    limitation: "Fine-grained frame-level evidence can be lost inside compressed interval tokens.",
    url: "https://arxiv.org/abs/2409.14485",
    code: "",
    notes: "Predecessor to Video-XL-Pro and Video-XL-2."
  },
  {
    date: "2024-09-27",
    title: "From Seconds to Hours: Reviewing MultiModal Large Language Models on Comprehensive Long Video Understanding",
    authors: "Heqing Zou et al.",
    source: "arXiv",
    type: "Survey",
    category: "Survey",
    granularity: "survey taxonomy",
    taskAware: "N/A",
    trainingFree: "N/A",
    relevance: "Medium",
    datasets: "Summarizes long-video benchmarks and MLLM methods",
    method: "Reviews image-to-short-video-to-long-video MLLM design, training, benchmarks, and challenges.",
    contribution: "Frames long-video understanding around fine-grained spatiotemporal details, dynamic events, and long-term dependencies.",
    insight: "Useful literature-map source for introduction and related-work structure.",
    limitation: "Survey before many 2025-2026 selector papers.",
    url: "https://arxiv.org/abs/2409.18938",
    code: "",
    notes: "Good background citation."
  },
  {
    date: "2024-10-04",
    title: "Frame-Voyager: Learning to Query Frames for Video Large Language Models",
    authors: "Sicheng Yu et al.",
    source: "arXiv",
    type: "Learned frame selection",
    category: "Explicit frame/keyframe selection",
    granularity: "frame-combination selection",
    taskAware: "Yes",
    trainingFree: "No",
    relevance: "High",
    datasets: "Four VideoQA benchmarks",
    method: "Trains a selector to query informative frame combinations using Video-LLM loss-ranked frame-combination supervision.",
    contribution: "Learns to select frame combinations conditioned on textual queries and task loss.",
    insight: "Very relevant: downstream loss is a strong supervision signal for task-related keyframes.",
    limitation: "Frame-combination traversal/teacher labeling can be expensive; may struggle with very long videos.",
    url: "https://arxiv.org/abs/2410.03226",
    code: "",
    notes: "One of the most directly relevant 2024 papers."
  },
  {
    date: "2024-10-08",
    title: "Temporal Reasoning Transfer from Text to Video",
    authors: "Lei Li et al.",
    source: "arXiv",
    type: "Temporal reasoning transfer / T3",
    category: "Temporal reasoning",
    granularity: "textual temporal tasks to video",
    taskAware: "No",
    trainingFree: "No",
    relevance: "Medium",
    datasets: "TempCompass; Video-MME temporal reasoning",
    method: "Synthesizes pure-text temporal reasoning tasks and transfers temporal reasoning ability to video LLMs.",
    contribution: "Argues temporal reasoning bottleneck partly lies in the LLM's temporal concepts, not only video encoding.",
    insight: "Frame selection should preserve evidence for temporal order, but final model also needs temporal-reasoning training.",
    limitation: "Not a frame selector.",
    url: "https://arxiv.org/abs/2410.06166",
    code: "",
    notes: "Useful for explaining why keyframe selection alone may be insufficient."
  },
  {
    date: "2024-10-22",
    title: "LongVU: Spatiotemporal Adaptive Compression for Long Video-Language Understanding",
    authors: "Xiaoqian Shen et al.",
    source: "arXiv",
    type: "Adaptive token/frame compression",
    category: "Token/frame compression baseline",
    granularity: "frame filtering plus spatial token reduction",
    taskAware: "Yes",
    trainingFree: "No",
    relevance: "High",
    datasets: "Video-MME; MLVU; hour-long video tasks",
    method: "Uses DINOv2 to remove redundant frames, text-guided cross-modal query for frame feature reduction, and temporal-dependency spatial token reduction.",
    contribution: "Strong adaptive compression method for long video-language understanding.",
    insight: "Combines redundancy removal and query-guided token allocation; a direct baseline for fine-grained frame selection.",
    limitation: "Works at token compression level; interpretability of selected evidence may be weaker than explicit keyframes.",
    url: "https://arxiv.org/abs/2410.17434",
    code: "",
    notes: "Central related work."
  },
  {
    date: "2024-10-26",
    title: "Adaptive Video Understanding Agent: Enhancing efficiency with dynamic frame sampling and feedback-driven reasoning",
    authors: "Sullam Jeoung et al.",
    source: "arXiv",
    type: "Agentic frame sampling",
    category: "Agent / RAG selection",
    granularity: "query-adaptive sampled frames",
    taskAware: "Yes",
    trainingFree: "Yes / agentic",
    relevance: "High",
    datasets: "Several video understanding benchmarks",
    method: "Uses LLM tool use and self-reflective verbal reinforcement to query adaptively sampled frames in real time.",
    contribution: "Reduces frames accessed while improving reasoning.",
    insight: "Uncertainty/feedback loops can decide whether more frames are needed.",
    limitation: "Agentic inference can be costly and harder to reproduce than a deterministic selector.",
    url: "https://arxiv.org/abs/2410.20252",
    code: "",
    notes: "Good bridge to ReQuest and ProVCA."
  },
  {
    date: "2024-11-07",
    title: "HourVideo: 1-Hour Video-Language Understanding",
    authors: "Keshigeyan Chandrasegaran et al.",
    source: "arXiv",
    type: "Benchmark",
    category: "Benchmark and evaluation",
    granularity: "1-hour egocentric videos",
    taskAware: "N/A",
    trainingFree: "N/A",
    relevance: "Medium",
    datasets: "HourVideo: 500 Ego4D videos, 12976 MCQs",
    method: "Creates hour-long video-language tasks for summarization, recall, tracking, reasoning, navigation, and retrieval.",
    contribution: "Shows large gap between humans and MLLMs on hour-long multimodal understanding.",
    insight: "Adaptive frame selection must handle hour-scale sparse evidence and egocentric scene changes.",
    limitation: "Benchmark only.",
    url: "https://arxiv.org/abs/2411.04998",
    code: "https://hourvideo.stanford.edu",
    notes: "GenS reports HourVideo results."
  },
  {
    date: "2024-11-17",
    title: "TS-LLaVA: Constructing Visual Tokens through Thumbnail-and-Sampling for Training-Free Video Large Language Models",
    authors: "Tingyu Qu et al.",
    source: "arXiv",
    type: "Training-free visual token construction",
    category: "Token/frame compression baseline",
    granularity: "thumbnail image plus sampled tokens",
    taskAware: "No",
    trainingFree: "Yes",
    relevance: "Medium",
    datasets: "MVBench; MLVU; other benchmarks",
    method: "Builds a thumbnail from few equidistant frames and complements it with sampled visual tokens from all frames.",
    contribution: "Strong training-free strategy for extending image LLMs to video.",
    insight: "Thumbnail/global overview can guide finer keyframe selection or provide coverage context.",
    limitation: "Equidistant/global sampling is not query-specific.",
    url: "https://arxiv.org/abs/2411.11066",
    code: "https://github.com/tingyu215/TS-LLaVA",
    notes: "Useful low-cost baseline."
  },
  {
    date: "2024-11-23",
    title: "ReWind: Understanding Long Videos with Instructed Learnable Memory",
    authors: "Anxhelo Diko et al.",
    source: "arXiv",
    type: "Learnable memory + frame selection",
    category: "Memory and compression",
    granularity: "instruction-relevant memory plus selected high-res frames",
    taskAware: "Yes",
    trainingFree: "No",
    relevance: "High",
    datasets: "MovieChat-1K; Charades-STA",
    method: "Maintains learnable memory via read-perceive-write cycle, then uses adaptive frame selection guided by memory to enrich with high-resolution frames.",
    contribution: "Explicitly combines memory abstraction and high-resolution key moment selection.",
    insight: "Strong design pattern: coarse memory for search, high-res frames for final reasoning.",
    limitation: "Requires training learnable memory; selector depends on memory quality.",
    url: "https://arxiv.org/abs/2411.15556",
    code: "",
    notes: "Directly relevant to fine-grained keyframe refinement."
  },
  {
    date: "2024-12-20",
    title: "PruneVid: Visual Token Pruning for Efficient Video Large Language Models",
    authors: "Xiaohu Huang et al.",
    source: "arXiv",
    type: "Visual token pruning",
    category: "Token/frame compression baseline",
    granularity: "spatiotemporal visual tokens",
    taskAware: "Yes",
    trainingFree: "Yes",
    relevance: "High",
    datasets: "Multiple video benchmarks",
    method: "Merges spatiotemporal redundant tokens and prunes visual features relevant to question tokens using LLM reasoning signals.",
    contribution: "Prunes over 80% tokens while maintaining competitive performance.",
    insight: "Question-token-guided pruning is a close token-level analogue of task-aware frame selection.",
    limitation: "Token pruning may harm fine-grained grounding; later SToP analyzes this failure mode.",
    url: "https://arxiv.org/abs/2412.16117",
    code: "https://github.com/Visual-AI/PruneVid",
    notes: "Important token-level baseline."
  },
  {
    date: "2025-01-21",
    title: "MMVU: Measuring Expert-Level Multi-Discipline Video Understanding",
    authors: "Yilun Zhao et al.",
    source: "arXiv",
    type: "Benchmark",
    category: "Benchmark and evaluation",
    granularity: "expert-domain videos",
    taskAware: "N/A",
    trainingFree: "N/A",
    relevance: "Medium",
    datasets: "MMVU: 3000 expert-annotated questions across 27 subjects",
    method: "Evaluates domain-specific knowledge and expert reasoning over specialized videos.",
    contribution: "Pushes video understanding beyond generic visual perception.",
    insight: "Task-aware keyframes may need domain-specific cues, not just CLIP-level similarity.",
    limitation: "Benchmark only.",
    url: "https://arxiv.org/abs/2501.12380",
    code: "",
    notes: "Useful for testing generalization of selectors to knowledge-intensive videos."
  },
  {
    date: "2025-01-23",
    title: "Video-MMMU: Evaluating Knowledge Acquisition from Multi-Discipline Professional Videos",
    authors: "Kairui Hu et al.",
    source: "arXiv",
    type: "Benchmark",
    category: "Benchmark and evaluation",
    granularity: "professional lecture/video evidence",
    taskAware: "N/A",
    trainingFree: "N/A",
    relevance: "Medium",
    datasets: "Video-MMMU: 300 videos, 900 questions across 6 disciplines",
    method: "Evaluates perception, comprehension, and adaptation after viewing videos; introduces knowledge gain metric.",
    contribution: "Shows models struggle to acquire and apply knowledge from videos.",
    insight: "Selection should preserve pedagogically important frames such as diagrams, transitions, and demonstrations.",
    limitation: "Benchmark only.",
    url: "https://arxiv.org/abs/2501.13826",
    code: "",
    notes: "Strong candidate for downstream-task-aware educational video selection."
  },
  {
    date: "2025-02-17",
    title: "Token Pruning in Multimodal Large Language Models: Are We Solving the Right Problem?",
    authors: "Zichen Wen et al.",
    source: "arXiv",
    type: "Analysis / token pruning",
    category: "Survey / analysis",
    granularity: "visual tokens",
    taskAware: "Partly",
    trainingFree: "Analysis",
    relevance: "Medium",
    datasets: "MLLM token pruning evaluations",
    method: "Analyzes why many token pruning methods underperform random selection and questions attention-based scoring and evaluation protocols.",
    contribution: "Provides cautionary evidence for designing selectors and evaluation protocols.",
    insight: "Do not assume attention score equals evidence importance; include random/top-k/uniform baselines and fine-grained diagnostics.",
    limitation: "General MLLM pruning analysis, not only video keyframes.",
    url: "https://arxiv.org/abs/2502.11501",
    code: "",
    notes: "Important methodology warning."
  },
  {
    date: "2025-02-27",
    title: "M-LLM Based Video Frame Selection for Efficient Video Understanding",
    authors: "Kai Hu et al.",
    source: "arXiv",
    type: "Learned frame selector",
    category: "Explicit frame/keyframe selection",
    granularity: "frame-level",
    taskAware: "Yes",
    trainingFree: "No",
    relevance: "High",
    datasets: "ActivityNet, NExT-QA, EgoSchema, LongVideoBench",
    method: "Trains a lightweight M-LLM-based frame selector using spatial importance from MLLM prompting and temporal signal from LLM over captions.",
    contribution: "Improves frozen downstream Video-LLMs across medium and long context QA.",
    insight: "Teacher supervision from MLLM/LLM can produce task-relevant frame importance labels.",
    limitation: "Selector training depends on pseudo-label quality and caption quality.",
    url: "https://arxiv.org/abs/2502.19680",
    code: "",
    notes: "Directly relevant."
  },
  {
    date: "2025-02-28",
    title: "Adaptive Keyframe Sampling for Long Video Understanding",
    authors: "Xi Tang et al.",
    source: "arXiv",
    type: "Training-free keyframe selector",
    category: "Explicit frame/keyframe selection",
    granularity: "frame-level fixed budget",
    taskAware: "Yes",
    trainingFree: "Yes",
    relevance: "High",
    datasets: "Two long video understanding benchmarks",
    method: "Formulates keyframe selection as relevance to prompt plus coverage of video; approximates with adaptive algorithm.",
    contribution: "Simple plug-and-play AKS showing information pre-filtering matters.",
    insight: "Relevance-coverage objective is a clean baseline for your proposed fine-grained method.",
    limitation: "Relevance/coverage may be insufficient for compositional temporal queries.",
    url: "https://arxiv.org/abs/2502.21271",
    code: "https://github.com/ncTimTang/AKS",
    notes: "Central baseline."
  },
  {
    date: "2025-03-12",
    title: "Generative Frame Sampler for Long Video Understanding",
    authors: "Linli Yao et al.",
    source: "arXiv",
    type: "Generative frame sampler",
    category: "Explicit frame/keyframe selection",
    granularity: "question-relevant frames",
    taskAware: "Yes",
    trainingFree: "No",
    relevance: "High",
    datasets: "GenS-Video-150K; LongVideoBench; MLVU; HourVideo",
    method: "Uses a lightweight VideoLLM to identify question-relevant frames; trains on dense frame relevance annotations.",
    contribution: "Builds a large instruction dataset with dense frame relevance annotations and boosts many open/proprietary VideoLLMs.",
    insight: "Dense frame relevance labels are extremely valuable for supervised fine-grained selection.",
    limitation: "Dataset construction and generalization across domains need scrutiny.",
    url: "https://arxiv.org/abs/2503.09146",
    code: "https://generative-sampler.github.io",
    notes: "Very strong related work for learned selectors."
  },
  {
    date: "2025-03-21",
    title: "Token Dynamics: Towards Efficient and Dynamic Video Token Representation for Video Large Language Models",
    authors: "Haichao Zhang et al.",
    source: "arXiv",
    type: "Extreme token reduction",
    category: "Token/frame compression baseline",
    granularity: "token base plus dynamics map",
    taskAware: "No / adaptive length",
    trainingFree: "No",
    relevance: "Medium",
    datasets: "Video-language tasks; fixed/adaptive-length compression subtasks",
    method: "Clusters object-level token base and models grid-level motion as a token dynamics map with cross-dynamics attention.",
    contribution: "Explores extreme short token reduction for long videos.",
    insight: "Frame selection can be complemented by motion/dynamics summary so skipped frames are not totally lost.",
    limitation: "Not directly query/task-aware keyframe selection.",
    url: "https://arxiv.org/abs/2503.16980",
    code: "",
    notes: "Token representation direction."
  },
  {
    date: "2025-03-24",
    title: "Video-XL-Pro: Reconstructive Token Compression for Extremely Long Video Understanding",
    authors: "Xiangrui Liu et al.",
    source: "arXiv",
    type: "Long-video token compression",
    category: "Memory and compression",
    granularity: "query-aware token selector plus ReCoT",
    taskAware: "Yes",
    trainingFree: "No",
    relevance: "High",
    datasets: "Long video understanding benchmarks",
    method: "Uses Reconstructive Compression of Tokens with Dynamic Token Synthesizer, Semantic-Guided Masking, dataset pruning, and Query-aware Selector.",
    contribution: "Processes over 8K frames on one A100 with compact video tokens.",
    insight: "Query-aware token selection and dataset pruning are useful analogues for frame-level selection.",
    limitation: "Compressed tokens may be less interpretable than selected frames.",
    url: "https://arxiv.org/abs/2503.18478",
    code: "",
    notes: "Closely related to task-aware visual-token selection."
  },
  {
    date: "2025-04-20",
    title: "Video-MMLU: A Massive Multi-Discipline Lecture Understanding Benchmark",
    authors: "Enxin Song et al.",
    source: "arXiv",
    type: "Benchmark",
    category: "Benchmark and evaluation",
    granularity: "lecture-video evidence",
    taskAware: "N/A",
    trainingFree: "N/A",
    relevance: "Medium",
    datasets: "Video-MMLU; 90+ models evaluated",
    method: "Evaluates multi-discipline lecture understanding and studies the effect of visual tokens and LLMs.",
    contribution: "Shows the interplay between multimodal perception budget and reasoning in lectures.",
    insight: "Good downstream domain for task-aware frame selection; keyframes may be slides/boards/demos rather than random frames.",
    limitation: "Benchmark only.",
    url: "https://arxiv.org/abs/2504.14693",
    code: "",
    notes: "Relevant to educational video scenarios."
  },
  {
    date: "2025-04-24",
    title: "FRAG: Frame Selection Augmented Generation for Long Video and Long Document Understanding",
    authors: "De-An Huang et al.",
    source: "arXiv",
    type: "Frame-selection augmented generation",
    category: "Agent / RAG selection",
    granularity: "independent frame scoring then top-k",
    taskAware: "Yes",
    trainingFree: "Yes",
    relevance: "High",
    datasets: "MLVU, Video-MME, MP-DocVQA",
    method: "Scores each frame independently with existing LMMs, selects top-k relevant frames, then generates final answer from selected frames.",
    contribution: "Frustratingly simple frame-selection RAG that improves long video and document understanding without fine-tuning.",
    insight: "Strong simple baseline; your method should beat independent top-k with temporal diversity/coverage.",
    limitation: "Independent scoring ignores temporal dependencies and compositional evidence.",
    url: "https://arxiv.org/abs/2504.17447",
    code: "https://github.com/NVlabs/FRAG",
    notes: "Central baseline for frame selection RAG."
  },
  {
    date: "2025-05-26",
    title: "AdaTP: Attention-Debiased Token Pruning for Video Large Language Models",
    authors: "Fengyuan Sun et al.",
    source: "arXiv",
    type: "Token pruning",
    category: "Token/frame compression baseline",
    granularity: "visual tokens",
    taskAware: "Question-attention guided",
    trainingFree: "Yes",
    relevance: "Medium",
    datasets: "Common video understanding benchmarks",
    method: "Debiases attention-based token pruning by addressing global sequence-end bias and local spatial-position bias.",
    contribution: "Improves efficiency while using much lower FLOPs on LLaVA-OneVision-7B.",
    insight: "Attention biases can corrupt token/keyframe importance scores; debiasing is worth incorporating.",
    limitation: "Token-level, not frame-level; code status pending in abstract.",
    url: "https://arxiv.org/abs/2505.20100",
    code: "",
    notes: "Relevant for attention-score based selectors."
  },
  {
    date: "2025-06-18",
    title: "Moment Sampling in Video LLMs for Long-Form Video QA",
    authors: "Mustafa Chasmai et al.",
    source: "arXiv",
    type: "Moment-retrieval-guided sampling",
    category: "Explicit frame/keyframe selection",
    granularity: "moments to frames",
    taskAware: "Yes",
    trainingFree: "Yes / model-agnostic",
    relevance: "High",
    datasets: "Four long-form VideoQA datasets",
    method: "Uses a general-purpose text-to-video moment retrieval model to prioritize question-relevant frames.",
    contribution: "Shows moment retrieval can guide frame sampling across multiple VideoLLMs.",
    insight: "Use temporal grounding/moment retrieval as coarse stage before fine keyframe selection.",
    limitation: "Depends on external moment retriever quality; may miss visual details not captured by text-video retrieval.",
    url: "https://arxiv.org/abs/2507.00033",
    code: "",
    notes: "Directly related to segment-first keyframe selection."
  },
  {
    date: "2025-06-27",
    title: "Q-Frame: Query-aware Frame Selection and Multi-Resolution Adaptation for Video-LLMs",
    authors: "Shaojie Zhang et al.",
    source: "arXiv",
    type: "Query-aware frame selection",
    category: "Explicit frame/keyframe selection",
    granularity: "frame-level plus resolution",
    taskAware: "Yes",
    trainingFree: "Yes",
    relevance: "High",
    datasets: "MLVU, LongVideoBench, Video-MME",
    method: "Uses CLIP-like text-image matching and Gumbel-Max for efficient frame selection, plus multi-resolution scaling.",
    contribution: "Allows Video-LLMs to process more relevant frames under compute limits.",
    insight: "Jointly choosing frames and resolution is valuable for fine-grained downstream tasks.",
    limitation: "CLIP-style relevance can underperform on temporal/compositional questions.",
    url: "https://arxiv.org/abs/2506.22139",
    code: "",
    notes: "Central 2025 baseline."
  },
  {
    date: "2025-06-30",
    title: "Flash-VStream: Efficient Real-Time Understanding for Long Video Streams",
    authors: "Haoji Zhang et al.",
    source: "arXiv",
    type: "Updated streaming Video LLM",
    category: "Memory and compression",
    granularity: "context memory + augmentation memory",
    taskAware: "Partly",
    trainingFree: "No",
    relevance: "Medium",
    datasets: "EgoSchema, MLVU, LVBench, MVBench, Video-MME",
    method: "Uses Flash Memory with low-capacity context memory and high-capacity augmentation memory to retrieve detailed spatial information based on information-density distribution.",
    contribution: "Efficiently processes extremely long videos and answers queries in real time.",
    insight: "Information-density distribution can allocate where high-resolution frames should be retrieved.",
    limitation: "Not an explicit standalone keyframe selector.",
    url: "https://arxiv.org/abs/2506.23825",
    code: "https://github.com/IVGSZ/Flash-VStream",
    notes: "2025 extended/revised Flash-VStream paper."
  },
  {
    date: "2025-08-03",
    title: "E-VRAG: Enhancing Long Video Understanding with Resource-Efficient Retrieval Augmented Generation",
    authors: "Zeyu Xu et al.",
    source: "arXiv",
    type: "Video RAG / frame retrieval",
    category: "Agent / RAG selection",
    granularity: "retrieved frames",
    taskAware: "Yes",
    trainingFree: "Yes",
    relevance: "High",
    datasets: "Four public benchmarks",
    method: "Uses hierarchical query decomposition, frame pre-filtering, lightweight VLM scoring, score-distribution retrieval, and multi-view QA.",
    contribution: "Reduces compute about 70% while improving accuracy over baselines.",
    insight: "Query decomposition and lightweight prefiltering are strong design patterns for task-aware frame selection.",
    limitation: "Multi-stage pipeline complexity; retrieval quality depends on lightweight VLM and decomposition.",
    url: "https://arxiv.org/abs/2508.01546",
    code: "",
    notes: "Important RAG-style related work."
  },
  {
    date: "2025-08-11",
    title: "FineBadminton: A Multi-Level Dataset for Fine-Grained Badminton Video Understanding",
    authors: "Xusheng He et al.",
    source: "arXiv",
    type: "Fine-grained dataset and baseline",
    category: "Benchmark and evaluation",
    granularity: "hit-centric keyframes",
    taskAware: "Domain/task-aware",
    trainingFree: "Baseline",
    relevance: "High",
    datasets: "FineBadminton; FBBench",
    method: "Builds multi-level badminton annotations and proposes Hit-Centric Keyframe Selection plus Coordinate-Guided Condensation.",
    contribution: "Shows domain events can define task-relevant keyframes for fine-grained sports understanding.",
    insight: "A useful example of event-prior-driven keyframe selection for specialized downstream tasks.",
    limitation: "Sports-domain-specific; generalization requires replacing hit prior with general event/predicate priors.",
    url: "https://arxiv.org/abs/2508.07554",
    code: "https://finebadminton.github.io/FineBadminton/",
    notes: "Very relevant to fine-grained selection philosophy."
  },
  {
    date: "2025-08-22",
    title: "SpecVLM: Enhancing Speculative Decoding of Video LLMs via Verifier-Guided Token Pruning",
    authors: "Yicheng Ji et al.",
    source: "arXiv",
    type: "Speculative decoding + token pruning",
    category: "Token/frame compression baseline",
    granularity: "video tokens",
    taskAware: "Verifier-attention guided",
    trainingFree: "Yes",
    relevance: "Medium",
    datasets: "Four video understanding benchmarks",
    method: "Prunes video tokens for draft speculation using verifier-guided informative tokens and spatially uniform pruning.",
    contribution: "Accelerates decoding losslessly/robustly for large Video LLMs.",
    insight: "Verifier/teacher signals can identify informative visual evidence under compute constraints.",
    limitation: "Targets decoding efficiency more than frame evidence quality.",
    url: "https://arxiv.org/abs/2508.16201",
    code: "",
    notes: "Efficiency-oriented but useful signal design."
  },
  {
    date: "2025-08-28",
    title: "MMG-Vid: Maximizing Marginal Gains at Segment-level and Token-level for Efficient Video LLMs",
    authors: "Junpeng Ma et al.",
    source: "arXiv",
    type: "Training-free token pruning",
    category: "Token/frame compression baseline",
    granularity: "segment-level and token-level",
    taskAware: "No explicit query in snippet",
    trainingFree: "Yes",
    relevance: "Medium",
    datasets: "Video LLM benchmarks; LLaVA-OneVision-7B",
    method: "Segments video by frame similarity, dynamically allocates token budget by marginal gain, then uses temporal-guided DPC for uniqueness/diversity.",
    contribution: "Maintains most performance while reducing 75% visual tokens and accelerating prefilling.",
    insight: "Marginal-gain budget allocation across segments is useful for frame-budget allocation.",
    limitation: "Focuses on redundancy/efficiency rather than query-specific evidence.",
    url: "https://arxiv.org/abs/2508.21044",
    code: "",
    notes: "Good non-query-aware compression baseline."
  },
  {
    date: "2025-09-22",
    title: "NeuS-QA: Grounding Long-Form Video Understanding in Temporal Logic and Neuro-Symbolic Reasoning",
    authors: "Sahil Shah et al.",
    source: "arXiv",
    type: "Logic-guided segment selection",
    category: "Agent / RAG selection",
    granularity: "logic-verified segments",
    taskAware: "Yes",
    trainingFree: "Yes",
    relevance: "High",
    datasets: "LongVideoBench; CinePile",
    method: "Translates natural-language questions into temporal logic, builds video automata from frame-level propositions, and submits only logic-verified segments to the VLM.",
    contribution: "Adds formal temporal constraints to evidence selection and improves compositional/causal questions.",
    insight: "Key direction: query decomposition should preserve event ordering and logic, not just retrieve similar frames.",
    limitation: "Requires reliable frame-level propositions and logic translation.",
    url: "https://arxiv.org/abs/2509.18041",
    code: "",
    notes: "Strong conceptual inspiration for fine-grained temporal task selection."
  },
  {
    date: "2025-10-14",
    title: "K-frames: Scene-Driven Any-k Keyframe Selection for Long Video Understanding",
    authors: "Yifeng Yao et al.",
    source: "arXiv",
    type: "Scene-driven keyframe selection",
    category: "Explicit frame/keyframe selection",
    granularity: "query-relevant clips to any-k frames",
    taskAware: "Yes",
    trainingFree: "No",
    relevance: "High",
    datasets: "PeakClips: 200K query-conditioned highlights; long-video benchmarks",
    method: "Predicts semantically coherent query-relevant clips, then performs clip-to-frame selection with SFT and RL curriculum.",
    contribution: "Addresses sparse/disjoint selection by preserving scene continuity and flexible any-k budgets.",
    insight: "Scene continuity is a key gap in pure top-k frame retrieval.",
    limitation: "Requires dataset/model training; public availability pending in abstract.",
    url: "https://arxiv.org/abs/2510.13891",
    code: "",
    notes: "Very close to the proposed fine-grained keyframe selection direction."
  },
  {
    date: "2025-11-25",
    title: "VKnowU: Evaluating Visual Knowledge Understanding in Multimodal LLMs",
    authors: "Tianxiang Jiang et al.",
    source: "arXiv",
    type: "Benchmark + visual knowledge model",
    category: "Benchmark and evaluation",
    granularity: "visual knowledge cues in videos",
    taskAware: "Partly",
    trainingFree: "No",
    relevance: "Medium",
    datasets: "VKnowU; VKnowQA; MVBench; Video-MME; MMVU",
    method: "Evaluates visual knowledge across physical/social principles and introduces VideoKnow+ with See-Think-Answer and visual knowledge reward.",
    contribution: "Highlights visual knowledge as missing in MLLM video understanding.",
    insight: "Fine-grained selectors may need to target causal/physical/social evidence frames, not only action labels.",
    limitation: "Not specifically a frame selector.",
    url: "https://arxiv.org/abs/2511.20272",
    code: "",
    notes: "Useful for downstream task taxonomy."
  },
  {
    date: "2025-12-14",
    title: "StreamingAssistant: Efficient Visual Token Pruning for Accelerating Online Video Understanding",
    authors: "Xinqi Jin et al.",
    source: "arXiv",
    type: "Online video token pruning",
    category: "Token/frame compression baseline",
    granularity: "spatial and temporal visual tokens",
    taskAware: "No / redundancy-focused",
    trainingFree: "Yes",
    relevance: "Medium",
    datasets: "Online and offline video understanding benchmarks",
    method: "Uses MSSAVT redundancy metric and masked pruning, plus temporal redundancy pruning.",
    contribution: "Targets online video understanding with low-latency token pruning.",
    insight: "Online keyframe selection should consider spatial adjacency and temporal redundancy jointly.",
    limitation: "Redundancy-driven, not query/task-driven.",
    url: "https://arxiv.org/abs/2512.12560",
    code: "",
    notes: "Useful for online/streaming extension."
  },
  {
    date: "2026-03-01",
    title: "Event-Anchored Frame Selection for Effective Long-Video Understanding",
    authors: "Wang Chen et al.",
    source: "arXiv",
    type: "Event-aware frame selection",
    category: "Explicit frame/keyframe selection",
    granularity: "event segments to anchor frames",
    taskAware: "Yes",
    trainingFree: "Yes",
    relevance: "High",
    datasets: "VideoMME, LongVideoBench, MLVU",
    method: "Partitions video into visually homogeneous event segments with DINO embeddings, selects query-relevant anchors, then refines globally via adaptive MMR.",
    contribution: "Optimizes event coverage, query relevance, and diversity; improves LLaVA-Video-7B on core benchmarks.",
    insight: "Excellent baseline and design inspiration for event-aware fine-grained keyframe selection.",
    limitation: "Uses visual homogeneity as event proxy; may miss semantic events with small visual changes.",
    url: "https://arxiv.org/abs/2603.00983",
    code: "",
    notes: "Very close to the proposed topic."
  },
  {
    date: "2026-03-19",
    title: "HiMu: Hierarchical Multimodal Frame Selection for Long Video Question Answering",
    authors: "Dan Ben-Ami et al.",
    source: "arXiv",
    type: "Hierarchical multimodal selector",
    category: "Explicit frame/keyframe selection",
    granularity: "predicate satisfaction curve to frames",
    taskAware: "Yes",
    trainingFree: "Yes",
    relevance: "High",
    datasets: "Video-MME, LongVideoBench, HERBench-Lite",
    method: "Decomposes query into a logic tree, routes predicates to vision/OCR/audio experts, smooths signals, and composes them with fuzzy logic.",
    contribution: "Improves efficiency-accuracy Pareto front and handles compositional queries with multimodal cues.",
    insight: "Strong direction: query decomposition plus multimodal expert routing for fine-grained frame selection.",
    limitation: "Depends on expert quality and LLM query decomposition.",
    url: "https://arxiv.org/abs/2603.18558",
    code: "",
    notes: "One of the strongest conceptual matches for downstream-task-related keyframes."
  },
  {
    date: "2026-04-03",
    title: "Progressive Video Condensation with MLLM Agent for Long-form Video Understanding",
    authors: "Yufei Yin et al.",
    source: "arXiv",
    type: "Progressive keyframe condensation",
    category: "Agent / RAG selection",
    granularity: "segment -> snippet -> keyframe",
    taskAware: "Yes",
    trainingFree: "Yes / agentic",
    relevance: "High",
    datasets: "EgoSchema, NExT-QA, IntentQA",
    method: "Uses ProVCA agent to progressively localize relevant segment, select snippets, and refine keyframes.",
    contribution: "Achieves strong zero-shot accuracy with fewer frames than prior training-free methods.",
    insight: "Coarse-to-fine narrowing is directly aligned with fine-grained task-aware frame extraction.",
    limitation: "Agentic multi-stage process may add inference overhead.",
    url: "https://arxiv.org/abs/2604.02891",
    code: "",
    notes: "Very close to a practical pipeline for your idea."
  },
  {
    date: "2026-04-19",
    title: "Where to Focus: Query-Modulated Multimodal Keyframe Selection for Long Video Understanding",
    authors: "Shaoguang Wang et al.",
    source: "arXiv",
    type: "Multimodal keyframe selection",
    category: "Explicit frame/keyframe selection",
    granularity: "multi-expert frame scoring",
    taskAware: "Yes",
    trainingFree: "Yes",
    relevance: "High",
    datasets: "LongVideoBench, Video-MME",
    method: "Q-Gate dynamically routes query intent across Visual Grounding, Global Matching, and Contextual Alignment experts using LLM-based gating.",
    contribution: "Suppresses modality-specific noise by activating only relevant streams for the query.",
    insight: "Important for your proposal: frame relevance is modality-dependent; subtitles/OCR/audio can help or hurt depending on task.",
    limitation: "Relies on LLM intent classification and expert calibration.",
    url: "https://arxiv.org/abs/2604.17422",
    code: "",
    notes: "Latest strong related work."
  },
  {
    date: "2026-04-22",
    title: "Sink-Token-Aware Pruning for Fine-Grained Video Understanding in Efficient Video LLMs",
    authors: "Kibum Kim et al.",
    source: "arXiv",
    type: "Fine-grained token pruning analysis",
    category: "Token/frame compression baseline",
    granularity: "visual tokens",
    taskAware: "Partly",
    trainingFree: "Yes",
    relevance: "High",
    datasets: "Hallucination, open-ended generation, compositional reasoning, MCQA",
    method: "Identifies sink tokens that attract excessive attention and suppresses them via a sink score applied to existing pruning methods.",
    contribution: "Shows prior pruning can collapse on fine-grained grounding and hallucination tasks.",
    insight: "Critical warning: evaluate selected frames on fine-grained/open-ended tasks, not only MCQA.",
    limitation: "Token-level method; does not choose whole frames.",
    url: "https://arxiv.org/abs/2604.20937",
    code: "",
    notes: "Very important for evaluation design."
  },
  {
    date: "2026-05-09",
    title: "CREST: Curvature-Regulated Event-Centric Sampling for Efficient Long-Video Understanding",
    authors: "Mehrajul Abadin Miraj et al.",
    source: "arXiv",
    type: "Event-centric sampling",
    category: "Explicit frame/keyframe selection",
    granularity: "query-frame relevance curve",
    taskAware: "Yes",
    trainingFree: "Yes",
    relevance: "High",
    datasets: "LongVideoBench, VideoMME, TempRel",
    method: "Uses local curvature of query-frame relevance over time to allocate frame budget to salient events and flat redundant regions.",
    contribution: "Improves over AKS while retaining much of stronger multi-stage retrieval accuracy at a fraction of preprocessing cost.",
    insight: "Temporal geometry of relevance curves is a promising lightweight feature for frame selection.",
    limitation: "Curvature depends on the stability/noise of relevance scoring.",
    url: "https://arxiv.org/abs/2605.09223",
    code: "",
    notes: "Excellent near-term related work."
  },
  {
    date: "2026-05-25",
    title: "LLaVA-OneVision-2: Towards Next-Generation Perceptual Intelligence",
    authors: "Xiang An et al.",
    source: "arXiv",
    type: "Next-gen LMM with video tokenization",
    category: "Base Video-LLM",
    granularity: "codec-stream adaptive temporal groups",
    taskAware: "Partly / bit-cost dynamics",
    trainingFree: "No",
    relevance: "Medium",
    datasets: "JumpScore; video, spatial, tracking benchmarks",
    method: "Uses codec-stream tokenization where bit-cost dynamics determine adaptive temporal groups and motion-residual cues select salient spatial evidence.",
    contribution: "Moves beyond raw frame sampling toward compressed video stream cues for long-video token allocation.",
    insight: "Codec/motion residual signals may be a strong cheap prior for keyframe salience.",
    limitation: "Large model/system paper; not a plug-and-play selector.",
    url: "https://arxiv.org/abs/2605.25979",
    code: "",
    notes: "Relevant future direction for frame selection from compressed video."
  },
  {
    date: "2026-07-01",
    title: "QCA: Query- and Content-Aware Keyframe Selection for Long Video Understanding",
    authors: "Jun Peng et al.",
    source: "arXiv",
    type: "Query/content-aware keyframe selection",
    category: "Explicit frame/keyframe selection",
    granularity: "segment budget allocation + in-segment frames",
    taskAware: "Yes",
    trainingFree: "Yes",
    relevance: "High",
    datasets: "LongVideoBench and other long video benchmarks",
    method: "Segments video, estimates each segment's contribution via query relevance and content deviation, allocates keyframe budget, anchors on relevant frame, then adds diverse relevant frames.",
    contribution: "Reports strong generalization and beats GPT-4o with fewer frames on LongVideoBench in the abstract.",
    insight: "Combines relevance, content deviation, dynamic budget, and diversity; very close baseline.",
    limitation: "Fresh arXiv paper; results should be independently reproduced.",
    url: "https://arxiv.org/abs/2607.00983",
    code: "https://github.com/hktk07/QCA",
    notes: "Newest directly relevant paper found before 2026-07-09."
  },
  {
    date: "2026-07-02",
    title: "ReQuest: Rethinking-based Question-Aware Frame Selection for Long-Form Video QA",
    authors: "Minkuk Kim et al.",
    source: "arXiv",
    type: "Uncertainty-driven frame selection",
    category: "Explicit frame/keyframe selection",
    granularity: "question-aware keyframes",
    taskAware: "Yes",
    trainingFree: "Plug-and-play selector; distilled component",
    relevance: "High",
    datasets: "Video-MME, MLVU, LongVideoBench",
    method: "Uses a lightweight question-aware selector, Re-thinking Routing triggered by uncertainty, and uncertainty-guided adaptive NMS for diverse frame selection.",
    contribution: "Adapts computation and spacing based on question difficulty and uncertainty.",
    insight: "Uncertainty-guided adaptive budgets are a strong addition to relevance/diversity objectives.",
    limitation: "Fresh arXiv paper; selector distillation details and compute should be audited.",
    url: "https://arxiv.org/abs/2607.01737",
    code: "",
    notes: "Newest directly relevant paper found before 2026-07-09."
  }
];

papers.sort((a, b) => a.date.localeCompare(b.date) || a.title.localeCompare(b.title));

const workbook = Workbook.create();

const colors = {
  navy: "#17324D",
  blue: "#2563EB",
  teal: "#0F766E",
  green: "#15803D",
  amber: "#B45309",
  red: "#B91C1C",
  lightBlue: "#EAF2FF",
  lightTeal: "#E7F6F3",
  lightAmber: "#FFF7E6",
  lightGray: "#F5F7FA",
  border: "#D9E2EC",
  white: "#FFFFFF",
  text: "#172033"
};

function applyTitle(sheet, title, subtitle, endCol = "H") {
  sheet.showGridLines = false;
  const titleRange = sheet.getRange(`A1:${endCol}1`);
  titleRange.merge();
  titleRange.values = [[title]];
  titleRange.format = {
    fill: colors.navy,
    font: { bold: true, color: colors.white, size: 15 },
    horizontalAlignment: "left",
    verticalAlignment: "middle"
  };
  titleRange.format.rowHeightPx = 34;
  const subRange = sheet.getRange(`A2:${endCol}2`);
  subRange.merge();
  subRange.values = [[subtitle]];
  subRange.format = {
    fill: colors.lightGray,
    font: { color: colors.text, size: 10 },
    wrapText: true,
    verticalAlignment: "top"
  };
  subRange.format.rowHeightPx = 42;
}

function styleHeader(range, fill = colors.teal) {
  range.format = {
    fill,
    font: { bold: true, color: colors.white },
    horizontalAlignment: "center",
    verticalAlignment: "middle",
    wrapText: true
  };
  range.format.rowHeightPx = 30;
}

function styleBody(range) {
  range.format = {
    font: { color: colors.text, size: 10 },
    verticalAlignment: "top",
    wrapText: true
  };
}

function dateObj(s) {
  const [y, m, d] = s.split("-").map(Number);
  return new Date(Date.UTC(y, m - 1, d));
}

const readme = workbook.worksheets.add("README");
applyTitle(
  readme,
  "视频理解关键帧选择调研（2024-2026）",
  "范围：多模态大模型 / Video-LLM 中与关键帧选择、任务相关采样、长视频 token/记忆压缩、视频 RAG、长视频 benchmark 相关的主流会议与 arXiv 工作。调研日期：2026-07-09。",
  "I"
);
readme.getRange("A4:I4").values = [["课题理解", "", "", "", "", "", "", "", ""]];
readme.getRange("A4:I4").merge();
readme.getRange("A4:I4").format = { fill: colors.lightTeal, font: { bold: true, color: colors.navy } };
readme.getRange("A5:I11").values = [
  ["问题背景", "现有 Video-LLM 常用均匀抽帧、固定 fps、短 clip 拼接或统一 token 压缩，把视频压成少量视觉 token 后交给 LLM。长视频、细粒度动作、跨事件推理、OCR/字幕/音频线索都会放大信息丢失问题。", "", "", "", "", "", "", ""],
  ["拟研究目标", "提出面向下游任务或用户查询的细粒度关键帧选择：在固定视觉 token/帧预算下，最大化与任务有关的证据，同时保持事件覆盖、时序连续性、视觉多样性和必要的多模态线索。", "", "", "", "", "", "", ""],
  ["核心变量", "query/task relevance；temporal/event coverage；diversity/redundancy；modality routing（frame/OCR/subtitle/audio）；adaptive budget；downstream loss/uncertainty；fine-grained grounding fidelity。", "", "", "", "", "", "", ""],
  ["主要对比基线", "均匀抽帧；CLIP/text-frame top-k；AKS/Q-Frame/FRAG/GenS/Frame-Voyager/QCA/ReQuest；LongVU/PruneVid/AdaTP token pruning；LongVA/Video-XL/Flash-VStream long-context or memory methods。", "", "", "", "", "", "", ""],
  ["推荐评价", "Video-MME、MLVU、LongVideoBench、HourVideo、CinePile、TempCompass/TempRel、领域细粒度 benchmark（如 FineBadminton/FBBench、Video-MMMU/Video-MMLU）。需要同时报告准确率、帧数/token 数、延迟、证据可解释性和失败案例。", "", "", "", "", "", "", ""],
  ["重要提醒", "2026 年新论文很多仍是 arXiv 预印本，建议在正式写作前再次核验是否被 CVPR/ICCV/NeurIPS/ICLR/ACL/EMNLP 等录用，以及代码是否已发布。", "", "", "", "", "", "", ""],
  ["工作簿结构", "文献时间线：一行一篇；强相关论文：只保留高相关 selector/selection 工作；主题矩阵：按方法路线总结；研究设计启发：可直接转化为 proposal 的方向；检索记录：关键词和检索入口。", "", "", "", "", "", "", ""]
];
readme.getRange("A5:A11").format = { fill: colors.lightBlue, font: { bold: true, color: colors.navy }, verticalAlignment: "top" };
readme.getRange("B5:I11").merge(true);
styleBody(readme.getRange("B5:I11"));
readme.getRange("A5:I11").format.borders = { preset: "inside", style: "thin", color: colors.border };
readme.getRange("A5:I11").format.rowHeightPx = 58;
readme.getRange("A:A").format.columnWidthPx = 120;
readme.getRange("B:I").format.columnWidthPx = 130;

const timeline = workbook.worksheets.add("文献时间线");
applyTitle(
  timeline,
  "2024-2026 相关论文时间线",
  "按 arXiv/公开日期排序。相关度 High 表示直接涉及 query/task-aware frame/keyframe selection、frame RAG、关键帧细化或紧密等价的 token 选择。",
  "Q"
);
const headers = [
  "日期", "年份", "论文", "作者/团队", "来源/会议", "类型", "主题分类", "选择粒度",
  "Query/Task-aware", "训练自由", "相关度", "数据集/任务", "核心方法", "主要贡献",
  "对本课题启发", "局限/风险", "论文 URL", "代码/项目", "备注"
];
const rows = papers.map(p => [
  dateObj(p.date),
  Number(p.date.slice(0, 4)),
  p.title,
  p.authors,
  p.source,
  p.type,
  p.category,
  p.granularity,
  p.taskAware,
  p.trainingFree,
  p.relevance,
  p.datasets,
  p.method,
  p.contribution,
  p.insight,
  p.limitation,
  p.url,
  p.code,
  p.notes
]);
timeline.getRangeByIndexes(3, 0, 1, headers.length).values = [headers];
timeline.getRangeByIndexes(4, 0, rows.length, headers.length).values = rows;
styleHeader(timeline.getRangeByIndexes(3, 0, 1, headers.length), colors.teal);
styleBody(timeline.getRangeByIndexes(4, 0, rows.length, headers.length));
timeline.getRangeByIndexes(4, 0, rows.length, 1).setNumberFormat("yyyy-mm-dd");
timeline.getRangeByIndexes(4, 1, rows.length, 1).setNumberFormat("0");
timeline.freezePanes.freezeRows(4);
timeline.freezePanes.freezeColumns(3);
timeline.tables.add(`A4:S${rows.length + 4}`, true, "PapersTimeline");
const widths = [92, 58, 300, 170, 150, 170, 165, 145, 110, 105, 80, 260, 360, 330, 390, 320, 280, 260, 260];
widths.forEach((w, i) => {
  timeline.getRangeByIndexes(0, i, rows.length + 5, 1).format.columnWidthPx = w;
});
timeline.getRangeByIndexes(4, 0, rows.length, headers.length).format.rowHeightPx = 82;

const high = workbook.worksheets.add("强相关论文");
applyTitle(
  high,
  "高相关论文速览",
  "筛选相关度为 High 的工作，优先作为 related work、实验 baseline 和方法灵感来源。",
  "K"
);
const highPapers = papers.filter(p => p.relevance === "High");
const highHeaders = ["日期", "论文", "主题分类", "选择粒度", "是否 Query/Task-aware", "是否训练自由", "核心方法", "可借鉴点", "主要局限", "论文 URL", "代码/项目"];
const highRows = highPapers.map(p => [
  dateObj(p.date),
  p.title,
  p.category,
  p.granularity,
  p.taskAware,
  p.trainingFree,
  p.method,
  p.insight,
  p.limitation,
  p.url,
  p.code
]);
high.getRangeByIndexes(3, 0, 1, highHeaders.length).values = [highHeaders];
high.getRangeByIndexes(4, 0, highRows.length, highHeaders.length).values = highRows;
styleHeader(high.getRangeByIndexes(3, 0, 1, highHeaders.length), colors.blue);
styleBody(high.getRangeByIndexes(4, 0, highRows.length, highHeaders.length));
high.getRangeByIndexes(4, 0, highRows.length, 1).setNumberFormat("yyyy-mm-dd");
high.freezePanes.freezeRows(4);
high.freezePanes.freezeColumns(2);
high.tables.add(`A4:K${highRows.length + 4}`, true, "HighRelevancePapers");
[92, 310, 190, 170, 130, 120, 390, 390, 320, 290, 250].forEach((w, i) => {
  high.getRangeByIndexes(0, i, highRows.length + 5, 1).format.columnWidthPx = w;
});
high.getRangeByIndexes(4, 0, highRows.length, highHeaders.length).format.rowHeightPx = 88;

const matrix = workbook.worksheets.add("主题矩阵");
applyTitle(
  matrix,
  "方法路线矩阵",
  "把文献按研究路线归纳，方便定位创新空间：从均匀抽帧替换为 query-aware、event-aware、modality-aware、uncertainty-aware 的选择器。",
  "H"
);
const categoryRows = [
  ["显式帧/关键帧选择", "KeyVideoLLM; Frame-Voyager; M-LLM Frame Selection; AKS; GenS; Moment Sampling; Q-Frame; K-frames; EFS; HiMu; ProVCA; Q-Gate; CREST; QCA; ReQuest", "直接选择帧/片段，多数 query-aware；2026 进一步加入事件、逻辑、多专家、曲率、不确定性。", "最直接相关，应作为核心 related work 与 baseline。"],
  ["Video RAG / Agent", "FRAG; E-VRAG; Adaptive Video Understanding Agent; NeuS-QA; ProVCA", "先检索/定位相关帧或片段，再交给下游 MLLM 推理；可训练自由但可能多阶段耗时。", "适合做粗到细 pipeline，对比 top-k、RAG、多轮 agent 的性价比。"],
  ["token/frame 压缩", "LongVU; PruneVid; AdaTP; Token Dynamics; MMG-Vid; SToP; StreamingAssistant; SpecVLM", "不一定输出人类可读关键帧，但解决同一 token 预算问题。", "作为效率 baseline；注意 SToP 指出 MCQA 上好不等于细粒度 grounding 好。"],
  ["记忆/长上下文模型", "MA-LMM; MovieChat+; VideoStreaming; Flash-VStream; ReWind; LongVA; Video-XL; Video-XL-Pro; Video-XL-2", "通过 memory、KV sparsification、长上下文或视觉摘要 token 处理更多视频信息。", "可以作为先验索引层，再回查高分时刻的原始帧。"],
  ["基础 Video-LLM", "VideoLLaMA 2; LLaVA-NeXT-Interleave; LLaVA-OneVision; TC-LLaVA; SlowFast-LLaVA; TS-LLaVA; LLaVA-OneVision-2", "提供可插拔下游模型和常用实验 backbone。", "你的方法应尽量 plug-and-play，至少覆盖 1-2 个开源 Video-LLM。"],
  ["benchmark / 诊断", "TempCompass; CinePile; Video-MME; MLVU; LVBench; LongVideoBench; HourVideo; Video-MMMU; MMVU; Video-MMLU; FineBadminton; VKnowU", "暴露长视频、时间推理、专业知识、细粒度动作等能力缺口。", "评价集要覆盖 MCQA、open-ended、temporal grounding、fine-grained/domain-specific 场景。"]
];
matrix.getRange("A4:D4").values = [["路线", "代表工作", "共同特点", "对课题的作用"]];
matrix.getRangeByIndexes(4, 0, categoryRows.length, 4).values = categoryRows;
styleHeader(matrix.getRange("A4:D4"), colors.teal);
styleBody(matrix.getRangeByIndexes(4, 0, categoryRows.length, 4));
matrix.tables.add(`A4:D${categoryRows.length + 4}`, true, "MethodMatrix");
[180, 460, 430, 430].forEach((w, i) => {
  matrix.getRangeByIndexes(0, i, categoryRows.length + 5, 1).format.columnWidthPx = w;
});
matrix.getRangeByIndexes(4, 0, categoryRows.length, 4).format.rowHeightPx = 94;

const design = workbook.worksheets.add("研究设计启发");
applyTitle(
  design,
  "可转化为课题方案的设计要点",
  "这些不是新实验结果，而是基于调研归纳出的可实施研究方向和注意事项。",
  "I"
);
const designRows = [
  ["问题建模", "把关键帧选择定义为预算约束下的证据选择：最大化任务相关性，约束覆盖、多样性、时序连续性和多模态线索。", "AKS; Q-Frame; QCA; EFS; K-frames", "避免只做 CLIP top-k。加入 coverage/diversity/event continuity 后，更容易形成清晰创新。"],
  ["粗到细流程", "先用字幕/ASR/CLIP/DINO/运动变化定位候选 segment，再在 segment 内细选 frame，最后用下游 MLLM/uncertainty refine。", "ProVCA; Moment Sampling; EFS; HiMu; ReQuest", "适合长视频，能减少全局帧级打分成本。"],
  ["多模态专家路由", "按 query 类型动态启用视觉细节、全局语义、OCR、字幕、音频、动作/对象 detector 等专家。", "HiMu; Q-Gate; E-VRAG", "可以解决字幕/OCR 对某些问题有用、对纯视觉问题反而有噪声的问题。"],
  ["监督信号", "用下游 Video-LLM loss、MLLM 重要性评分、LLM caption temporal signal、dense relevance annotation 或 RL reward 训练 selector。", "Frame-Voyager; M-LLM Frame Selection; GenS; K-frames", "如果做可训练方法，teacher loss/uncertainty 是比人工标注更可扩展的路线。"],
  ["轻量训练自由路线", "使用 relevance curve、DINO event segmentation、MMR、curvature、adaptive NMS、content deviation 等启发式。", "AKS; EFS; CREST; QCA; Q-Frame; ReQuest", "适合先快速做 baseline 和 ablation，成本低、可插拔。"],
  ["评价设计", "报告 accuracy 以外的帧预算、token 数、延迟、召回关键证据、open-ended 幻觉、temporal grounding 或 human inspection。", "SToP; Token Pruning analysis; TempCompass; LongVideoBench", "防止方法只在 MCQA 上刷分，却丢掉细粒度视觉证据。"],
  ["潜在创新点", "基于 query decomposition 的事件图/逻辑图 + 多模态 evidence curve + uncertainty-adaptive budget + scene-continuity-aware keyframe set。", "HiMu; NeuS-QA; K-frames; ReQuest", "这是当前 2026 趋势的交汇点，和你的“下游任务相关关键帧”定位最贴近。"]
];
design.getRange("A4:D4").values = [["方向", "具体做法", "相关论文", "落地建议"]];
design.getRangeByIndexes(4, 0, designRows.length, 4).values = designRows;
styleHeader(design.getRange("A4:D4"), colors.amber);
styleBody(design.getRangeByIndexes(4, 0, designRows.length, 4));
design.tables.add(`A4:D${designRows.length + 4}`, true, "DesignIdeas");
[160, 520, 360, 430].forEach((w, i) => {
  design.getRangeByIndexes(0, i, designRows.length + 5, 1).format.columnWidthPx = w;
});
design.getRangeByIndexes(4, 0, designRows.length, 4).format.rowHeightPx = 88;

const search = workbook.worksheets.add("检索记录");
applyTitle(
  search,
  "检索关键词与核验入口",
  "用于复现和继续扩展调研。表内 URL 主要记录 arXiv/项目页，正式投稿前建议再次检查会议录用状态。",
  "F"
);
const searchRows = [
  ["核心关键词", "video LLM keyframe selection; query-aware frame selection; adaptive keyframe sampling; long video understanding", "定位显式关键帧选择论文"],
  ["压缩关键词", "video token pruning; visual token compression; spatiotemporal adaptive compression; KV sparsification", "定位 token/frame 压缩论文"],
  ["RAG/Agent 关键词", "video RAG frame selection; frame selection augmented generation; adaptive video understanding agent; moment sampling", "定位检索增强/agentic selection"],
  ["benchmark 关键词", "Video-MME; MLVU; LongVideoBench; LVBench; HourVideo; TempCompass; CinePile; Video-MMMU", "定位评价数据集"],
  ["2026 扩展关键词", "event-anchored frame selection; multimodal keyframe selection; curvature-regulated sampling; uncertainty-guided frame selection", "定位最新趋势"],
  ["建议继续关注", "CVPR/ICCV/ECCV/NeurIPS/ICLR/ACL/EMNLP proceedings + arXiv cs.CV/cs.AI/cs.CL", "补充正式会议版本与代码发布状态"]
];
search.getRange("A4:C4").values = [["检索组", "关键词", "目的"]];
search.getRangeByIndexes(4, 0, searchRows.length, 3).values = searchRows;
styleHeader(search.getRange("A4:C4"), colors.navy);
styleBody(search.getRangeByIndexes(4, 0, searchRows.length, 3));
search.tables.add(`A4:C${searchRows.length + 4}`, true, "SearchLog");
[180, 610, 410].forEach((w, i) => {
  search.getRangeByIndexes(0, i, searchRows.length + 5, 1).format.columnWidthPx = w;
});

// Light conditional colors for relevance in the timeline.
for (let i = 0; i < rows.length; i += 1) {
  const r = i + 5;
  const rel = rows[i][10];
  const fill = rel === "High" ? "#E8F5E9" : rel === "Medium" ? "#FFF8E1" : "#F4F6F8";
  timeline.getRange(`K${r}:K${r}`).format = { fill, font: { bold: true, color: rel === "High" ? colors.green : rel === "Medium" ? colors.amber : colors.text }, horizontalAlignment: "center" };
}

// Compact summary cards on README.
const counts = {
  total: papers.length,
  high: papers.filter(p => p.relevance === "High").length,
  explicit: papers.filter(p => p.category === "Explicit frame/keyframe selection").length,
  benchmark: papers.filter(p => p.category === "Benchmark and evaluation").length
};
readme.getRange("A13:D14").values = [
  ["总论文数", "高相关", "显式帧/关键帧选择", "Benchmark/数据集"],
  [counts.total, counts.high, counts.explicit, counts.benchmark]
];
styleHeader(readme.getRange("A13:D13"), colors.blue);
readme.getRange("A14:D14").format = { fill: colors.lightBlue, font: { bold: true, size: 14, color: colors.navy }, horizontalAlignment: "center" };
readme.getRange("A13:D14").format.borders = { preset: "all", style: "thin", color: colors.border };

// Export visual previews for QA.
for (const sheetName of ["README", "文献时间线", "强相关论文", "主题矩阵", "研究设计启发", "检索记录"]) {
  const preview = await workbook.render({
    sheetName,
    autoCrop: "all",
    scale: 1,
    format: "png"
  });
  await fs.writeFile(`${outputDir}/${sheetName}.png`, new Uint8Array(await preview.arrayBuffer()));
}

const overview = await workbook.inspect({
  kind: "sheet,table",
  maxChars: 6000,
  tableMaxRows: 4,
  tableMaxCols: 8,
  tableMaxCellChars: 80
});
console.log(overview.ndjson);

const errors = await workbook.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
  options: { useRegex: true, maxResults: 300 },
  summary: "formula/error scan"
});
console.log(errors.ndjson);

const xlsx = await SpreadsheetFile.exportXlsx(workbook);
const outPath = `${outputDir}/video_keyframe_selection_survey_2024_2026.xlsx`;
await xlsx.save(outPath);
console.log(`SAVED ${outPath}`);
