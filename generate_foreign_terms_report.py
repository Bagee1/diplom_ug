# -*- coding: utf-8 -*-
from __future__ import annotations

import argparse
import csv
import re
import subprocess
from collections import Counter
from datetime import date
from pathlib import Path

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt


BASE_DIR = Path(__file__).resolve().parent
TEXT_PATH = BASE_DIR / "main_3_extracted.txt"
PDF_PATH = BASE_DIR / "main 3.pdf"
DOCX_PATH = BASE_DIR / "gadaad_ugiin_sudalgaa_tailbar.docx"
CSV_PATH = BASE_DIR / "gadaad_ugiin_jagsaalt.csv"
MD_PATH = BASE_DIR / "gadaad_ugiin_sudalgaa.md"

MANDATORY = "Заавал гадаад үгээр ашиглах"
REPLACEABLE = "Орлуулж болох"


TERMS = [
    {
        "term": "Event-Driven Architecture (EDA)",
        "patterns": ["Event-Driven Architecture", "EDA", "үзэгдлээр хөтлүүлсэн архитектур"],
        "translation": "Үзэгдлээр хөтлүүлсэн архитектур",
        "usage": MANDATORY,
        "category": "Архитектур ба загварчлал",
        "note": "Сэдвийн үндсэн олон улсын нэр томьёо тул эхний хэрэглээнд англи нэр, товчлолыг монгол орчуулгатай хамт хэрэглэнэ.",
    },
    {
        "term": "Reactive programming",
        "patterns": ["Reactive programming", "Reactive", "реактив программчлал", "реактив"],
        "translation": "Хариу үйлдэлт программчлал / реактив программчлал",
        "usage": REPLACEABLE,
        "category": "Реактив программчлал ба урсгал",
        "note": "Техникийн уламжлалт хэрэглээнд 'реактив' гэж үлдээж болох ч тайлбар хэсэгт 'хариу үйлдэлт' гэж монголчилбол уншигчид ойлгомжтой.",
    },
    {
        "term": "Reactive Streams",
        "patterns": ["Reactive Streams"],
        "translation": "Реактив урсгалын стандарт",
        "usage": MANDATORY,
        "category": "Реактив программчлал ба урсгал",
        "note": "Стандартын нэр тул орчуулахдаа эх нэрийг хадгална.",
    },
    {
        "term": "Reactive Manifesto",
        "patterns": ["Reactive Manifesto"],
        "translation": "Реактив тунхаг",
        "usage": MANDATORY,
        "category": "Реактив программчлал ба урсгал",
        "note": "Баримт бичгийн нэр тул эх нэрийг хадгалах нь зүйтэй.",
    },
    {
        "term": "Project Reactor",
        "patterns": ["Project Reactor", "Reactor"],
        "translation": "Project Reactor сан",
        "usage": MANDATORY,
        "category": "Фреймворк, сан ба хэрэгсэл",
        "note": "Java/Spring орчны сангийн албан нэр.",
    },
    {
        "term": "Spring Boot",
        "patterns": ["Spring Boot"],
        "translation": "Spring Boot фреймворк",
        "usage": MANDATORY,
        "category": "Фреймворк, сан ба хэрэгсэл",
        "note": "Технологийн албан нэр тул монгол тайлбартай ч нэрийг өөрчлөхгүй.",
    },
    {
        "term": "Spring WebFlux",
        "patterns": ["Spring WebFlux", "WebFlux"],
        "translation": "Spring WebFlux реактив веб фреймворк",
        "usage": MANDATORY,
        "category": "Фреймворк, сан ба хэрэгсэл",
        "note": "Фреймворкийн нэр бөгөөд код, баримт бичигтэй шууд холбоотой.",
    },
    {
        "term": "Apache Kafka / Kafka",
        "patterns": ["Apache Kafka", "Kafka"],
        "translation": "Apache Kafka зурвас/үзэгдлийн урсгалын платформ",
        "usage": MANDATORY,
        "category": "Үзэгдэл ба зурвас дамжуулалт",
        "note": "Бүтээгдэхүүн, платформын нэр тул заавал эхээр нь үлдээнэ.",
    },
    {
        "term": "RabbitMQ",
        "patterns": ["RabbitMQ"],
        "translation": "RabbitMQ зурвас брокер",
        "usage": MANDATORY,
        "category": "Үзэгдэл ба зурвас дамжуулалт",
        "note": "Програм хангамжийн албан нэр.",
    },
    {
        "term": "REST",
        "patterns": ["REST"],
        "translation": "REST архитектурын хэв маяг",
        "usage": MANDATORY,
        "category": "API ба веб харилцаа",
        "note": "Архитектурын хэв маягийн товчилсон олон улсын нэр.",
    },
    {
        "term": "API",
        "patterns": ["API"],
        "translation": "Программ хангамжийн интерфэйс",
        "usage": MANDATORY,
        "category": "API ба веб харилцаа",
        "note": "Товчлолыг үлдээж, эхний хэрэглээнд бүтэн утгыг тайлбарлах нь тохиромжтой.",
    },
    {
        "term": "HTTP",
        "patterns": ["HTTP"],
        "translation": "HTTP протокол",
        "usage": MANDATORY,
        "category": "API ба веб харилцаа",
        "note": "Веб протоколын албан товчлол.",
    },
    {
        "term": "CORS",
        "patterns": ["CORS"],
        "translation": "Эх сурвалж хоорондын хандалтын тохиргоо",
        "usage": MANDATORY,
        "category": "API ба веб харилцаа",
        "note": "Веб аюулгүй байдлын стандарт нэршил тул товчлолыг хадгална.",
    },
    {
        "term": "CRUD",
        "patterns": ["CRUD"],
        "translation": "Үүсгэх, унших, шинэчлэх, устгах үйлдлүүд",
        "usage": MANDATORY,
        "category": "API ба веб харилцаа",
        "note": "Програмчлалд тогтсон товчлол; тайлбартаа монгол утгыг хавсаргана.",
    },
    {
        "term": "Docker",
        "patterns": ["Docker"],
        "translation": "Docker контейнерчлэл",
        "usage": MANDATORY,
        "category": "DevOps ба дэд бүтэц",
        "note": "Платформын нэр.",
    },
    {
        "term": "Kubernetes",
        "patterns": ["Kubernetes"],
        "translation": "Kubernetes контейнер зохион байгуулагч",
        "usage": MANDATORY,
        "category": "DevOps ба дэд бүтэц",
        "note": "Платформын нэр.",
    },
    {
        "term": "PostgreSQL",
        "patterns": ["PostgreSQL", "PostgreSql"],
        "translation": "PostgreSQL өгөгдлийн сан",
        "usage": MANDATORY,
        "category": "Өгөгдөл хадгалалт",
        "note": "Өгөгдлийн сангийн системийн албан нэр.",
    },
    {
        "term": "SQL",
        "patterns": ["SQL"],
        "translation": "SQL өгөгдлийн сангийн асуулгын хэл",
        "usage": MANDATORY,
        "category": "Өгөгдөл хадгалалт",
        "note": "Стандарт хэлний товчлол тул хадгална.",
    },
    {
        "term": "NoSQL",
        "patterns": ["NoSQL"],
        "translation": "NoSQL өгөгдлийн сангийн төрөл",
        "usage": MANDATORY,
        "category": "Өгөгдөл хадгалалт",
        "note": "Технологийн ангиллын тогтсон нэр.",
    },
    {
        "term": "R2DBC",
        "patterns": ["R2DBC"],
        "translation": "Reactive Relational Database Connectivity",
        "usage": MANDATORY,
        "category": "Өгөгдөл хадгалалт",
        "note": "Java реактив өгөгдлийн сангийн холболтын стандарт нэр.",
    },
    {
        "term": "ACID",
        "patterns": ["ACID"],
        "translation": "Атом, нийцтэй, тусгаарлагдсан, баталгаатай шинжүүд",
        "usage": MANDATORY,
        "category": "Өгөгдөл хадгалалт",
        "note": "Өгөгдлийн сангийн онолын тогтсон товчлол.",
    },
    {
        "term": "Swagger / OpenAPI",
        "patterns": ["Swagger", "OpenAPI", "Swagger/OpenAPI"],
        "translation": "API баримтжуулалтын хэрэгсэл/стандарт",
        "usage": MANDATORY,
        "category": "Тест ба баримтжуулалт",
        "note": "Хэрэгсэл, стандартын албан нэр.",
    },
    {
        "term": "Postman",
        "patterns": ["Postman"],
        "translation": "Postman API шалгах хэрэгсэл",
        "usage": MANDATORY,
        "category": "Тест ба баримтжуулалт",
        "note": "Програмын нэр.",
    },
    {
        "term": "JUnit",
        "patterns": ["JUnit"],
        "translation": "JUnit тестийн фреймворк",
        "usage": MANDATORY,
        "category": "Тест ба баримтжуулалт",
        "note": "Java тестийн фреймворкийн нэр.",
    },
    {
        "term": "Mockito",
        "patterns": ["Mockito"],
        "translation": "Mockito mock тестийн сан",
        "usage": MANDATORY,
        "category": "Тест ба баримтжуулалт",
        "note": "Тестийн сангийн албан нэр.",
    },
    {
        "term": "Git / GitHub / GitLab",
        "patterns": ["Git ", "GitHub", "GitLab"],
        "translation": "хувилбар удирдлагын хэрэгсэл, платформууд",
        "usage": MANDATORY,
        "category": "DevOps ба дэд бүтэц",
        "note": "Бүтээгдэхүүн, платформын нэрүүд.",
    },
    {
        "term": "CI/CD",
        "patterns": ["CI/CD"],
        "translation": "тасралтгүй нэгтгэл ба тасралтгүй хүргэлт",
        "usage": MANDATORY,
        "category": "DevOps ба дэд бүтэц",
        "note": "DevOps-ийн тогтсон товчлол.",
    },
    {
        "term": "Next.js",
        "patterns": ["Next.js"],
        "translation": "Next.js веб фреймворк",
        "usage": MANDATORY,
        "category": "Фреймворк, сан ба хэрэгсэл",
        "note": "Фреймворкийн албан нэр.",
    },
    {
        "term": "JVM",
        "patterns": ["JVM"],
        "translation": "Java виртуал машин",
        "usage": MANDATORY,
        "category": "Фреймворк, сан ба хэрэгсэл",
        "note": "Java орчны тогтсон товчлол.",
    },
    {
        "term": "JWT / OAuth",
        "patterns": ["JWT", "OAuth"],
        "translation": "нэвтрэлт, эрхийн баталгаажуулалтын стандартууд",
        "usage": MANDATORY,
        "category": "Аюулгүй байдал ба хандалт",
        "note": "Аюулгүй байдлын стандарт, протоколын нэр.",
    },
    {
        "term": "DDD",
        "patterns": ["DDD", "Domain-Driven Design", "Domain Driven Design"],
        "translation": "Домэйнд хөтлөгдсөн дизайн",
        "usage": MANDATORY,
        "category": "Архитектур ба загварчлал",
        "note": "Архитектурын хандлагын товчлол тул эх нэрийг тайлбартай хадгална.",
    },
    {
        "term": "CQRS",
        "patterns": ["CQRS"],
        "translation": "команд ба асуулгын хариуцлагыг тусгаарлах загвар",
        "usage": MANDATORY,
        "category": "Архитектур ба загварчлал",
        "note": "Архитектурын паттерны товчлол.",
    },
    {
        "term": "Saga pattern",
        "patterns": ["Saga"],
        "translation": "Saga загвар",
        "usage": MANDATORY,
        "category": "Архитектур ба загварчлал",
        "note": "Тархмал транзакцийн загварын нэр.",
    },
    {
        "term": "Mono",
        "patterns": ["Mono"],
        "translation": "0 эсвэл 1 утгатай реактив урсгал",
        "usage": MANDATORY,
        "category": "Реактив программчлал ба урсгал",
        "note": "Project Reactor-ийн төрөл/class нэр тул орчуулахгүй.",
    },
    {
        "term": "Flux",
        "patterns": ["Flux"],
        "translation": "0-ээс олон утгатай реактив урсгал",
        "usage": MANDATORY,
        "category": "Реактив программчлал ба урсгал",
        "note": "Project Reactor-ийн төрөл/class нэр тул орчуулахгүй.",
    },
    {
        "term": "Publisher / Subscriber",
        "patterns": ["Publisher", "Subscriber"],
        "translation": "нийтлэгч / захиалагч",
        "usage": MANDATORY,
        "category": "Реактив программчлал ба урсгал",
        "note": "Reactive Streams-ийн интерфэйсийн нэр тул кодын орчинд эхээр нь хадгална.",
    },
    {
        "term": "KafkaTemplate / KafkaListener",
        "patterns": ["KafkaTemplate", "KafkaListener"],
        "translation": "KafkaTemplate, KafkaListener Spring Kafka бүрэлдэхүүнүүд",
        "usage": MANDATORY,
        "category": "Кодын нэршил ба class",
        "note": "Кодын class/annotation нэр тул орчуулахгүй.",
    },
    {
        "term": "WorkflowKafkaProducer / WorkflowKafkaConsumer",
        "patterns": ["WorkflowKafkaProducer", "WorkflowKafkaConsumer"],
        "translation": "ажлын урсгалын Kafka илгээгч/хүлээн авагч class",
        "usage": MANDATORY,
        "category": "Кодын нэршил ба class",
        "note": "Төслийн кодын class нэр тул тайлбарлаж болох ч нэрийг өөрчлөхгүй.",
    },
    {
        "term": "Event",
        "patterns": ["event", "Event", "үзэгдэл"],
        "translation": "үзэгдэл / үйл явдал",
        "usage": REPLACEABLE,
        "category": "Үзэгдэл ба зурвас дамжуулалт",
        "note": "Тайланд 'үзэгдэл' гэж тогтвортой хэрэглэх нь сэдэвтэйгээ нийцнэ.",
    },
    {
        "term": "Workflow",
        "patterns": ["Workflow", "workflow"],
        "translation": "ажлын урсгал",
        "usage": REPLACEABLE,
        "category": "Архитектур ба загварчлал",
        "note": "Монгол хэлээр шууд ойлгомжтой тул ерөнхий тайлбарт орлуулж болно; class нэрэнд үлдээнэ.",
    },
    {
        "term": "Architecture",
        "patterns": ["Architecture", "архитектур"],
        "translation": "архитектур / зохион байгуулалтын бүтэц",
        "usage": REPLACEABLE,
        "category": "Архитектур ба загварчлал",
        "note": "'Архитектур' нь мэргэжлийн тогтсон хэрэглээ боловч ерөнхий уншигчид 'зохион байгуулалтын бүтэц' гэж тайлбарлаж болно.",
    },
    {
        "term": "Pattern",
        "patterns": ["pattern", "паттерн", "загвар"],
        "translation": "загвар / хэв маяг",
        "usage": REPLACEABLE,
        "category": "Архитектур ба загварчлал",
        "note": "Тайлбар бичвэрт 'загвар' гэж орлуулахад ойлгомжтой.",
    },
    {
        "term": "Microservice",
        "patterns": ["microservice", "микросервис"],
        "translation": "бичил үйлчилгээ",
        "usage": REPLACEABLE,
        "category": "Архитектур ба загварчлал",
        "note": "Судалгааны бичвэрт 'бичил үйлчилгээ' гэж монголчлон хэрэглэж болно.",
    },
    {
        "term": "Monolith",
        "patterns": ["monolith", "монолит"],
        "translation": "нэгдмэл бүтэцтэй систем",
        "usage": REPLACEABLE,
        "category": "Архитектур ба загварчлал",
        "note": "Харьцуулалтын тайлбарт монгол тайлбар нь ойлгомжтой.",
    },
    {
        "term": "Service",
        "patterns": ["Service", "service", "сервис"],
        "translation": "үйлчилгээ / үйлчилгээний давхарга",
        "usage": REPLACEABLE,
        "category": "Архитектур ба загварчлал",
        "note": "Ерөнхий тайлбарт 'үйлчилгээ' гэж хэрэглэнэ; кодын class нэрэнд Service хэвээр үлдэнэ.",
    },
    {
        "term": "Module",
        "patterns": ["module", "модуль"],
        "translation": "модуль / бүрэлдэхүүн хэсэг",
        "usage": REPLACEABLE,
        "category": "Архитектур ба загварчлал",
        "note": "Хоёр хэлбэр хоёулаа боломжтой; албан тайлбарт 'бүрэлдэхүүн хэсэг' гэж задлаж болно.",
    },
    {
        "term": "Component",
        "patterns": ["component", "компонент"],
        "translation": "бүрэлдэхүүн хэсэг",
        "usage": REPLACEABLE,
        "category": "Архитектур ба загварчлал",
        "note": "Монгол хэлээр бүрэн орлуулах боломжтой.",
    },
    {
        "term": "Interface",
        "patterns": ["interface", "интерфэйс", "интерфейс"],
        "translation": "зааг / харилцах хэсэг",
        "usage": REPLACEABLE,
        "category": "API ба веб харилцаа",
        "note": "API-ийн бүтэн тайлбарт 'харилцах хэсэг' гэж хэрэглэж болно; кодын interface нэрийг орчуулахгүй.",
    },
    {
        "term": "Endpoint",
        "patterns": ["endpoint", "endpoint-"],
        "translation": "төгсгөлийн цэг / хандалтын цэг",
        "usage": REPLACEABLE,
        "category": "API ба веб харилцаа",
        "note": "API тайлбарт 'хандалтын цэг' гэж хэрэглэхэд илүү ойлгомжтой.",
    },
    {
        "term": "Request-response",
        "patterns": ["request-response", "request", "response"],
        "translation": "хүсэлт-хариу",
        "usage": REPLACEABLE,
        "category": "API ба веб харилцаа",
        "note": "Монгол хэлээр шууд орлуулах боломжтой.",
    },
    {
        "term": "Authentication",
        "patterns": ["authentication"],
        "translation": "нэвтрэлт баталгаажуулалт",
        "usage": REPLACEABLE,
        "category": "Аюулгүй байдал ба хандалт",
        "note": "Системийн шаардлага, API тайлбарт монголоор хэрэглэх нь тохиромжтой.",
    },
    {
        "term": "Authorization",
        "patterns": ["authorization"],
        "translation": "эрхийн баталгаажуулалт / зөвшөөрөл шалгалт",
        "usage": REPLACEABLE,
        "category": "Аюулгүй байдал ба хандалт",
        "note": "Authentication-оос ялгаж монголоор тайлбарлах нь чухал.",
    },
    {
        "term": "Non-blocking",
        "patterns": ["non-blocking", "Non-blocking"],
        "translation": "үл түгжих / хүлээлтгүй",
        "usage": REPLACEABLE,
        "category": "Реактив программчлал ба урсгал",
        "note": "Эхний хэрэглээнд non-blocking (үл түгжих) гэж бичээд цааш монгол нэршлээ тогтвортой хэрэглэж болно.",
    },
    {
        "term": "Blocking",
        "patterns": ["blocking", "Blocking"],
        "translation": "түгжих / хүлээлттэй",
        "usage": REPLACEABLE,
        "category": "Реактив программчлал ба урсгал",
        "note": "Non-blocking-той эсрэгцүүлэн монголоор тайлбарлахад тохиромжтой.",
    },
    {
        "term": "Backpressure",
        "patterns": ["backpressure", "Backpressure"],
        "translation": "урсгалын ачааллын зохицуулалт",
        "usage": REPLACEABLE,
        "category": "Реактив программчлал ба урсгал",
        "note": "Шууд 'буцах даралт' гэхээс илүү утгын хувьд 'урсгалын ачааллын зохицуулалт' гэж тайлбарлавал ойлгомжтой.",
    },
    {
        "term": "Stream",
        "patterns": ["stream", "stream-based", "урсгал"],
        "translation": "урсгал",
        "usage": REPLACEABLE,
        "category": "Реактив программчлал ба урсгал",
        "note": "Монгол нэршил хангалттай тодорхой.",
    },
    {
        "term": "Flow",
        "patterns": ["flow"],
        "translation": "урсгал / ажиллагааны явц",
        "usage": REPLACEABLE,
        "category": "Реактив программчлал ба урсгал",
        "note": "Контекстоос хамаарч 'урсгал' эсвэл 'ажиллагааны явц' гэж орлуулна.",
    },
    {
        "term": "Asynchronous",
        "patterns": ["asynchronous", "асинхрон"],
        "translation": "асинхрон / хугацаа үл хамаарах",
        "usage": REPLACEABLE,
        "category": "Реактив программчлал ба урсгал",
        "note": "Мэргэжлийн бичвэрт 'асинхрон' хэвээр хэрэглэж болох ч тайлбартаа монгол утгыг өгнө.",
    },
    {
        "term": "Synchronous",
        "patterns": ["synchronous", "синхрон"],
        "translation": "синхрон / дараалсан хүлээлттэй",
        "usage": REPLACEABLE,
        "category": "Реактив программчлал ба урсгал",
        "note": "REST-ийн уламжлалт загварыг тайлбарлахад монгол тайлбар хавсаргана.",
    },
    {
        "term": "Message",
        "patterns": ["message", "Message", "мессэж"],
        "translation": "зурвас / мэдэгдэл",
        "usage": REPLACEABLE,
        "category": "Үзэгдэл ба зурвас дамжуулалт",
        "note": "Тайланд 'зурвас' гэж тогтвортой хэрэглэвэл хэл найруулга цэвэр болно.",
    },
    {
        "term": "Message broker",
        "patterns": ["Message Broker", "broker", "брокер"],
        "translation": "зурвас дамжуулагч",
        "usage": REPLACEABLE,
        "category": "Үзэгдэл ба зурвас дамжуулалт",
        "note": "Kafka/RabbitMQ-ийн үүргийг тайлбарлахад 'дамжуулагч' гэж орлуулж болно.",
    },
    {
        "term": "Producer",
        "patterns": ["producer", "Producer", "продюсер"],
        "translation": "үүсгэгч / илгээгч",
        "usage": REPLACEABLE,
        "category": "Үзэгдэл ба зурвас дамжуулалт",
        "note": "Kafka-ийн тайлбарт 'үзэгдэл үүсгэгч' гэж бичихэд ойлгомжтой.",
    },
    {
        "term": "Consumer",
        "patterns": ["consumer", "Consumer", "консюмер"],
        "translation": "хэрэглэгч / хүлээн авагч",
        "usage": REPLACEABLE,
        "category": "Үзэгдэл ба зурвас дамжуулалт",
        "note": "Kafka-ийн тайлбарт 'зурвас хүлээн авагч' гэж орлуулж болно.",
    },
    {
        "term": "Topic",
        "patterns": ["topic", "topics", "топик"],
        "translation": "сэдэв",
        "usage": REPLACEABLE,
        "category": "Үзэгдэл ба зурвас дамжуулалт",
        "note": "Kafka config/code хэсэгт topic үлдэх боловч тайлбар хэсэгт 'сэдэв' гэж орлуулах боломжтой.",
    },
    {
        "term": "Partition",
        "patterns": ["partition", "Partition", "партишн"],
        "translation": "хуваалт",
        "usage": REPLACEABLE,
        "category": "Үзэгдэл ба зурвас дамжуулалт",
        "note": "Kafka-ийн өгөгдөл хуваах ойлголтыг монголоор илэрхийлж болно.",
    },
    {
        "term": "Offset",
        "patterns": ["offset", "Offset", "оффсет"],
        "translation": "байршлын дугаар / шилжилт",
        "usage": REPLACEABLE,
        "category": "Үзэгдэл ба зурвас дамжуулалт",
        "note": "Kafka лог дахь бичлэгийн байрлалыг заана.",
    },
    {
        "term": "Publish",
        "patterns": ["publish", "publisher"],
        "translation": "нийтлэх / илгээх",
        "usage": REPLACEABLE,
        "category": "Үзэгдэл ба зурвас дамжуулалт",
        "note": "Үзэгдэл дамжуулах үйлдлийг монголоор хэрэглэж болно.",
    },
    {
        "term": "Payload",
        "patterns": ["payload"],
        "translation": "илгээмжийн өгөгдөл / агуулга өгөгдөл",
        "usage": REPLACEABLE,
        "category": "Үзэгдэл ба зурвас дамжуулалт",
        "note": "Зурвас, API, event-ийн дотор дамжих мэдээллийг заана.",
    },
    {
        "term": "Schema",
        "patterns": ["schema", "схем"],
        "translation": "бүтэц / схем",
        "usage": REPLACEABLE,
        "category": "Өгөгдөл хадгалалт",
        "note": "Өгөгдлийн бүтэц гэж монголчлох боломжтой.",
    },
    {
        "term": "Entity",
        "patterns": ["entity", "Entity", "энтити"],
        "translation": "өгөгдлийн нэгж / объект",
        "usage": REPLACEABLE,
        "category": "Өгөгдөл хадгалалт",
        "note": "Кодын class нэрэнд Entity үлдэнэ; тайлбарт монгол хэлбэр хэрэглэж болно.",
    },
    {
        "term": "Repository",
        "patterns": ["repository", "Repository"],
        "translation": "хадгалах сангийн давхарга",
        "usage": REPLACEABLE,
        "category": "Өгөгдөл хадгалалт",
        "note": "Архитектурын тайлбарт үүргээр нь монголчлох нь ойлгомжтой.",
    },
    {
        "term": "Transaction",
        "patterns": ["transaction", "транзакц"],
        "translation": "гүйлгээ / өгөгдлийн үйлдлийн багц",
        "usage": REPLACEABLE,
        "category": "Өгөгдөл хадгалалт",
        "note": "Өгөгдлийн сангийн контекстэд 'транзакц' тогтсон боловч монгол тайлбар хавсаргана.",
    },
    {
        "term": "Consistency",
        "patterns": ["consistency"],
        "translation": "өгөгдлийн нийцтэй байдал",
        "usage": REPLACEABLE,
        "category": "Өгөгдөл хадгалалт",
        "note": "Тархмал системийн өгөгдлийн тохирлыг илэрхийлнэ.",
    },
    {
        "term": "Controller",
        "patterns": ["controller", "Controller", "контроллер"],
        "translation": "хянагч / хүсэлт хүлээн авагч давхарга",
        "usage": REPLACEABLE,
        "category": "Кодын нэршил ба class",
        "note": "Кодын class нэрэнд Controller үлдэнэ; тайлбарт үүргээр нь монголчилно.",
    },
    {
        "term": "Adapter",
        "patterns": ["adapter", "Adapter", "адаптер"],
        "translation": "холбогч / тохируулагч",
        "usage": REPLACEABLE,
        "category": "Кодын нэршил ба class",
        "note": "Архитектурын үүргээр нь монголоор тайлбарлах боломжтой.",
    },
    {
        "term": "Bean",
        "patterns": ["Bean"],
        "translation": "Spring Bean бүрэлдэхүүн",
        "usage": MANDATORY,
        "category": "Кодын нэршил ба class",
        "note": "Spring-ийн runtime бүрэлдэхүүний нэр тул эхээр нь хэрэглэнэ.",
    },
    {
        "term": "Config",
        "patterns": ["config", "Config"],
        "translation": "тохиргоо",
        "usage": REPLACEABLE,
        "category": "Кодын нэршил ба class",
        "note": "Файл/class нэрэнд үлдээж, тайлбартаа 'тохиргоо' гэж хэрэглэнэ.",
    },
    {
        "term": "Validation",
        "patterns": ["validation", "Validation"],
        "translation": "шалгалт / баталгаажуулалт",
        "usage": REPLACEABLE,
        "category": "Тест ба баримтжуулалт",
        "note": "Оролтын мэдээлэл зөв эсэхийг шалгах утгаар монголоор орлуулна.",
    },
    {
        "term": "Constraint",
        "patterns": ["constraint"],
        "translation": "хязгаарлалт",
        "usage": REPLACEABLE,
        "category": "Тест ба баримтжуулалт",
        "note": "Системийн эсвэл өгөгдлийн хязгаарлалтын утгаар хэрэглэнэ.",
    },
    {
        "term": "Test",
        "patterns": ["Test", "test", "тест"],
        "translation": "шалгалт / туршилт",
        "usage": REPLACEABLE,
        "category": "Тест ба баримтжуулалт",
        "note": "Судалгааны бичвэрт 'туршилт' эсвэл 'шалгалт' гэж солиход найруулга сайжирна.",
    },
    {
        "term": "Mock",
        "patterns": ["mock", "Mock"],
        "translation": "дуураймал объект / хиймэл орлуулга",
        "usage": REPLACEABLE,
        "category": "Тест ба баримтжуулалт",
        "note": "Тестийн үед бодит хамаарлыг орлуулах объект.",
    },
    {
        "term": "Endpoint test / API test",
        "patterns": ["API тест", "endpoint"],
        "translation": "API хандалтын цэгийн шалгалт",
        "usage": REPLACEABLE,
        "category": "Тест ба баримтжуулалт",
        "note": "Тайлангийн гарчигт монгол хэлбэрийг ашиглаж болно.",
    },
    {
        "term": "Dashboard",
        "patterns": ["dashboard"],
        "translation": "хяналтын самбар",
        "usage": REPLACEABLE,
        "category": "Ашиглалт ба ажиглалт",
        "note": "Системийн үзүүлэлт харуулах дэлгэцийг монголоор нэрлэж болно.",
    },
    {
        "term": "Monitoring",
        "patterns": ["monitoring"],
        "translation": "хяналт / ажиглалт",
        "usage": REPLACEABLE,
        "category": "Ашиглалт ба ажиглалт",
        "note": "Системийн төлөвийг ажиглах үйл явц.",
    },
    {
        "term": "Logging",
        "patterns": ["logging", "log"],
        "translation": "бүртгэл хөтлөлт",
        "usage": REPLACEABLE,
        "category": "Ашиглалт ба ажиглалт",
        "note": "Алдаа, үйлдлийн мөрийг хадгалах утгаар хэрэглэнэ.",
    },
    {
        "term": "Tracing",
        "patterns": ["tracing"],
        "translation": "мөрдөлт",
        "usage": REPLACEABLE,
        "category": "Ашиглалт ба ажиглалт",
        "note": "Хүсэлт системээр дамжих замыг хянах утгатай.",
    },
    {
        "term": "Retry",
        "patterns": ["retry", "Retry"],
        "translation": "дахин оролдлого",
        "usage": REPLACEABLE,
        "category": "Найдвартай ажиллагаа",
        "note": "Алдаа гарсны дараа үйлдлийг дахин хийх механизмыг заана.",
    },
    {
        "term": "Fallback",
        "patterns": ["fallback"],
        "translation": "нөөц хувилбар / орлуулах шийдэл",
        "usage": REPLACEABLE,
        "category": "Найдвартай ажиллагаа",
        "note": "Үндсэн ажиллагаа бүтэлгүйтэхэд ашиглах хувилбар.",
    },
    {
        "term": "Timeout",
        "patterns": ["timeout"],
        "translation": "хугацаа хэтрэлт",
        "usage": REPLACEABLE,
        "category": "Найдвартай ажиллагаа",
        "note": "Тодорхой хугацаанд хариу ирээгүйг илтгэнэ.",
    },
    {
        "term": "Failure",
        "patterns": ["failure", "Failure"],
        "translation": "алдаа / бүтэлгүйтэл",
        "usage": REPLACEABLE,
        "category": "Найдвартай ажиллагаа",
        "note": "Системийн алдаа, үйлчилгээний уналт, үйлдлийн бүтэлгүйтлийг монголоор илэрхийлнэ.",
    },
    {
        "term": "Fault tolerance",
        "patterns": ["fault tolerance", "fault-tolerance"],
        "translation": "гэмтэлд тэсвэртэй байдал",
        "usage": REPLACEABLE,
        "category": "Найдвартай ажиллагаа",
        "note": "Тархмал системийн найдвартай ажиллагааны чанар.",
    },
    {
        "term": "Resilience",
        "patterns": ["resilience", "resilient"],
        "translation": "сэргэх чадвар / тэсвэртэй байдал",
        "usage": REPLACEABLE,
        "category": "Найдвартай ажиллагаа",
        "note": "Алдаа гарсан ч ажиллагаагаа үргэлжлүүлэх шинж.",
    },
    {
        "term": "Throughput",
        "patterns": ["throughput"],
        "translation": "нэвтрүүлэх чадвар / дамжуулах хүчин чадал",
        "usage": REPLACEABLE,
        "category": "Гүйцэтгэл ба хэмжилт",
        "note": "Нэгж хугацаанд боловсруулж буй хүсэлт, зурвасын хэмжээг илэрхийлнэ.",
    },
    {
        "term": "Latency",
        "patterns": ["latency"],
        "translation": "хоцролт",
        "usage": REPLACEABLE,
        "category": "Гүйцэтгэл ба хэмжилт",
        "note": "Хүсэлтээс хариу хүртэлх хугацааны саатал.",
    },
    {
        "term": "Scalability",
        "patterns": ["scalability", "scale"],
        "translation": "өргөтгөх чадвар",
        "usage": REPLACEABLE,
        "category": "Гүйцэтгэл ба хэмжилт",
        "note": "Ачаалал өсөхөд системийг өргөтгөх боломж.",
    },
    {
        "term": "Real-time",
        "patterns": ["real-time"],
        "translation": "бодит цагийн",
        "usage": REPLACEABLE,
        "category": "Гүйцэтгэл ба хэмжилт",
        "note": "Шууд хугацаанд боловсруулалт хийх утгаар хэрэглэнэ.",
    },
    {
        "term": "Frontend",
        "patterns": ["frontend", "front-end", "фронтэнд"],
        "translation": "хэрэглэгчийн талын хэсэг",
        "usage": REPLACEABLE,
        "category": "API ба веб харилцаа",
        "note": "Ерөнхий тайлбарт монголчилж болно.",
    },
    {
        "term": "Backend",
        "patterns": ["backend", "back-end", "бакэнд"],
        "translation": "сервер талын хэсэг",
        "usage": REPLACEABLE,
        "category": "API ба веб харилцаа",
        "note": "Ерөнхий тайлбарт монголчилж болно.",
    },
    {
        "term": "Server",
        "patterns": ["server", "Server", "сервер"],
        "translation": "сервер / үйлчилгээ үзүүлэгч машин",
        "usage": REPLACEABLE,
        "category": "DevOps ба дэд бүтэц",
        "note": "'Сервер' нь тогтсон ч тайлбартаа үүргийг нь монголоор өгч болно.",
    },
    {
        "term": "Client",
        "patterns": ["client", "Client", "клиент"],
        "translation": "хэрэглэгч тал / харилцагч програм",
        "usage": REPLACEABLE,
        "category": "API ба веб харилцаа",
        "note": "Ерөнхий бичвэрт 'хэрэглэгч тал' гэж орлуулахад ойлгомжтой.",
    },
    {
        "term": "Application",
        "patterns": ["application", "Application", "аппликейшн"],
        "translation": "хэрэглээний програм",
        "usage": REPLACEABLE,
        "category": "Програм хангамжийн ерөнхий нэршил",
        "note": "Монгол хэлээр бүрэн орлуулах боломжтой.",
    },
    {
        "term": "Platform",
        "patterns": ["platform", "платформ"],
        "translation": "платформ / технологийн суурь",
        "usage": REPLACEABLE,
        "category": "Програм хангамжийн ерөнхий нэршил",
        "note": "Брэнд нэр биш бол 'технологийн суурь' гэж тайлбарлаж болно.",
    },
    {
        "term": "Framework",
        "patterns": ["framework", "фреймворк"],
        "translation": "програмчлалын хүрээ",
        "usage": REPLACEABLE,
        "category": "Фреймворк, сан ба хэрэгсэл",
        "note": "Spring Boot гэх мэт албан нэрийг үлдээж, framework гэдэг ерөнхий үгийг монголоор тайлбарлаж болно.",
    },
    {
        "term": "Library",
        "patterns": ["library", "сан"],
        "translation": "сан",
        "usage": REPLACEABLE,
        "category": "Фреймворк, сан ба хэрэгсэл",
        "note": "Монгол нэршил хангалттай тогтсон.",
    },
    {
        "term": "Online",
        "patterns": ["Online", "online"],
        "translation": "цахим / сүлжээнд холбогдсон",
        "usage": REPLACEABLE,
        "category": "Програм хангамжийн ерөнхий нэршил",
        "note": "Контекстоос хамаарч 'цахим' эсвэл 'онлайн' гэж хэрэглэж болно.",
    },
    {
        "term": "Report",
        "patterns": ["Report", "report"],
        "translation": "тайлан",
        "usage": REPLACEABLE,
        "category": "Програм хангамжийн ерөнхий нэршил",
        "note": "Системийн UI болон тайлбарт монголоор орлуулах боломжтой.",
    },
    {
        "term": "Evaluation",
        "patterns": ["Evaluation", "evaluation"],
        "translation": "үнэлгээ",
        "usage": REPLACEABLE,
        "category": "Домэйн нэршил",
        "note": "Дипломын ажлын удирдлагын системийн домэйн үг.",
    },
    {
        "term": "Committee",
        "patterns": ["Committee"],
        "translation": "комисс / хороо",
        "usage": REPLACEABLE,
        "category": "Домэйн нэршил",
        "note": "Их сургуулийн үнэлгээний орчинд 'комисс' илүү хэвшмэл.",
    },
    {
        "term": "Notification",
        "patterns": ["Notification", "notification"],
        "translation": "мэдэгдэл",
        "usage": REPLACEABLE,
        "category": "Домэйн нэршил",
        "note": "UI болон системийн үйл явдалд монгол хэлбэр тохиромжтой.",
    },
    {
        "term": "Stage",
        "patterns": ["Stage", "stage"],
        "translation": "шат / үе",
        "usage": REPLACEABLE,
        "category": "Домэйн нэршил",
        "note": "Workflow-ийн үе шатыг монголоор нэрлэж болно.",
    },
    {
        "term": "Slot",
        "patterns": ["slot"],
        "translation": "цагийн зай / хуваарийн нэгж",
        "usage": REPLACEABLE,
        "category": "Домэйн нэршил",
        "note": "Хуваарь, хамгаалалтын цагийн контекстэд монголчилно.",
    },
    {
        "term": "Grading",
        "patterns": ["Grading", "grading"],
        "translation": "дүгнэх / үнэлгээ тавих",
        "usage": REPLACEABLE,
        "category": "Домэйн нэршил",
        "note": "Сургалтын системийн үйлдлийг монголоор илэрхийлнэ.",
    },
    {
        "term": "Status",
        "patterns": ["status", "Status"],
        "translation": "төлөв",
        "usage": REPLACEABLE,
        "category": "Домэйн нэршил",
        "note": "Монгол хэлээр бүрэн орлуулах боломжтой.",
    },
    {
        "term": "Snapshot",
        "patterns": ["snapshot"],
        "translation": "агшин зураг / тухайн үеийн төлөв",
        "usage": REPLACEABLE,
        "category": "Өгөгдөл хадгалалт",
        "note": "Системийн тодорхой мөчийн төлөвийг хадгалах утгатай.",
    },
]


def normalize_for_regex(pattern: str) -> str:
    escaped = re.escape(pattern.strip())
    escaped = escaped.replace(r"\ ", r"\s+")
    return escaped


def count_patterns(text: str, patterns: list[str]) -> int:
    total = 0
    for pattern in patterns:
        if not pattern.strip():
            continue
        total += len(re.findall(normalize_for_regex(pattern), text, flags=re.IGNORECASE))
    return total


def first_page(pages: list[str], patterns: list[str]) -> int | None:
    for index, page in enumerate(pages, start=1):
        for pattern in patterns:
            if re.search(normalize_for_regex(pattern), page, flags=re.IGNORECASE):
                return index
    return None


def first_context(text: str, patterns: list[str], width: int = 90) -> str:
    for pattern in patterns:
        match = re.search(normalize_for_regex(pattern), text, flags=re.IGNORECASE)
        if match:
            start = max(match.start() - width // 2, 0)
            end = min(match.end() + width // 2, len(text))
            snippet = re.sub(r"\s+", " ", text[start:end]).strip()
            return snippet
    return ""


def set_cell_shading(cell, fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def set_font(run, size: int = 10, bold: bool = False) -> None:
    run.font.name = "Times New Roman"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    run.font.size = Pt(size)
    run.bold = bold


def add_paragraph(document: Document, text: str, style: str | None = None) -> None:
    p = document.add_paragraph(style=style)
    run = p.add_run(text)
    set_font(run, 11)


def add_heading(document: Document, text: str, level: int) -> None:
    p = document.add_heading(level=level)
    run = p.add_run(text)
    set_font(run, 14 if level == 1 else 12, True)


def add_terms_table(document: Document, rows: list[dict], title: str) -> None:
    add_heading(document, title, 2)
    table = document.add_table(rows=1, cols=7)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    headers = ["№", "Гадаад үг/нэршил", "Монгол орчуулга/санал", "Ангилал", "Техникийн ангилал", "Давтамж", "Тайлбар"]
    for cell, header in zip(table.rows[0].cells, headers):
        set_cell_shading(cell, "D9EAF7")
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(header)
        set_font(run, 9, True)

    for idx, row in enumerate(rows, start=1):
        cells = table.add_row().cells
        values = [
            str(idx),
            row["term"],
            row["translation"],
            row["usage"],
            row["category"],
            str(row["count"]),
            row["note"],
        ]
        for cell, value in zip(cells, values):
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
            p = cell.paragraphs[0]
            run = p.add_run(value)
            set_font(run, 8)


def build_rows(text: str, pages: list[str]) -> list[dict]:
    rows = []
    for item in TERMS:
        count = count_patterns(text, item["patterns"])
        if count <= 0:
            continue
        rows.append(
            {
                **item,
                "count": count,
                "page": first_page(pages, item["patterns"]),
                "context": first_context(text, item["patterns"]),
            }
        )
    return sorted(rows, key=lambda row: (row["usage"] != MANDATORY, row["category"], row["term"].casefold()))


def technical_summary(rows: list[dict]) -> list[dict]:
    counter = Counter()
    for row in rows:
        counter[(row["category"], row["usage"])] += 1
    categories = sorted({row["category"] for row in rows})
    return [
        {
            "category": category,
            MANDATORY: counter[(category, MANDATORY)],
            REPLACEABLE: counter[(category, REPLACEABLE)],
            "total": counter[(category, MANDATORY)] + counter[(category, REPLACEABLE)],
        }
        for category in categories
    ]


def write_csv(rows: list[dict]) -> None:
    with CSV_PATH.open("w", encoding="utf-8-sig", newline="") as file:
        writer = csv.DictWriter(
            file,
            fieldnames=[
                "№",
                "Гадаад үг/нэршил",
                "Монгол орчуулга/санал",
                "Хэрэглэх ангилал",
                "Техникийн ангилал",
                "PDF давтамж",
                "Анхны илэрсэн PDF хуудас",
                "Тайлбар",
                "PDF-ээс авсан ойролцоо жишээ",
            ],
        )
        writer.writeheader()
        for idx, row in enumerate(rows, start=1):
            writer.writerow(
                {
                    "№": idx,
                    "Гадаад үг/нэршил": row["term"],
                    "Монгол орчуулга/санал": row["translation"],
                    "Хэрэглэх ангилал": row["usage"],
                    "Техникийн ангилал": row["category"],
                    "PDF давтамж": row["count"],
                    "Анхны илэрсэн PDF хуудас": row["page"] or "",
                    "Тайлбар": row["note"],
                    "PDF-ээс авсан ойролцоо жишээ": row["context"],
                }
            )


def write_docx(rows: list[dict], summary: list[dict], text: str) -> None:
    document = Document()
    section = document.sections[0]
    section.orientation = WD_ORIENT.LANDSCAPE
    section.page_width, section.page_height = section.page_height, section.page_width
    section.top_margin = Inches(0.55)
    section.bottom_margin = Inches(0.55)
    section.left_margin = Inches(0.55)
    section.right_margin = Inches(0.55)

    styles = document.styles
    styles["Normal"].font.name = "Times New Roman"
    styles["Normal"]._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    styles["Normal"].font.size = Pt(11)

    title = document.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run("Гадаад үгийн түүвэр, монгол орчуулга ба техникийн ангиллын судалгаа")
    set_font(run, 16, True)

    subtitle = document.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = subtitle.add_run(f"Эх файл: {PDF_PATH.name} | Үүсгэсэн огноо: {date.today().isoformat()}")
    set_font(run, 10)

    add_heading(document, "1. Судалгааны зорилго", 1)
    add_paragraph(
        document,
        "Энэхүү түүвэр нь дипломын ажлын PDF дотор давтагдаж буй гадаад гаралтай техникийн нэр томьёог ялган авч, "
        "монгол хэлээр орлуулах боломжтой эсэхийг тогтоон, бичвэрт хэрхэн тогтвортой хэрэглэх талаар санал өгсөн болно.",
    )

    add_heading(document, "2. Ангилах аргачлал", 1)
    methodology = [
        "PDF-ээс текстийг гарган авч, нэр томьёоны давтамж болон анхны илэрсэн PDF хуудсыг тооцсон.",
        "Брэнд, бүтээгдэхүүн, стандарт, товчлол, протокол, framework/library/class нэрийг 'заавал гадаад үгээр ашиглах' ангилалд оруулсан.",
        "Ерөнхий ойлголт, үйлдэл, төлөв, чанарын үзүүлэлт, архитектурын тайлбар үгийг 'орлуулж болох' ангилалд оруулсан.",
        "Кодын class, annotation, API path зэрэгт гадаад нэрийг өөрчлөхгүй; харин тайлбар бичвэрт монгол утгыг хавсаргах зарчим баримталсан.",
    ]
    for item in methodology:
        p = document.add_paragraph(style="List Bullet")
        run = p.add_run(item)
        set_font(run, 11)

    add_heading(document, "3. Ерөнхий дүгнэлт", 1)
    mandatory_count = sum(1 for row in rows if row["usage"] == MANDATORY)
    replaceable_count = sum(1 for row in rows if row["usage"] == REPLACEABLE)
    add_paragraph(
        document,
        f"Нийт {len(rows)} нэр томьёо боловсруулав. Үүнээс {mandatory_count} нь эх нэрээрээ хадгалах шаардлагатай, "
        f"{replaceable_count} нь монгол хэлээр орлуулах буюу монгол тайлбартай хэрэглэх боломжтой байна.",
    )
    add_paragraph(
        document,
        "Тайлангийн үндсэн сэдэвтэй холбоотой EDA, REST, API, Kafka, Spring WebFlux, Docker, Kubernetes, PostgreSQL зэрэг нэршил нь "
        "олон улсын стандарт, бүтээгдэхүүн, framework-ийн нэр учраас орчуулга хийсэн ч эх хэлбэрийг хадгалах хэрэгтэй. Харин workflow, service, "
        "event, endpoint, backpressure, retry, fallback, dashboard зэрэг үгсийг тайлбар бичвэрт монгол нэршлээр тогтвортой хэрэглэх боломжтой.",
    )

    add_heading(document, "4. Техникийн ангиллын хураангуй", 1)
    table = document.add_table(rows=1, cols=4)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    headers = ["Техникийн ангилал", MANDATORY, REPLACEABLE, "Нийт"]
    for cell, header in zip(table.rows[0].cells, headers):
        set_cell_shading(cell, "D9EAF7")
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(header)
        set_font(run, 9, True)
    for item in summary:
        cells = table.add_row().cells
        for cell, value in zip(cells, [item["category"], str(item[MANDATORY]), str(item[REPLACEABLE]), str(item["total"])]):
            run = cell.paragraphs[0].add_run(value)
            set_font(run, 9)

    add_heading(document, "5. Хэрэглэх зөвлөмж", 1)
    recommendations = [
        "Эхний удаа: 'Үзэгдлээр хөтлүүлсэн архитектур (Event-Driven Architecture, EDA)' гэх мэтээр монгол нэр, англи нэр, товчлолыг хамтад нь бичих.",
        "Дараагийн хэрэглээнд: тухайн бүлгийн зорилгоос хамаарч 'EDA' эсвэл 'үзэгдлээр хөтлүүлсэн архитектур' гэж нэг хэлбэрээ тогтвортой барих.",
        "Кодын хэсэг, class нэр, framework нэр, protocol/standard товчлолыг орчуулахгүй.",
        "Ерөнхий тайлбар хэсэгт workflow=ажлын урсгал, event=үзэгдэл, service=үйлчилгээ, endpoint=хандалтын цэг, retry=дахин оролдлого гэх мэт монгол нэршлийг түлхүү хэрэглэх.",
    ]
    for item in recommendations:
        p = document.add_paragraph(style="List Bullet")
        run = p.add_run(item)
        set_font(run, 11)

    mandatory_rows = [row for row in rows if row["usage"] == MANDATORY]
    replaceable_rows = [row for row in rows if row["usage"] == REPLACEABLE]
    add_heading(document, "6. Нэр томьёоны хүснэгт", 1)
    add_terms_table(document, mandatory_rows, "6.1 Заавал гадаад үгээр ашиглах нэршил")
    document.add_page_break()
    add_terms_table(document, replaceable_rows, "6.2 Орлуулж болох нэршил")

    add_heading(document, "7. Тэмдэглэл", 1)
    add_paragraph(
        document,
        "Давтамж нь PDF-ээс гаргасан текстэд тухайн үг, хэлбэр илэрсэн тоог илэрхийлнэ. Зарим нэршил кодын хэсэг, зураг/хүснэгтийн тайлбар, "
        "гарчигт давхар тоологдсон байж болно. Иймээс энэхүү жагсаалт нь хэл найруулгын засвар хийх суурь материал бөгөөд эцсийн найруулгад "
        "тухайн өгүүлбэрийн утга, кодын нэршил эсэхийг давхар харгалзана.",
    )

    document.save(DOCX_PATH)


def write_markdown(rows: list[dict], summary: list[dict]) -> None:
    lines = [
        "# Гадаад үгийн түүвэр, монгол орчуулга ба техникийн ангиллын судалгаа",
        "",
        f"Эх файл: `{PDF_PATH.name}`",
        f"Үүсгэсэн огноо: {date.today().isoformat()}",
        "",
        "## Ангилах зарчим",
        "",
        f"- `{MANDATORY}`: брэнд, бүтээгдэхүүн, стандарт, протокол, товчлол, framework/library/class нэр.",
        f"- `{REPLACEABLE}`: ерөнхий ойлголт, үйлдэл, төлөв, чанарын үзүүлэлт, тайлбар бичвэрт монголоор илэрхийлж болох нэршил.",
        "",
        "## Техникийн ангиллын хураангуй",
        "",
        f"| Техникийн ангилал | {MANDATORY} | {REPLACEABLE} | Нийт |",
        "|---|---:|---:|---:|",
    ]
    for item in summary:
        lines.append(f"| {item['category']} | {item[MANDATORY]} | {item[REPLACEABLE]} | {item['total']} |")

    lines.extend(
        [
            "",
            "## Нэр томьёоны жагсаалт",
            "",
            "| № | Гадаад үг/нэршил | Монгол орчуулга/санал | Хэрэглэх ангилал | Техникийн ангилал | PDF давтамж | Тайлбар |",
            "|---:|---|---|---|---|---:|---|",
        ]
    )
    for idx, row in enumerate(rows, start=1):
        values = [
            str(idx),
            row["term"],
            row["translation"],
            row["usage"],
            row["category"],
            str(row["count"]),
            row["note"],
        ]
        safe_values = [value.replace("|", "\\|").replace("\n", " ") for value in values]
        lines.append("| " + " | ".join(safe_values) + " |")
    MD_PATH.write_text("\n".join(lines) + "\n", encoding="utf-8")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Extract foreign technical terms from a PDF-derived text file and create DOCX/CSV/MD reports."
    )
    parser.add_argument("--pdf", type=Path, help="PDF file to process. If provided, text is extracted with pdftotext.")
    parser.add_argument("--text", type=Path, help="Use an existing extracted text file instead of the default text path.")
    parser.add_argument("--prefix", help="Output filename prefix. Defaults to '<pdf-stem>_gadaad_ugiin' for --pdf.")
    parser.add_argument("--skip-extract", action="store_true", help="Do not run pdftotext before generating reports.")
    return parser.parse_args()


def safe_stem(value: str) -> str:
    stem = re.sub(r"[^\w.-]+", "_", value, flags=re.UNICODE).strip("_")
    return stem or "pdf"


def configure_paths(args: argparse.Namespace) -> None:
    global PDF_PATH, TEXT_PATH, DOCX_PATH, CSV_PATH, MD_PATH

    if args.pdf:
        PDF_PATH = args.pdf.expanduser().resolve()
        prefix = args.prefix or f"{safe_stem(PDF_PATH.stem)}_gadaad_ugiin"
        TEXT_PATH = args.text.expanduser().resolve() if args.text else PDF_PATH.with_name(f"{safe_stem(PDF_PATH.stem)}_extracted.txt")
        DOCX_PATH = PDF_PATH.with_name(f"{prefix}_sudalgaa_tailbar.docx")
        CSV_PATH = PDF_PATH.with_name(f"{prefix}_jagsaalt.csv")
        MD_PATH = PDF_PATH.with_name(f"{prefix}_sudalgaa.md")
        return

    if args.text:
        TEXT_PATH = args.text.expanduser().resolve()
    if args.prefix:
        DOCX_PATH = BASE_DIR / f"{args.prefix}_sudalgaa_tailbar.docx"
        CSV_PATH = BASE_DIR / f"{args.prefix}_jagsaalt.csv"
        MD_PATH = BASE_DIR / f"{args.prefix}_sudalgaa.md"


def extract_pdf_text(pdf_path: Path, text_path: Path) -> None:
    if not pdf_path.exists():
        raise FileNotFoundError(f"PDF file not found: {pdf_path}")
    subprocess.run(
        ["pdftotext", "-layout", "-enc", "UTF-8", str(pdf_path), str(text_path)],
        check=True,
    )


def main() -> None:
    args = parse_args()
    configure_paths(args)

    if args.pdf and not args.skip_extract:
        extract_pdf_text(PDF_PATH, TEXT_PATH)

    if not TEXT_PATH.exists():
        raise FileNotFoundError(f"Text file not found: {TEXT_PATH}")

    text = TEXT_PATH.read_text(encoding="utf-8", errors="replace")
    pages = text.split("\f")
    rows = build_rows(text, pages)
    summary = technical_summary(rows)

    write_csv(rows)
    write_docx(rows, summary, text)
    write_markdown(rows, summary)

    print(f"Created: {DOCX_PATH}")
    print(f"Created: {CSV_PATH}")
    print(f"Created: {MD_PATH}")
    print(f"Terms: {len(rows)}")
    print(f"Mandatory: {sum(1 for row in rows if row['usage'] == MANDATORY)}")
    print(f"Replaceable: {sum(1 for row in rows if row['usage'] == REPLACEABLE)}")


if __name__ == "__main__":
    main()
