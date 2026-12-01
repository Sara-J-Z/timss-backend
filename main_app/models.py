import datetime

from django.db import models


class TrainingRecord(models.Model):
    # معلومات التدريب
    date = models.DateField(default=datetime.date.today)
    time = models.TimeField(default=datetime.datetime.now)
    subject = models.CharField(max_length=100, default="Unknown")

    # بيانات الطالب والمدرسة
    student_name = models.CharField(max_length=200, default="Unknown")
    gender = models.CharField(max_length=20, default="Unknown")
    grade = models.CharField(max_length=20, default="Unknown")
    user_role = models.CharField(max_length=20, default="Unknown")

    school_operation_region = models.CharField(
        max_length=200,
        default="Unknown",
    )

    school_name = models.CharField(
        max_length=200,
        default="Unknown",
    )

    class_name = models.CharField(
        max_length=100,
        default="Unknown",
    )

    teacher_name = models.CharField(
        max_length=200,
        default="Unknown",
    )

    # مجموع النقاط من Storyline
    auto_correct_score_points = models.IntegerField(
        null=True,
        blank=True,
    )

    # ---------------------------------------------------------
    # Excel / OneDrive synchronization
    # ---------------------------------------------------------

    # False = محفوظ في PostgreSQL وينتظر المزامنة مع Excel
    # True  = تم تأكيد وجوده في Excel/OneDrive
    #
    # db_default=False مهم أيضًا لحماية فترة الانتقال أثناء
    # نشر النسخة الجديدة على Render.
    excel_synced = models.BooleanField(
        default=False,
        db_default=False,
        db_index=True,
    )

    # عدد محاولات المزامنة
    #
    # db_default=0 يسمح حتى للكود القديم بإنشاء سجل أثناء
    # فترة الانتقال بدون حدوث NOT NULL error.
    excel_sync_attempts = models.PositiveIntegerField(
        default=0,
        db_default=0,
    )

    # آخر خطأ حصل أثناء المزامنة
    #
    # db_default="" يحمي أيضًا أي INSERT لا يرسل هذا الحقل.
    excel_sync_error = models.TextField(
        blank=True,
        default="",
        db_default="",
    )

    # وقت نجاح المزامنة
    excel_synced_at = models.DateTimeField(
        null=True,
        blank=True,
    )

    # تاريخ ووقت إنشاء السجل
    created_at = models.DateTimeField(
        auto_now_add=True,
    )

    def __str__(self):
        return f"{self.student_name} - {self.subject}"


class TrainingAnswer(models.Model):
    training = models.ForeignKey(
        TrainingRecord,
        on_delete=models.CASCADE,
        related_name="answers",
    )

    question_number = models.CharField(
        max_length=10,
    )

    answer_value = models.CharField(
        max_length=500,
        blank=True,
        null=True,
    )

    def __str__(self):
        return f"{self.training.student_name} - {self.question_number}"