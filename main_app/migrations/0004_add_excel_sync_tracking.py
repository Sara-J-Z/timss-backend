from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        (
            "main_app",
            "0003_trainingrecord_gender_trainingrecord_grade_and_more",
        ),
    ]

    operations = [
        # ---------------------------------------------------------
        # Existing records:
        # Mark them as already synced so the future worker does NOT
        # try to re-upload the whole historical database.
        # ---------------------------------------------------------
        migrations.AddField(
            model_name="trainingrecord",
            name="excel_synced",
            field=models.BooleanField(
                db_index=True,
                default=True,
            ),
            preserve_default=False,
        ),

        # ---------------------------------------------------------
        # From this point onward, new TrainingRecord rows should
        # start as unsynced and wait for OneDrive synchronization.
        # ---------------------------------------------------------
        migrations.AlterField(
            model_name="trainingrecord",
            name="excel_synced",
            field=models.BooleanField(
                db_index=True,
                default=False,
            ),
        ),

        migrations.AddField(
            model_name="trainingrecord",
            name="excel_sync_attempts",
            field=models.PositiveIntegerField(
                default=0,
            ),
        ),

        migrations.AddField(
            model_name="trainingrecord",
            name="excel_sync_error",
            field=models.TextField(
                blank=True,
                default="",
            ),
        ),

        migrations.AddField(
            model_name="trainingrecord",
            name="excel_synced_at",
            field=models.DateTimeField(
                blank=True,
                null=True,
            ),
        ),
    ]