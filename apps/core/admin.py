from django.contrib import admin
from apps.core.models import UserProfile, CourseConfig, UploadedFile, GeneratedReport


@admin.register(UserProfile)
class UserProfileAdmin(admin.ModelAdmin):
    list_display = ('user', 'role', 'department', 'target_threshold')
    search_fields = ('user__username', 'user__email', 'department')


@admin.register(CourseConfig)
class CourseConfigAdmin(admin.ModelAdmin):
    list_display = ('course_code', 'course_name', 'attainment_type', 'academic_year', 'created_by', 'created_at')
    list_filter = ('attainment_type', 'academic_year')
    search_fields = ('course_code', 'course_name', 'department')


@admin.register(UploadedFile)
class UploadedFileAdmin(admin.ModelAdmin):
    list_display = ('original_filename', 'attainment_type', 'status', 'student_count', 'created_by', 'uploaded_at')
    list_filter = ('attainment_type', 'status')
    search_fields = ('original_filename',)


@admin.register(GeneratedReport)
class GeneratedReportAdmin(admin.ModelAdmin):
    list_display = ('filename', 'attainment_type', 'created_by', 'created_at')
    list_filter = ('attainment_type',)
    search_fields = ('filename', 'course_config__course_code', 'course_config__course_name')
