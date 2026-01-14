#include <stdio.h>
#include <stdlib.h>
#include <stdbool.h>
#include <string.h>
#include <ctype.h>
#include <locale.h>
#include "xlsxwriter.h"
#if defined(_WIN32)
#include <windows.h>
#include "shellapi.h"
#endif
#include <time.h>

#define STR_LENGTH 2000
#define MAX_RECORD_AMOUNT 3000
#define MAX_FIELD_AMOUNT 1000
#define DEFAULT_FONT_SIZE 11

typedef enum
{
    NOFIELD = -2,
    ALLFIELDS = -1
} field_num_status;
typedef enum
{
    NO,
    TOP,
    VCENTER,
    BOTTOM
} vertical_alignment;
typedef enum
{
    NONE,
    FIELDS,
    FIELDGROUPS,
    OPTIONS,
    RECORD
} str_fmode;
typedef struct
{
    bool title_wrap_text;
    bool title_center_vertical;
    int title_font_size;
    bool field_wrap_text;
    bool field_center_vertical;
    int field_font_size;
    float field_width;
} field_options;
typedef struct
{
    vertical_alignment record_v_align;
    bool record_bold;
} record_options;
char* filename;
char new_filename[STR_LENGTH];
char end_command[STR_LENGTH];
str_fmode fmode;
char headers[MAX_FIELD_AMOUNT][STR_LENGTH];
int header_rows[MAX_FIELD_AMOUNT];
int header_cols[MAX_FIELD_AMOUNT];
int headers_count;
char footers[MAX_FIELD_AMOUNT][STR_LENGTH];
int footer_rows[MAX_FIELD_AMOUNT];
int footer_cols[MAX_FIELD_AMOUNT];
int footers_count;
int max_header_row;
char fields[MAX_FIELD_AMOUNT][3][STR_LENGTH];
field_options fields_options[MAX_FIELD_AMOUNT];
record_options records_options[MAX_RECORD_AMOUNT];
char fields_str_options[MAX_FIELD_AMOUNT][STR_LENGTH];
float title_row_height1, title_row_height2;
char group_names[MAX_FIELD_AMOUNT][STR_LENGTH];
int group_ranges[MAX_FIELD_AMOUNT][2];
int group_count;
int field_count;
int record_count, record_num;
char worksheet_name[STR_LENGTH];
char title[STR_LENGTH];
char title1[STR_LENGTH];
int title_shift;
bool col_num_shift;
char*** data;
int data_r, data_c;
lxw_workbook* workbook;
lxw_worksheet* worksheet;
lxw_error report_status;

char* ltrim(char* s)
{
    while (isspace(*s)) s++;
    return s;
}

char* rtrim(char* s)
{
    char* back = s + strlen(s);
    while (isspace(*--back));
    *(back + 1) = '\0';
    return s;
}
char* trim(char* s)
{
    return rtrim(ltrim(s));
}
int replace_substr(char* string, char* substring, char* replacestr)
{
    char sBuf[STR_LENGTH];
    int sLen;
    int sPos;
    char* s = strstr(string, substring);
    while (s)
    {
        sLen = strlen(string);
        sPos = sLen - strlen(s);
        strcpy(sBuf, s + strlen(substring));
        string[sPos] = '\0';
        strcat(string, replacestr);
        strcat(string, sBuf);
        s = strstr(string, substring);
    }
    return 0;
}
int replace_rus_symb(char* string)
{
    replace_substr(string, "Красный", "Red");
    replace_substr(string, "Зеленый", "Green");
    replace_substr(string, "Зелёный", "Green");
    replace_substr(string, "Синий", "Blue");
    replace_substr(string, "Желтый", "Yellow");
    replace_substr(string, "Жёлтый", "Yellow");
    replace_substr(string, "Белый", "White");
    replace_substr(string, ",", ".");
    return 0;
}
int reset_vars()
{
    memset(&worksheet_name[0], 0, sizeof(worksheet_name));
    record_num = 0;
    fmode = NONE;
    field_count = 0;
    title_row_height1 = 0;
    title_row_height2 = 0;
    max_header_row = 0;
    headers_count = 0;
    footers_count = 0;
    title_shift = 0;
    col_num_shift = false;
    return 0;
}
int get_record_count(FILE* file)
{
    char tmpstr[STR_LENGTH];
    bool rcrd_open;
    int rcrd_cnt;
    rcrd_open = false;
    rcrd_cnt = 0;
    rewind(file);
    while ((fgets(&tmpstr[0], STR_LENGTH, file)) != NULL)
    {
        strcpy(&tmpstr[0], trim(&tmpstr[0]));
        if (strcmp(&tmpstr[0], "RECORD") == 0)
        {
            rcrd_open = true;
        }
        if (strcmp(&tmpstr[0], "ENDOFRECORD") == 0 && rcrd_open == true)
        {
            rcrd_open = false;
            rcrd_cnt++;
        }
        memset(&tmpstr[0], 0, sizeof(tmpstr));
    }
    return rcrd_cnt;
}
int read_field(char* str)
{
    char substr[STR_LENGTH];
    if (strcmp(str, "ENDFIELDS") != 0)
    {
        memset(&substr[0], 0, sizeof(substr));
        strncpy(&substr[0], &str[0], 15);
        strcpy(&substr[0], trim(&substr[0]));
        strcpy(fields[field_count][0], &substr[0]);
        memset(&substr[0], 0, sizeof(substr));
        strncpy(&substr[0], &str[15], 1);
        strcpy(fields[field_count][1], &substr[0]);
        memset(&substr[0], 0, sizeof(substr));
        strcpy(&substr[0], &str[17]);
        strcpy(&substr[0], trim(&substr[0]));
        strcpy(fields[field_count][2], &substr[0]);
        fields_options[field_count].title_wrap_text = false;
        fields_options[field_count].title_center_vertical = false;
        fields_options[field_count].title_font_size = 0;
        fields_options[field_count].field_wrap_text = false;
        fields_options[field_count].field_center_vertical = false;
        fields_options[field_count].field_font_size = 0;
        fields_options[field_count].field_width = 0;
        field_count++;
    }
    else
    {
        fmode = NONE;
    }
    return 0;
}
int read_field_group(char* str)
{
    char substr[STR_LENGTH];
    if (strcmp(str, "ENDFIELDGROUPS") != 0)
    {
        memset(&substr[0], 0, sizeof(substr));
        strncpy(&substr[0], &str[15], 3);
        group_ranges[group_count][0] = atoi(substr);
        memset(&substr[0], 0, sizeof(substr));
        strncpy(&substr[0], &str[19], 3);
        group_ranges[group_count][1] = atoi(substr);
        memset(&substr[0], 0, sizeof(substr));
        strcpy(&substr[0], &str[30]);
        strcpy(&substr[0], trim(&substr[0]));
        strcpy(group_names[group_count], &substr[0]);
        group_count++;
    }
    else
    {
        fmode = NONE;
    }
    return 0;
}
int find_field_no(char* fname)
{
    int fnum = NOFIELD;
    if (strcmp(fname, "ALLFIELDS") == 0)
    {
        fnum = ALLFIELDS;
        return fnum;
    }
    for (int i = 0; i < field_count; i++)
    {
        if (strcmp(fields[i][0], fname) == 0)
        {
            fnum = i;
            break;
        }
    }
    return fnum;
}
int read_option(char* str)
{
    int fnum = 0;
    char substr[STR_LENGTH];
    if (strcmp(str, "ENDOPTIONS") != 0)
    {
        if (strstr(str, "FIELD ") != NULL || strstr(str, "TITLE ") != NULL)
        {
            memset(&substr[0], 0, sizeof(substr));
            strncpy(&substr[0], &str[15], 15);
            strcpy(&substr[0], trim(&substr[0]));
            fnum = find_field_no(&substr[0]);
            if (fnum != NOFIELD)
            {
                if (strstr(str, "TITLEWRAPTEXT") != NULL)
                {
                    if (fnum == ALLFIELDS)
                    {
                        for (int i = 0; i < field_count; i++)
                        {
                            fields_options[i].title_wrap_text = (strstr(str, "ON") != NULL);
                        }
                    }
                    else if (fnum >= 0)
                    {
                        fields_options[fnum].title_wrap_text = (strstr(str, "ON") != NULL);
                    }
                }
                if (strstr(str, "TITLECENTERVER") != NULL)
                {
                    if (fnum == ALLFIELDS)
                    {
                        for (int i = 0; i < field_count; i++)
                        {
                            fields_options[i].title_center_vertical = (strstr(str, "ON") != NULL);
                        }
                    }
                    else if (fnum >= 0)
                    {
                        fields_options[fnum].title_center_vertical = (strstr(str, "ON") != NULL);
                    }
                }
                if (strstr(str, "TITLEFONTSIZE") != NULL)
                {
                    memset(&substr[0], 0, sizeof(substr));
                    strncpy(&substr[0], &str[45], 3);
                    strcpy(&substr[0], trim(&substr[0]));
                    if (fnum == ALLFIELDS)
                    {
                        for (int i = 0; i < field_count; i++)
                        {
                            fields_options[i].title_font_size = atoi(substr);
                        }
                    }
                    else if (fnum >= 0)
                    {
                        fields_options[fnum].title_font_size = atoi(substr);
                    }
                }
                if (strstr(str, "FIELDWRAPTEXT") != NULL)
                {
                    if (fnum == ALLFIELDS)
                    {
                        for (int i = 0; i < field_count; i++)
                        {
                            fields_options[i].field_wrap_text = (strstr(str, "ON") != NULL);
                        }
                    }
                    else if (fnum >= 0)
                    {
                        fields_options[fnum].field_wrap_text = (strstr(str, "ON") != NULL);
                    }
                }
                if (strstr(str, "FIELDCENTERVER") != NULL)
                {
                    if (fnum == ALLFIELDS)
                    {
                        for (int i = 0; i < field_count; i++)
                        {
                            fields_options[i].field_center_vertical = (strstr(str, "ON") != NULL);
                        }
                    }
                    else if (fnum >= 0)
                    {
                        fields_options[fnum].field_center_vertical = (strstr(str, "ON") != NULL);
                    }
                }
                if (strstr(str, "FIELDFONTSIZE") != NULL)
                {
                    memset(&substr[0], 0, sizeof(substr));
                    strncpy(&substr[0], &str[45], 3);
                    strcpy(&substr[0], trim(&substr[0]));
                    if (fnum == ALLFIELDS)
                    {
                        for (int i = 0; i < field_count; i++)
                        {
                            fields_options[i].field_font_size = atoi(substr);
                        }
                    }
                    else if (fnum >= 0)
                    {
                        fields_options[fnum].field_font_size = atoi(substr);
                    }
                }
                if (strstr(str, "FIELDWIDTH") != NULL)
                {
                    memset(&substr[0], 0, sizeof(substr));
                    strncpy(&substr[0], &str[45], 3);
                    strcpy(&substr[0], trim(&substr[0]));
                    if (fnum == ALLFIELDS)
                    {
                        for (int i = 0; i < field_count; i++)
                        {
                            fields_options[i].field_width = atoi(substr);
                        }
                    }
                    else if (fnum >= 0)
                    {
                        fields_options[fnum].field_width = atoi(substr);
                    }
                }
                if (strstr(str, "FORMATWITHSP") != NULL)
                {
                    memset(&substr[0], 0, sizeof(substr));
                    strncpy(&substr[0], &str[45], 50);
                    strcpy(&substr[0], trim(&substr[0]));
                    replace_rus_symb(&substr[0]);
                    if (fnum == ALLFIELDS)
                    {
                        for (int i = 0; i < field_count; i++)
                        {
                            strcpy(fields_str_options[i], strcat(&substr[0], " "));
                        }
                    }
                    else if (fnum >= 0)
                    {
                        strcpy(fields_str_options[fnum], strcat(&substr[0], " "));
                    }
                }
                else if (strstr(str, "FORMAT") != NULL)
                {
                    memset(&substr[0], 0, sizeof(substr));
                    strncpy(&substr[0], &str[45], 50);
                    strcpy(&substr[0], trim(&substr[0]));
                    replace_rus_symb(&substr[0]);
                    if (fnum == ALLFIELDS)
                    {
                        for (int i = 0; i < field_count; i++)
                        {
                            strcpy(fields_str_options[i], &substr[0]);
                        }
                    }
                    else if (fnum >= 0)
                    {
                        strcpy(fields_str_options[fnum], &substr[0]);
                    }
                }

            }
        }
        if (strstr(str, "TITLEROWHEIGHT") != NULL)
        {
            memset(&substr[0], 0, sizeof(substr));
            strncpy(&substr[0], &str[15], 1);
            if (strstr(&substr[0], "1") != NULL)
            {
                memset(&substr[0], 0, sizeof(substr));
                strncpy(&substr[0], &str[30], 3);
                title_row_height1 = atoi(substr);
            }
            else if (strstr(substr, "2") != NULL)
            {
                memset(&substr[0], 0, sizeof(substr));
                strncpy(&substr[0], &str[30], 3);
                title_row_height2 = atoi(substr);
            }
        }
        if (strstr(str, "FIELDAUTONUM") != NULL)
        {
            col_num_shift = (strstr(str, "ON") != NULL);
        }
    }
    else
    {
        fmode = NONE;
    }
    return 0;
}
int read_record(char* str)
{
    int fnum = 0;
    char data_value[STR_LENGTH];
    char substr[STR_LENGTH];
    if (strcmp(str, "ENDOFRECORD") != 0)
    {
        if (strstr(str, "OPTION") != NULL)
        {
            records_options[record_num].record_v_align = NO;
            if (strstr(str, "VALIGN") != NULL)
            {
                if (strstr(str, "TOP") != NULL)
                {
                    records_options[record_num].record_v_align = TOP;
                }
                else if (strstr(str, "CENTER") != NULL)
                {
                    records_options[record_num].record_v_align = VCENTER;
                }
                else if (strstr(str, "BOTTOM") != NULL)
                {
                    records_options[record_num].record_v_align = BOTTOM;
                }
            }
            if (strstr(str, "BOLD") != NULL)
            {
                records_options[record_num].record_bold = (strstr(str, "ON") != NULL);
            }
        }
        if (strstr(str, "FIELD") != NULL)
        {
            memset(&substr[0], 0, sizeof(substr));
            strncpy(&substr[0], &str[15], 15);
            strcpy(&substr[0], trim(&substr[0]));
            fnum = find_field_no(&substr[0]);
            if (fnum >= 0)
            {
                memset(&data_value[0], 0, sizeof(data_value));
                strcpy(&data_value[0], &str[30]);
                strcpy(&data_value[0], trim(&data_value[0]));
                if (strcmp(fields[fnum][1], "F") == 0)
                {
                    if (strlen(&data_value[0]) == 0)
                    {
                        strcpy(&data_value[0], "0.00");
                    }
                }
                if (strcmp(fields[fnum][1], "E") == 0)
                {
                    if (strcmp(&data_value[0], "0.00") == 0)
                    {
                        memset(&data_value[0], 0, sizeof(data_value));
                    }
                }
                if (strcmp(fields[fnum][1], "D") == 0)
                {
                    if (strlen(&data_value[0]) > 0)
                    {
                        memset(&substr[0], 0, sizeof(substr));
                        strncpy(&substr[0], &str[30], 2);
                        strcpy(&data_value[0], strcat(&substr[0], "."));
                        memset(&substr[0], 0, sizeof(substr));
                        strncpy(&substr[0], &str[33], 2);
                        strcpy(&substr[0], strcat(&substr[0], "."));
                        strcpy(&data_value[0], strcat(&data_value[0], &substr[0]));
                        memset(&substr[0], 0, sizeof(substr));
                        strncpy(&substr[0], &str[36], 4);
                        strcpy(&data_value[0], strcat(&data_value[0], &substr[0]));
                    }
                }
                strcpy(data[record_num + col_num_shift + 1][fnum], &data_value[0]);
            }
        }
    }
    else
    {
        fmode = NONE;
        record_num++;
    }
    return 0;
}
int read_string(char* str)
{
    char substr[STR_LENGTH];
    if (fmode == FIELDS)
    {
        read_field(str);
    }
    if (fmode == FIELDGROUPS)
    {
        read_field_group(str);
    }
    if (fmode == OPTIONS)
    {
        read_option(str);
    }
    if (fmode == RECORD)
    {
        read_record(str);
    }
    if (strcmp(str, "RECORD") == 0)
    {
        fmode = RECORD;
        for (int j = 0; j < data_c; j++)
        {
            memset(data[record_num + 1 + col_num_shift][j], 0, sizeof(data[record_num + 1 + col_num_shift][j]));
        }
        memset(&substr[0], 0, sizeof(substr));
    }
    if (strcmp(str, "FIELDS") == 0)
    {
        fmode = FIELDS;
    }
    if (strcmp(str, "FIELDGROUPS") == 0)
    {
        fmode = FIELDGROUPS;
    }
    if (strcmp(str, "OPTIONS") == 0)
    {
        fmode = OPTIONS;
    }
    if (strcmp(str, "DATA") == 0)
    {
        data_r = record_count + col_num_shift + 1;
        data_c = field_count;
        data = calloc(data_r, sizeof(char**));
        for (int i = 0; i < data_r; i++)
        {
            data[i] = calloc(data_c, sizeof(char*));
        }
        for (int i = 0; i < data_r; i++)
        {
            for (int j = 0; j < data_c; j++)
            {
                data[i][j] = calloc(STR_LENGTH, sizeof(char));
            }
        }
        for (int j = 0; j < data_c; j++)
        {
            strcpy(data[0][j], fields[j][2]);
            if (col_num_shift == true)
            {
                snprintf(data[1][j], sizeof(data[1][j]), "%d", j + 1);
            }
            if (strcmp(fields[j][1], "F") == 0)
            {
                for (int i = 2; i < data_r; i++)
                {
                    strcpy(data[i][j], "0.00");
                }
            }
        }
    }
    if (strstr(str, "TITLE1 ") != NULL)
    {
        memset(&title1[0], 0, sizeof(title1));
        strcpy(&title1[0], &str[15]);
        strcpy(&title1[0], trim(&title1[0]));
        title_shift++;
    }
    if (strstr(str, "TITLE ") != NULL)
    {
        memset(&title[0], 0, sizeof(title));
        strcpy(&title[0], &str[15]);
        strcpy(&title[0], trim(&title[0]));
        if (worksheet_name[0] == '\0')
        {
            memset(&worksheet_name[0], 0, sizeof(worksheet_name));
            strcpy(&worksheet_name[0], &str[15]);
            strcpy(&worksheet_name[0], trim(&worksheet_name[0]));
        }
        title_shift++;
    }
    if (strstr(str, "WORKSHEET") != NULL)
    {
        memset(&worksheet_name[0], 0, sizeof(worksheet_name));
        strcpy(&worksheet_name[0], &str[15]);
        strcpy(&worksheet_name[0], trim(&worksheet_name[0]));
    }
    if (strstr(str, "HEADER") != NULL)
    {
        memset(&substr[0], 0, sizeof(substr));
        strncpy(&substr[0], &str[15], 3);
        header_rows[headers_count] = atoi(substr);
        memset(&substr[0], 0, sizeof(substr));
        strncpy(&substr[0], &str[19], 3);
        header_cols[headers_count] = atoi(substr);
        memset(&substr[0], 0, sizeof(substr));
        strcpy(&substr[0], &str[23]);
        strcpy(&substr[0], trim(&substr[0]));
        strcpy(headers[headers_count], &substr[0]);
        if (header_rows[headers_count] > max_header_row)
        {
            max_header_row = header_rows[headers_count];
        }
        headers_count++;
    }
    if (strstr(str, "FOOTER") != NULL)
    {
        memset(&substr[0], 0, sizeof(substr));
        strncpy(&substr[0], &str[15], 3);
        footer_rows[footers_count] = atoi(substr);
        memset(&substr[0], 0, sizeof(substr));
        strncpy(&substr[0], &str[19], 3);
        footer_cols[footers_count] = atoi(substr);
        memset(&substr[0], 0, sizeof(substr));
        strcpy(&substr[0], &str[23]);
        strcpy(&substr[0], trim(&substr[0]));
        strcpy(footers[footers_count], &substr[0]);
        footers_count++;
    }
    return 0;
}
float get_col_width(int field_num, int font_size)
{
    int max_len = 0;
    for (int i = 0; i < data_r; i++)
    {
        if (strlen(data[i][field_num]) > max_len)
        {
            max_len = strlen(data[i][field_num]);
        }
    }
    return max_len * font_size * 0.1;
}
int utf8_length(unsigned char s) {
    if (s < 128) {
        return 1;
    }
    else if (s < 224) {
        return 2;
    }
    else if (s < 240) {
        return 3;
    }
    else {
        return -1;
    }
}
int get_strlen_mb(const char* ptr, int max_symbol_len)
{
    int char_size = 0;
    int mb_size = 0;
    const char* end = ptr + strlen(ptr);
    while (ptr < end) {
        unsigned char symbol = ptr[0];
        int next = utf8_length(symbol);
        if (next == -1) {
            break;
        }
        ptr += next;
        ++mb_size;
        if (mb_size <= max_symbol_len)
        {
            char_size += next;
        }
        else
        {
            break;
        }
    }
    return char_size;
}
int get_date_char(const char* format, char* out_date)
{
    time_t rawtime;
    struct tm* info;

    time(&rawtime);

    info = localtime(&rawtime);

    return strftime(out_date, 80, format, info);
}
enum lxw_error prepare_report()
{
    memset(new_filename, 0, sizeof(new_filename));
#if defined(_WIN32)
    strcpy(new_filename, getenv("TMP"));
#endif
#if defined(__linux__)
    char const* folder = getenv("TMPDIR");
    if (folder == 0)
    {
        folder = "/tmp";
    }
    strcpy(new_filename, folder);
#endif
    strcpy(new_filename, trim(new_filename));
    char* delimeter = strrchr(new_filename, '\0');
    char date_char[80];
#if defined(_WIN32)
    get_date_char("\\ToXLS_%d.%m.%y_%H.%M.%S.xlsx", date_char);
#endif
#if defined(__linux__)
    get_date_char("/ToXLS_%d.%m.%y_%H.%M.%S.xlsx", date_char);
#endif
    strcpy(delimeter, date_char);
    workbook = workbook_new(new_filename);
    if (worksheet_name[0] == '\0')
    {
        strcpy(worksheet_name, "Без заголовка");
    }
    else
    {
        int char_len = get_strlen_mb(worksheet_name, 30);
        memset(&worksheet_name[char_len], 0, sizeof(worksheet_name) - char_len);
    }
    worksheet = workbook_add_worksheet(workbook, worksheet_name);
    if (worksheet == NULL)
    {
        return workbook_validate_sheet_name(workbook, worksheet_name);
    }
    return LXW_NO_ERROR;
}
int copy_data()
{
    int v_shift = 0;
    int data_shift = 0;
    bool is_num = false;
    double parse_double = 0;
    lxw_format* format;
    if (max_header_row == 0)
    {
        v_shift = 2 + title_shift;
    }
    else
    {
        v_shift = title_shift + 1 + max_header_row;
    }
    if (title_row_height1 > 0)
    {
        worksheet_set_row(worksheet, v_shift - 1, title_row_height1, NULL);
    }
    if (title_row_height2 > 0)
    {
        worksheet_set_row(worksheet, v_shift, title_row_height2, NULL);
    }
    for (int i = 0; i < data_c; i++)
    {
        int column_width = 0;
        int font_size = DEFAULT_FONT_SIZE;
        if (fields_options[i].field_width > 0)
        {
            column_width = fields_options[i].field_width;
        }
        else
        {
            if (fields_options[i].field_font_size > 0)
            {
                font_size = fields_options[i].field_font_size;
            }
            column_width = get_col_width(i, font_size);
        }
        worksheet_set_column(worksheet, i, i, column_width, NULL);
        for (int j = 0; j < data_r; j++)
        {
            is_num = false;
            parse_double = 0;
            format = workbook_add_format(workbook);
            if (j == 0)
            {
                format_set_num_format(format, "@");
                if (fields_options[i].title_wrap_text == true)
                {
                    format_set_text_wrap(format);
                }
                if (fields_options[i].title_center_vertical == true)
                {
                    format_set_align(format, LXW_ALIGN_VERTICAL_CENTER);
                }
                if (fields_options[i].title_font_size > 0)
                {
                    format_set_font_size(format, fields_options[i].title_font_size);
                }
                format_set_border(format, LXW_BORDER_THIN);
                format_set_border_color(format, LXW_COLOR_BLACK);
            }
            else if (col_num_shift == true && j == 1)
            {
                format_set_num_format(format, "@");
                format_set_align(format, LXW_ALIGN_CENTER);
                format_set_border(format, LXW_BORDER_THIN);
                format_set_border_color(format, LXW_COLOR_BLACK);
            }
            else
            {
                if (records_options[j - 1 - col_num_shift].record_bold == true)
                {
                    format_set_bold(format);
                }
                switch (records_options[j - 1 - col_num_shift].record_v_align)
                {
                case TOP:
                    format_set_align(format, LXW_ALIGN_VERTICAL_TOP);
                    break;
                case VCENTER:
                    format_set_align(format, LXW_ALIGN_VERTICAL_CENTER);
                    break;
                case BOTTOM:
                    format_set_align(format, LXW_ALIGN_VERTICAL_BOTTOM);
                    break;
                default:
                    if (fields_options[i].field_center_vertical == true)
                    {
                        format_set_align(format, LXW_ALIGN_VERTICAL_CENTER);
                    }
                    break;
                }
                if (strcmp(fields[i][1], "E") == 0 || strcmp(fields[i][1], "F") == 0 || strcmp(fields[i][1], "G") == 0)
                {
                    format_set_num_format(format, "# ##0.00");
                }
                if (strcmp(fields[i][1], "I") == 0)
                {
                    format_set_num_format(format, "# ##0");
                }
                if (strcmp(fields[i][1], "N") == 0)
                {
                    format_set_num_format(format, "General");
                }
                if (strcmp(fields[i][1], "S") == 0)
                {
                    format_set_num_format(format, "@");
                }
                if (strlen(fields_str_options[i]) > 0)
                {
                    format_set_num_format(format, fields_str_options[i]);
                }
                if (fields_options[i].field_wrap_text == true)
                {
                    format_set_text_wrap(format);
                }
                if (fields_options[i].field_font_size > 0)
                {
                    format_set_font_size(format, fields_options[i].field_font_size);
                }
                format_set_border(format, LXW_BORDER_THIN);
                format_set_border_color(format, LXW_COLOR_GRAY);
            }
            if (sscanf(data[j][i], "%lf", &parse_double) > 0)
            {
                is_num = true;
            }
            if (is_num == false || strcmp(fields[i][1], "S") == 0 || strcmp(fields[i][1], "D") == 0 || strcmp(fields[i][1], "T") == 0 || strcmp(fields[i][1], "N") == 0)
            {
                worksheet_write_string(worksheet, v_shift + j, i, data[j][i], format);
            }
            else
            {
                worksheet_write_number(worksheet, v_shift + j, i, parse_double, format);
            }
        }
    }
    for (int i = 0; i < group_count; i++)
    {
        format = workbook_add_format(workbook);
        format_set_border(format, LXW_BORDER_THIN);
        format_set_border_color(format, LXW_COLOR_BLACK);
        format_set_align(format, LXW_ALIGN_VERTICAL_CENTER);
        format_set_align(format, LXW_ALIGN_CENTER);
        if (strcmp(group_names[i], "NOGROUP") == 0)
        {
            for (int c = group_ranges[i][0] - 1; c < group_ranges[i][1]; c++)
            {
                worksheet_merge_range(worksheet, v_shift - 1, c, v_shift, c, fields[c][2], format);
            }
        }
        else
        {
            if (worksheet_merge_range(worksheet, v_shift - 1, group_ranges[i][0] - 1, v_shift - 1, group_ranges[i][1] - 1, group_names[i], format) != LXW_NO_ERROR)
            {
                worksheet_write_string(worksheet, v_shift - 1, group_ranges[i][0] - 1, group_names[i], format);
            }
        }
    }
    worksheet_write_string(worksheet, 0, 0, title, NULL);
    worksheet_write_string(worksheet, 1, 0, title1, NULL);
    for (int i = 0; i < headers_count; i++)
    {
        worksheet_write_string(worksheet, header_rows[i] - 1 + title_shift, header_cols[i] - 1, headers[i], NULL);
    }
    for (int i = 0; i < footers_count; i++)
    {
        worksheet_write_string(worksheet, footer_rows[i] - 1 + col_num_shift + 1 + record_count + v_shift, footer_cols[i] - 1, footers[i], NULL);
    }
    return 0;
}
enum lxw_error close_report()
{
    return workbook_close(workbook);
}
int read_file()
{
    reset_vars();
    FILE* fp = fopen(filename, "r");
    if (fp == NULL)
    {
        printf("Error occured while trying to read a file: %s \n", filename);
        return -1;
    }
    record_count = get_record_count(fp);
    char tmpstr[STR_LENGTH];
    rewind(fp);
    while ((fgets(&tmpstr[0], STR_LENGTH, fp)) != NULL)
    {
        strcpy(&tmpstr[0], trim(&tmpstr[0]));
        read_string(&tmpstr[0]);
        memset(&tmpstr[0], 0, sizeof(tmpstr));
    }
    fclose(fp);
    return 0;
}
int free_memory()
{
    for (int i = 0; i < data_r; i++)
    {
        free(data[i]);
    }
    free(data);
    return 0;
}
int main(int argc, char* argv[]) {
    setlocale(LC_NUMERIC, "en_US.UTF-8");
#if defined(_WIN32)
    HWND myWindow = GetConsoleWindow();
    ShowWindow(myWindow, SW_HIDE);
#endif
    if (argc > 1) {
        filename = argv[1];
    }
    else
    {
        return 0;
    }
    if (read_file() != 0)
    {
        return 0;
    }
    report_status = prepare_report();
    if (report_status != LXW_NO_ERROR)
    {
        free_memory();
        return 0;
    }
    copy_data();
    report_status = close_report();
    if (report_status != LXW_NO_ERROR)
    {
        free_memory();
        return 0;
    }
#if defined(__linux__)
    strcat(end_command, "xdg-open ");
#endif
    strcat(end_command, new_filename);
#if defined(_WIN32)
    ShellExecuteA(GetDesktopWindow(), "open", new_filename, NULL, NULL, SW_HIDE);
#else
    system(end_command);
#endif
    free_memory();
    return 0;
}