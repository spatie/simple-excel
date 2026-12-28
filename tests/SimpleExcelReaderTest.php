<?php

use OpenSpout\Reader\CSV\Reader;
use Spatie\SimpleExcel\SimpleExcelReader;
use Spatie\TemporaryDirectory\TemporaryDirectory;

it('can work with an empty field', function () {
    $actualCount = SimpleExcelReader::create(getStubPath('empty.csv'))
        ->getRows()
        ->count();

    expect($actualCount)->toEqual(0);
});

it('can `getHeaders` with an empty file', function () {
    $headers = SimpleExcelReader::create(getStubPath('empty.csv'))
        ->getHeaders();

    expect($headers)->toBeNull();
});

it('can work with an file that has headers', function (string $extension) {
    $rows = SimpleExcelReader::create(getStubPath("header-and-rows.{$extension}"))
        ->getRows()
        ->toArray();

    expect($rows)->toEqual([
        [
            'email' => 'john@example.com',
            'first_name' => 'john',
            'last_name' => 'doe',
        ],
        [
            'email' => 'mary-jane@example.com',
            'first_name' => 'mary jane',
            'last_name' => 'doe',
        ],
    ]);
})->with(['csv', 'ods']);

it('can work with a file that has only headers', function () {
    $actualCount = SimpleExcelReader::create(getStubPath('only-header.csv'))
        ->getRows()
        ->count();

    expect($actualCount)->toEqual(0);
});

it('can work with a file where the header is too short', function () {
    $rows = SimpleExcelReader::create(getStubPath('header-too-short.csv'))
        ->getRows()
        ->toArray();

    expect($rows)->toEqual([
        [
            'email' => 'john@example.com',
            'first_name' => 'john',
        ],
    ]);
});

it('can work with a file where the row is too short', function () {
    $rows = SimpleExcelReader::create(getStubPath('row-too-short.csv'))
        ->getRows()
        ->toArray();

    expect([
        [
            'email' => 'john@example.com',
            'first_name' => '',
        ],
    ])->toEqual($rows);
});

it('can retrieve the headers', function () {
    $headers = SimpleExcelReader::create(getStubPath('header-and-rows.csv'))
        ->getHeaders();

    expect($headers)->toEqual([
        0 => 'email',
        1 => 'first_name',
        2 => 'last_name',
    ]);
});

it('can read headers when header is not on the first row', function () {
    $headers = SimpleExcelReader::create(getStubPath('header-not-on-first-row.xlsx'))
        ->headerOnRow(2)
        ->getHeaders();

    expect($headers)->toMatchArray([
        0 => 'firstname',
        1 => 'lastname',
    ]);
});

it('refreshes cached headers when changing the header row after previewing a file', function (string $extension) {
    $reader = SimpleExcelReader::create(getStubPath("header-not-on-first-row.{$extension}"));
    $preview = $reader->getHeaders();

    $expectedRows = [
        ['firstname' => 'Taylor', 'lastname' => 'Otwell'],
        ['firstname' => 'Adam', 'lastname' => 'Wathan'],
    ];

    for ($pass = 0; $pass < 2; $pass++) {
        $reader->headerOnRow(2);

        expect($reader->getOriginalHeaders())->toBe(['firstname', 'lastname']);

        $rows = $reader->getRows();

        expect($rows->first())->toBe($expectedRows[0]);
        expect($rows->count())->toBe(2);
        expect($rows->all())->toBe($expectedRows);
        expect($rows->all())->toBe($expectedRows);
        expect($reader->headerOnRow(2)->getRows()->all())->toBe($expectedRows);
        expect($reader->headerOnRow(0)->getHeaders())->toBe($preview);
    }
})->with(['csv', 'xlsx', 'ods']);

it('can read content when header is not on the first row', function (string $extension, bool $cacheHeaders, bool $preserveEmptyRows) {
    $reader = SimpleExcelReader::create(getStubPath("header-not-on-first-row.{$extension}"))
        ->headerOnRow($preserveEmptyRows ? 9 : 2);

    if ($preserveEmptyRows) {
        $reader->preserveEmptyRows();
    }

    if ($cacheHeaders) {
        expect($reader->getHeaders())->toEqual(['firstname', 'lastname']);
    }

    $expectedRows = [
        [
            'firstname' => 'Taylor',
            'lastname' => 'Otwell',
        ],
        [
            'firstname' => 'Adam',
            'lastname' => 'Wathan',
        ],
    ];

    $rows = $reader->getRows();

    expect($rows->toArray())->toEqual($expectedRows);
    expect($rows->toArray())->toEqual($expectedRows);
    expect($reader->getRows()->toArray())->toEqual($expectedRows);
})->with(['csv', 'xlsx'])->with([false, true])->with([false, true]);

it('can count and reread ODS rows with a header offset', function (bool $cacheHeaders) {
    $reader = SimpleExcelReader::create(getStubPath('header-not-on-first-row.ods'))
        ->headerOnRow(2);

    if ($cacheHeaders) {
        expect($reader->getHeaders())->toEqual(['firstname', 'lastname']);
    }

    $expectedRows = [
        ['firstname' => 'Taylor', 'lastname' => 'Otwell'],
        ['firstname' => 'Adam', 'lastname' => 'Wathan'],
    ];

    $rows = $reader->getRows();

    expect($rows->count())->toBe(2);
    expect($rows->toArray())->toEqual($expectedRows);
    expect($rows->toArray())->toEqual($expectedRows);
    expect($reader->getRows()->toArray())->toEqual($expectedRows);
})->with([false, true]);

it('can ignore the headers', function (string $extension) {
    $rows = SimpleExcelReader::create(getStubPath("header-and-rows.{$extension}"))
        ->noHeaderRow()
        ->getRows()
        ->toArray();

    expect($rows)->toEqual([
        [
            0 => 'email',
            1 => 'first_name',
            2 => 'last_name',
        ],
        [
            0 => 'john@example.com',
            1 => 'john',
            2 => 'doe',
        ],
        [
            0 => 'mary-jane@example.com',
            1 => 'mary jane',
            2 => 'doe',
        ],
    ]);
})->with(['csv', 'ods']);

it("doesn't return headers when headers are ignored", function () {
    $headers = SimpleExcelReader::create(getStubPath('header-and-rows.csv'))
        ->noHeaderRow()
        ->getHeaders();

    expect($headers)->toBeNull();
});

it('can use custom headers without header', function () {
    $rows = SimpleExcelReader::create(getStubPath('rows-without-header.csv'))
        ->noHeaderRow()
        ->useHeaders(['email', 'first_name', 'last_name'])
        ->getRows()
        ->toArray();

    expect($rows)->toMatchArray([
        [
            'email' => 'john@example.com',
            'first_name' => 'john',
            'last_name' => 'doe',
        ],
        [
            'email' => 'mary-jane@example.com',
            'first_name' => 'mary jane',
            'last_name' => 'doe',
        ],
    ]);
});

it('can use custom headers with header', function () {
    $rows = SimpleExcelReader::create(getStubPath('header-and-rows.csv'))
        ->useHeaders(['email_address', 'given_name', 'surname'])
        ->getRows()
        ->toArray();

    expect($rows)->toEqual([
        [
            'email_address' => 'john@example.com',
            'given_name' => 'john',
            'surname' => 'doe',
        ],
        [
            'email_address' => 'mary-jane@example.com',
            'given_name' => 'mary jane',
            'surname' => 'doe',
        ],
    ]);
});

it('can use custom headers with header on row', function () {
    $rows = SimpleExcelReader::create(getStubPath('header-not-on-first-row.xlsx'))
        ->headerOnRow(2)
        ->useHeaders(['first_name', 'last_name'])
        ->getRows()
        ->toArray();

    expect($rows)->toEqual([
        [
            'first_name' => 'Taylor',
            'last_name' => 'Otwell',
        ],
        [
            'first_name' => 'Adam',
            'last_name' => 'Wathan',
        ],
    ]);
});

it('can retrieve the custom header with headers', function () {
    $headers = SimpleExcelReader::create(getStubPath('header-and-rows.csv'))
        ->useHeaders(['email_address', 'given_name', 'surname'])
        ->getHeaders();

    expect($headers)->toEqual([
        0 => 'email_address',
        1 => 'given_name',
        2 => 'surname',
    ]);
});

it('can retrieve the custom headers without headers', function () {
    $headers = SimpleExcelReader::create(getStubPath('rows-without-header.csv'))
        ->noHeaderRow()
        ->useHeaders(['email_address', 'given_name', 'surname'])
        ->getHeaders();

    expect($headers)->toEqual([
        0 => 'email_address',
        1 => 'given_name',
        2 => 'surname',
    ]);
});

it('can retrieve the original headers with custom headers', function () {
    $reader = SimpleExcelReader::create(getStubPath('header-and-rows.csv'))
        ->useHeaders(['email_address', 'given_name', 'surname']);

    $headers = $reader->getHeaders();
    $originalHeaders = $reader->getOriginalHeaders();

    expect($headers)->toEqual([
        0 => 'email_address',
        1 => 'given_name',
        2 => 'surname',
    ]);

    expect($originalHeaders)->toEqual([
        0 => 'email',
        1 => 'first_name',
        2 => 'last_name',
    ]);
});

it('can user an alternative delimiter', function () {
    $rows = SimpleExcelReader::create(getStubPath('alternative-delimiter.csv'))
        ->useDelimiter(';')
        ->getRows()
        ->toArray();

    expect($rows)->toEqual([
        [
            'email' => 'john@example.com',
            'first_name' => 'john',
        ],
    ]);
});

test('the reader can get the path', function () {
    $path = getStubPath('alternative-delimiter.csv');

    $reader = SimpleExcelReader::create(getStubPath('alternative-delimiter.csv'));

    expect($reader->getPath())->toEqual($path);
});

it(
    'combines headers with correct values even though they are returned in the wrong order',
    function () {
        $rows = SimpleExcelReader::create(getStubPath('columns-returned-in-wrong-order.xlsx'))
            ->getRows()
            ->toArray();

        expect($rows)->toEqual([
            [
                'id' => 11223344,
                'place' => '',
                'status' => 'yes',
            ],
            [
                'id' => 11112222,
                'place' => '',
                'status' => 'no',
            ],
        ]);
    }
);

it('reapplies the offset after reading only the first matching row', function (string $extension) {
    $rows = SimpleExcelReader::create(getStubPath("header-and-rows.{$extension}"))
        ->skip(1)
        ->getRows();

    expect($rows->first()['email'])->toBe('mary-jane@example.com');
    expect($rows->pluck('email')->all())->toBe(['mary-jane@example.com']);
})->with(['csv', 'ods']);

it('closes all csv handles after rereading rows', function () {
    $path = realpath(getStubPath('header-and-rows.csv'));
    $reader = SimpleExcelReader::create($path);
    $rows = $reader->getRows();
    $openHandles = fn () => array_filter(
        get_resources('stream'),
        fn ($stream) => stream_get_meta_data($stream)['uri'] === $path,
    );

    expect($rows->first()['email'])->toBe('john@example.com');
    expect($rows->pluck('email')->all())->toBe(['john@example.com', 'mary-jane@example.com']);
    expect($openHandles())->toHaveCount(1);

    $reader->close();

    expect($openHandles())->toHaveCount(0);
});

it('cleans up file-backed shared strings when restarting an xlsx read', function () {
    $temporaryDirectory = (new TemporaryDirectory(__DIR__ . '/temp'))->create();
    $path = $temporaryDirectory->path('shared-strings.xlsx');
    copy(getStubPath('header-not-on-first-row.xlsx'), $path);

    $zip = new ZipArchive();
    $zip->open($path);
    $sharedStrings = preg_replace('/\s(?:uniqueCount|count)="[^"]*"/', '', $zip->getFromName('xl/sharedStrings.xml'));
    $zip->addFromString('xl/sharedStrings.xml', $sharedStrings);
    $zip->close();

    $existingCaches = glob(sys_get_temp_dir() . '/sharedstrings*', GLOB_ONLYDIR);
    $leftoverCaches = fn () => array_diff(glob(sys_get_temp_dir() . '/sharedstrings*', GLOB_ONLYDIR), $existingCaches);
    $reader = SimpleExcelReader::create($path)->headerOnRow(2);

    try {
        $rows = $reader->getRows();

        expect($leftoverCaches())->toHaveCount(1);

        for ($pass = 0; $pass < 3; $pass++) {
            expect($rows->first())->toBe(['firstname' => 'Taylor', 'lastname' => 'Otwell']);
            expect($rows->all())->toBe([
                ['firstname' => 'Taylor', 'lastname' => 'Otwell'],
                ['firstname' => 'Adam', 'lastname' => 'Wathan'],
            ]);
            expect($leftoverCaches())->toHaveCount(1);
        }

        $reader->close();

        expect($leftoverCaches())->toHaveCount(0);
    } finally {
        $reader->close();
        $temporaryDirectory->delete();

        foreach ($leftoverCaches() as $cache) {
            (new TemporaryDirectory($cache))->delete();
        }
    }
});

it('can use an offset', function () {
    $rows = SimpleExcelReader::create(getStubPath('header-and-rows.csv'))
        ->skip(1)
        ->getRows();

    expect($rows->count())->toBe(1);

    expect($rows->toArray())->toEqual([
        [
            'email' => 'mary-jane@example.com',
            'first_name' => 'mary jane',
            'last_name' => 'doe',
        ],
    ]);
});

it('can take a limit', function (string $extension) {
    $rows = SimpleExcelReader::create(getStubPath("header-and-rows.{$extension}"))
        ->take(1)
        ->getRows();

    expect($rows->count())->toBe(1);

    expect($rows->toArray())->toEqual([
        [
            'email' => 'john@example.com',
            'first_name' => 'john',
            'last_name' => 'doe',
        ],
    ]);
})->with(['csv', 'ods']);

it('applies the offset and the limit every time the rows are iterated', function (string $extension) {
    $rows = SimpleExcelReader::create(getStubPath("header-and-rows.{$extension}"))
        ->skip(1)
        ->take(1)
        ->getRows();

    expect($rows->count())->toBe(1)
        ->and($rows->toArray())->toEqual([
            [
                'email' => 'mary-jane@example.com',
                'first_name' => 'mary jane',
                'last_name' => 'doe',
            ],
        ]);
})->with(['csv', 'ods']);

it('can call `getRows` twice', function () {
    $reader = SimpleExcelReader::create(getStubPath('header-and-rows.csv'));
    $firstRow = $reader->getRows()->first();
    $firstRowAgain = $reader->getRows()->first();

    expect([$firstRow, $firstRowAgain])->not->toBeNull();
});

it('keeps returning the custom headers once the header row has been read', function () {
    $reader = SimpleExcelReader::create(getStubPath('header-and-rows.csv'))
        ->useHeaders(['email_address', 'given_name', 'surname']);

    expect($reader->getOriginalHeaders())->toEqual(['email', 'first_name', 'last_name']);
    expect($reader->getHeaders())->toEqual(['email_address', 'given_name', 'surname']);
    expect($reader->getHeaders())->toEqual(['email_address', 'given_name', 'surname']);

    $reader = SimpleExcelReader::create(getStubPath('header-and-rows.csv'))
        ->useHeaders(['email_address', 'given_name', 'surname']);

    $reader->getRows()->toArray();

    expect($reader->getHeaders())->toEqual(['email_address', 'given_name', 'surname']);
});

it('can call `getRows` after `getHeaders`', function (string $extension) {
    $reader = SimpleExcelReader::create(getStubPath("header-and-rows.{$extension}"));

    $headers = $reader->getHeaders();

    expect($headers)->toEqual([
        0 => 'email',
        1 => 'first_name',
        2 => 'last_name',
    ]);

    $rows = $reader->getRows()->toArray();

    expect($rows)->toEqual([
        [
            'email' => 'john@example.com',
            'first_name' => 'john',
            'last_name' => 'doe',
        ],
        [
            'email' => 'mary-jane@example.com',
            'first_name' => 'mary jane',
            'last_name' => 'doe',
        ],
    ]);
})->with(['csv', 'ods']);

it('can call `first` on the collection twice', function () {
    $reader = SimpleExcelReader::create(getStubPath('header-and-rows.csv'));
    $rowCollection = $reader->getRows();
    $firstRow = $rowCollection->first();
    $firstRowAgain = $rowCollection->first();

    expect([$firstRow, $firstRowAgain])->not->toBeNull();
});

it('allows setting the reader type manually', function () {
    $reader = SimpleExcelReader::create('php://input', 'csv');

    expect($reader->getReader())->toBeInstanceOf(Reader::class);
});

it('can trim the header row names', function () {
    $rows = SimpleExcelReader::create(getStubPath('header-with-spaces.csv'))
        ->trimHeaderRow()
        ->getRows()
        ->toArray();

    expect($rows)->toEqual([
        [
            'email' => 'john@example.com',
            'first_name' => 'john',
            'last_name' => 'doe',
        ],
        [
            'email' => 'mary-jane@example.com ',
            'first_name' => 'mary jane',
            'last_name' => 'doe',
        ],
    ]);
});

it('can retrieve trimmed header row names', function () {
    $headers = SimpleExcelReader::create(getStubPath('header-with-spaces.csv'))
        ->trimHeaderRow()
        ->getHeaders();

    expect($headers)->toMatchArray([
        0 => 'email',
        1 => 'first_name',
        2 => 'last_name',
    ]);
});

it('can trim the header row names with alternate characters', function () {
    $rows = SimpleExcelReader::create(getStubPath('header-with-spaces.csv'))
        ->trimHeaderRow('e')
        ->getRows()
        ->toArray();

    expect($rows)->toMatchArray([
        [
            'mail ' => 'john@example.com',
            ' first_name ' => 'john',
            ' last_nam' => 'doe',
        ],
        [
            'mail ' => 'mary-jane@example.com ',
            ' first_name ' => 'mary jane',
            ' last_nam' => 'doe',
        ],
    ]);
});

it('can convert headers to snake case', function () {
    $rows = SimpleExcelReader::create(getStubPath('headers-not-snake-case.csv'))
        ->headersToSnakeCase()
        ->getRows()
        ->toArray();

    expect($rows)->toMatchArray([
        [
            'email' => 'john@example.com',
            'first_name' => 'john',
            'last_name' => 'doe',
            'job_title' => 'male nutter',
        ],
        [
            'email' => 'mary-jane@example.com',
            'first_name' => 'mary jane',
            'last_name' => 'doe',
            'job_title' => 'female nutter',
        ],
    ]);
});

it('can retrieve headers converted to snake case', function () {
    $headers = SimpleExcelReader::create(getStubPath('headers-not-snake-case.csv'))
        ->headersToSnakeCase()
        ->getHeaders();

    expect($headers)->toMatchArray([
        0 => 'email',
        1 => 'first_name',
        2 => 'last_name',
        3 => 'job_title',
    ]);
});

it('can use custom header row formatter', function () {
    $rows = SimpleExcelReader::create(getStubPath('header-and-rows.csv'))
        ->formatHeadersUsing(function ($header) {
            return $header . '_suffix';
        })
        ->getRows()
        ->toArray();

    expect($rows)->toEqual([
        [
            'email_suffix' => 'john@example.com',
            'first_name_suffix' => 'john',
            'last_name_suffix' => 'doe',
        ],
        [
            'email_suffix' => 'mary-jane@example.com',
            'first_name_suffix' => 'mary jane',
            'last_name_suffix' => 'doe',
        ],
    ]);
});

it('can retrieve headers with a custom formatter', function () {
    $headers = SimpleExcelReader::create(getStubPath('header-and-rows.csv'))
        ->formatHeadersUsing(function ($header) {
            return $header . '_suffix';
        })
        ->getHeaders();

    expect($headers)->toEqual([
        0 => 'email_suffix',
        1 => 'first_name_suffix',
        2 => 'last_name_suffix',
    ]);
});

it('can trim whitespace from values', function () {
    $rows = SimpleExcelReader::create(getStubPath('values-with-spaces.csv'))
        ->trimValues()
        ->getRows()
        ->toArray();

    expect($rows)->toEqual([
        [
            'email' => 'john@example.com',
            'first_name' => 'john',
            'last_name' => 'doe',
        ],
        [
            'email' => 'mary-jane@example.com',
            'first_name' => 'mary jane',
            'last_name' => 'doe',
        ],
    ]);
});

it('can trim values with custom characters', function () {
    $rows = SimpleExcelReader::create(getStubPath('padded-values.csv'))
        ->trimValues('*')
        ->getRows()
        ->first();

    expect($rows)->toEqual([
        'email' => 'john@example.com',
        'first_name' => 'john',
    ]);
});

it('can format values using a callback', function () {
    $rows = SimpleExcelReader::create(getStubPath('header-and-rows.csv'))
        ->formatValuesUsing(fn ($value) => strtoupper($value))
        ->getRows()
        ->first();

    expect($rows)->toEqual([
        'email' => 'JOHN@EXAMPLE.COM',
        'first_name' => 'JOHN',
        'last_name' => 'DOE',
    ]);
});

it('passes the header key to the value formatter', function () {
    $rows = SimpleExcelReader::create(getStubPath('header-and-rows.csv'))
        ->formatValuesUsing(fn ($value, $key) => $key === 'email' ? strtoupper($value) : $value)
        ->getRows()
        ->first();

    expect($rows)->toEqual([
        'email' => 'JOHN@EXAMPLE.COM',
        'first_name' => 'john',
        'last_name' => 'doe',
    ]);
});

it('can trim and format values together', function () {
    $rows = SimpleExcelReader::create(getStubPath('values-with-spaces.csv'))
        ->trimValues()
        ->formatValuesUsing(fn ($value) => strtoupper($value))
        ->getRows()
        ->first();

    expect($rows)->toEqual([
        'email' => 'JOHN@EXAMPLE.COM',
        'first_name' => 'JOHN',
        'last_name' => 'DOE',
    ]);
});

it('can format values when there is no header row', function () {
    $rows = SimpleExcelReader::create(getStubPath('values-with-spaces.csv'))
        ->noHeaderRow()
        ->trimValues()
        ->getRows()
        ->toArray();

    expect($rows)->toEqual([
        ['email', 'first_name', 'last_name'],
        ['john@example.com', 'john', 'doe'],
        ['mary-jane@example.com', 'mary jane', 'doe'],
    ]);
});

it('does not trim non-string values', function () {
    $dates = SimpleExcelReader::create(getStubPath('formatted_dates.xlsx'))
        ->trimValues()
        ->getRows()
        ->pluck('created_at')
        ->toArray();

    expect($dates[0])->toBeInstanceOf(DateTimeImmutable::class);
    expect($dates[1])->toBeInstanceOf(DateTimeImmutable::class);
});

it('can retrieve rows with a different delimiter', function () {
    $rows = SimpleExcelReader::create(getStubPath('header-and-rows-other-delimiter.csv'))
        ->useDelimiter(';')
        ->getRows()
        ->toArray();

    expect($rows)->toMatchArray([
        [
            'email' => 'john@example.com',
            'first_name' => 'john',
            'last_name' => 'doe',
        ],
        [
            'email' => 'mary-jane@example.com',
            'first_name' => 'mary jane',
            'last_name' => 'doe',
        ],
    ]);
});

it('retrieves headers with a different delimiter', function () {
    $headers = SimpleExcelReader::create(getStubPath('header-and-rows-other-delimiter.csv'))
        ->useDelimiter(';')
        ->getHeaders();

    expect($headers)->toMatchArray([
        0 => 'email',
        1 => 'first_name',
        2 => 'last_name',
    ]);
});

it('can trim empty header title', function () {
    $headers = SimpleExcelReader::create(getStubPath('empty-header-title.csv'))
        ->trimHeaderRow()
        ->getHeaders();

    expect($headers)->toMatchArray([
        0 => 'email',
        1 => '',
        2 => 'last',
    ]);
});

it('can trim empty header title with custom trim characters', function () {
    $headers = SimpleExcelReader::create(getStubPath('empty-header-title.csv'))
        ->trimHeaderRow('il ')
        ->getHeaders();

    expect($headers)->toMatchArray([
        0 => 'ema',
        1 => '',
        2 => 'ast',
    ]);
});

it('can select the sheet of an excel file', function () {
    $reader = SimpleExcelReader::create(getStubPath('multiple_sheets.xlsx'));

    expect($reader->getHeaders())->toMatchArray([
        0 => 'firstname',
        1 => 'lastname',
    ]);

    expect($reader->fromSheet(2)->getHeaders())->toMatchArray([
        0 => 'contact',
        1 => 'email',
    ]);
});

it('can get multiple sheet names', function () {
    $reader = SimpleExcelReader::create(getStubPath('multiple_sheets.xlsx'));

    expect(
        $reader->getSheetNames()
    )->toEqual([
        0 => 'sheet1',
        1 => 'sheet2',
    ]);
});

it('will not open non-existing sheets', function () {
    SimpleExcelReader::create(getStubPath('multiple_sheets.xlsx'))
        ->fromSheet(3)
        ->getHeaders();
})->throws(InvalidArgumentException::class, 'Sheet Index 3 does not exist');

it('can select the sheet of an excel file by name', function () {
    $reader = SimpleExcelReader::create(getStubPath('multiple_sheets.xlsx'));

    expect(
        $reader->fromSheetName("sheet1")->getHeaders()
    )->toEqual([
        0 => 'firstname',
        1 => 'lastname',
    ]);

    expect(
        $reader->fromSheetName("sheet2")->getHeaders()
    )->toEqual([
        0 => 'contact',
        1 => 'email',
    ]);
});

it('Can check if a sheet exists by name', function () {
    $reader = SimpleExcelReader::create(getStubPath('multiple_sheets.xlsx'));

    expect($reader->hasSheet("sheet1"))->toBeTrue();
});

it('Can check if a sheet doesn\'t exists by name', function () {
    $reader = SimpleExcelReader::create(getStubPath('multiple_sheets.xlsx'));

    expect($reader->hasSheet("sheet0"))->toBeFalse();
});

it('will not open non-existing sheets by name', function () {
    SimpleExcelReader::create(getStubPath('multiple_sheets.xlsx'))
        ->fromSheetName("sheetNotExists")
        ->getHeaders();
})->throws(InvalidArgumentException::class);

it('can use a custom encoding', function () {
    $rows = SimpleExcelReader::create(getStubPath('shift-jis-encoding.csv'))
        ->useEncoding('SHIFT_JIS')
        ->getRows()
        ->toArray();

    expect($rows)->toEqual([
        ['お名前' => '太郎', 'お名前（フリガナ）' => 'タロウ'],
    ]);
});

it('can preserve date formatting', function () {
    $reader = SimpleExcelReader::create(getStubPath('formatted_dates.xlsx'));

    $defaultDates = $reader->getRows()->pluck('created_at')->Toarray();

    expect($defaultDates[0])->toBeInstanceOf(DateTimeImmutable::class);
    expect($defaultDates[1])->toBeInstanceOf(DateTimeImmutable::class);

    $formattedDates = $reader
        ->preserveDateTimeFormatting()
        ->getRows()
        ->pluck('created_at')
        ->toArray();

    expect($formattedDates[0])->toEqual('9/20/2024');
    expect($formattedDates[1])->toEqual('9/19/2024');
});

it('can preserve empty rows in an xlsx', function () {
    $reader = SimpleExcelReader::create(getStubPath('empty_rows.xlsx'));

    expect($reader->getRows()->count())->toBe(2);
    expect($reader->preserveEmptyRows()->getRows()->count())->toBe(3);
});

it('can preserve empty rows in a csv', function () {
    $reader = SimpleExcelReader::create(getStubPath('empty_rows.csv'));

    expect($reader->getRows()->count())->toBe(2);
    expect($reader->preserveEmptyRows()->getRows()->count())->toBe(3);
});

it('can count and take rows', function (string $extension) {
    $reader = SimpleExcelReader::create(getStubPath("header-and-rows.{$extension}"));

    $lazyCollection = $reader->getRows();

    expect($lazyCollection->count())->toBe(2);
    expect($lazyCollection->take(1)->all())->toEqual([
        [
            'email' => 'john@example.com',
            'first_name' => 'john',
            'last_name' => 'doe',
        ],
    ]);
})->with(['csv', 'ods']);

it('keeps csv options when setting another option', function () {
    $path = tempnam(sys_get_temp_dir(), 'simple-excel-');
    file_put_contents($path, mb_convert_encoding("'name';'note'\n'André';'a;b'\n", 'Windows-1252', 'UTF-8'));

    try {
        $rows = SimpleExcelReader::create($path, 'csv')
            ->useDelimiter(';')
            ->useEncoding('Windows-1252')
            ->useFieldEnclosure("'")
            ->getRows()
            ->all();

        expect($rows)->toBe([['name' => 'André', 'note' => 'a;b']]);
    } finally {
        unlink($path);
    }
});

it('clears cached headers when disabling the header row after previewing', function () {
    $reader = SimpleExcelReader::create(getStubPath('header-and-rows.csv'));
    $reader->getHeaders();

    $reader->noHeaderRow();

    expect($reader->getHeaders())->toBeNull();
    expect($reader->getOriginalHeaders())->toBeNull();
    expect($reader->getRows()->toArray())->toBe([
        ['email', 'first_name', 'last_name'],
        ['john@example.com', 'john', 'doe'],
        ['mary-jane@example.com', 'mary jane', 'doe'],
    ]);

    $reader->useHeaders(['email_address', 'given_name', 'surname']);

    expect($reader->getHeaders())->toBe(['email_address', 'given_name', 'surname']);
    expect($reader->getOriginalHeaders())->toBeNull();
    expect($reader->getRows()->first())->toBe([
        'email_address' => 'email',
        'given_name' => 'first_name',
        'surname' => 'last_name',
    ]);
});

it('refreshes cached headers when changing header or csv options after previewing', function () {
    $reader = SimpleExcelReader::create(getStubPath('alternative-delimiter.csv'));
    expect($reader->getHeaders())->toBe(['email;first_name']);
    expect($reader->useDelimiter(';')->getHeaders())->toBe(['email', 'first_name']);
    expect($reader->getRows()->toArray())->toBe([
        ['email' => 'john@example.com', 'first_name' => 'john'],
    ]);

    $path = tempnam(sys_get_temp_dir(), 'simple-excel-');
    file_put_contents($path, "'email','first_name'\n'john@example.com','john'\n");

    try {
        $reader = SimpleExcelReader::create($path, 'csv');
        expect($reader->getHeaders())->toBe(["'email'", "'first_name'"]);
        expect($reader->useFieldEnclosure("'")->getHeaders())->toBe(['email', 'first_name']);
        expect($reader->getRows()->toArray())->toBe([
            ['email' => 'john@example.com', 'first_name' => 'john'],
        ]);
    } finally {
        unlink($path);
    }

    $reader = SimpleExcelReader::create(getStubPath('shift-jis-encoding.csv'));
    $reader->getHeaders();
    expect($reader->useEncoding('SHIFT_JIS')->getHeaders())->toBe(['お名前', 'お名前（フリガナ）']);
    expect($reader->getRows()->toArray())->toBe([
        ['お名前' => '太郎', 'お名前（フリガナ）' => 'タロウ'],
    ]);

    $reader = SimpleExcelReader::create(getStubPath('header-with-spaces.csv'));
    $reader->getHeaders();
    expect($reader->trimHeaderRow()->getHeaders())->toBe(['email', 'first_name', 'last_name']);

    $reader = SimpleExcelReader::create(getStubPath('headers-not-snake-case.csv'));
    $reader->getHeaders();
    expect($reader->headersToSnakeCase()->getHeaders())->toBe(['email', 'first_name', 'last_name', 'job_title']);

    $reader = SimpleExcelReader::create(getStubPath('header-and-rows.csv'));
    $reader->getHeaders();
    expect($reader->formatHeadersUsing(fn (string $header) => strtoupper($header))->getHeaders())->toBe(['EMAIL', 'FIRST_NAME', 'LAST_NAME']);

    $reader = SimpleExcelReader::create(getStubPath('header-not-on-first-row.csv'))->headerOnRow(2);
    expect($reader->getHeaders())->toBe(['firstname', 'lastname']);
    expect($reader->preserveEmptyRows()->getHeaders())->toBe(['']);
});
