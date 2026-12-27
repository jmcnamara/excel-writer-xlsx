###############################################################################
#
# Tests for Excel::Writer::XLSX::Worksheet methods.
#
# Copyright 2000-2026, John McNamara, jmcnamara@cpan.org
#
# SPDX-License-Identifier: Artistic-1.0-Perl OR GPL-1.0-or-later
#

use lib 't/lib';
use TestFunctions '_new_worksheet';
use strict;
use warnings;

use Test::More tests => 16;

###############################################################################
#
# Tests setup.
#
my $expected;
my $got;
my $caption;
my $worksheet;
my $format = undef;

###############################################################################
#
# Test the _write_cell() method for numbers.
#
$caption  = " \tWorksheet: _write_cell()";
$expected = '<c r="A1"><v>1</v></c>';

$worksheet = _new_worksheet(\$got);

$worksheet->_write_cell( 0, 0, [ 'n', 1 ] );

is( $got, $expected, $caption );


###############################################################################
#
# Test the _write_cell() method for strings.
#
$caption  = " \tWorksheet: _write_cell()";
$expected = '<c r="B4" t="s"><v>0</v></c>';

$worksheet = _new_worksheet(\$got);

$worksheet->_write_cell( 3, 1, [ 's', 0 ] );

is( $got, $expected, $caption );


###############################################################################
#
# Test the _write_cell() method for formulas with an optional value.
#
$caption  = " \tWorksheet: _write_cell()";
$expected = '<c r="C2"><f>A3+A5</f><v>0</v></c>';

$worksheet = _new_worksheet(\$got);

$worksheet->_write_cell( 1, 2, [ 'f', 'A3+A5', $format, 0 ] );

is( $got, $expected, $caption );


###############################################################################
#
# Test the _write_cell() method for formulas without an optional value.
#
$caption  = " \tWorksheet: _write_cell()";
$expected = '<c r="C2"><f>A3+A5</f><v>0</v></c>';

$worksheet = _new_worksheet(\$got);

$worksheet->_write_cell( 1, 2, [ 'f', 'A3+A5'] );

is( $got, $expected, $caption );


###############################################################################
#
# Test the _write_cell() method for array formulas with an optional value.
#
$caption  = " \tWorksheet: _write_cell()";
$expected = '<c r="A1"><f t="array" ref="A1">SUM(B1:C1*B2:C2)</f><v>9500</v></c>';

$worksheet = _new_worksheet(\$got);

$worksheet->_write_cell( 0, 0, [ 'a', 'SUM(B1:C1*B2:C2)', $format, 'A1', 9500 ] );

is( $got, $expected, $caption );


###############################################################################
#
# Test the _write_cell() method for formula result types.
#
my @formula_tests = (
    [ 'TRUE',          '<c r="A1" t="b"><f>A3+A5</f><v>1</v></c>' ],
    [ 'FALSE',         '<c r="A1" t="b"><f>A3+A5</f><v>0</v></c>' ],
    [ '#N/A',          '<c r="A1" t="e"><f>A3+A5</f><v>#N/A</v></c>' ],
    [ '#GETTING_DATA', '<c r="A1" t="e"><f>A3+A5</f><v>#GETTING_DATA</v></c>' ],
    [ 'abc',           '<c r="A1" t="str"><f>A3+A5</f><v>abc</v></c>' ],
);

for my $test ( @formula_tests ) {
    my ( $value, $expected ) = @$test;

    $caption   = " \tWorksheet: _write_cell() formula result = '$value'";
    $worksheet = _new_worksheet( \$got );

    $worksheet->_write_cell( 0, 0, [ 'f', 'A3+A5', $format, $value ] );

    is( $got, $expected, $caption );
}


###############################################################################
#
# Test the _write_cell() method for array formula result types.
#
my @array_formula_tests = (
    [ 0,      '<c r="A1"><f t="array" ref="A1">A3+A5</f><v>0</v></c>' ],
    [ 'TRUE', '<c r="A1" t="b"><f t="array" ref="A1">A3+A5</f><v>1</v></c>' ],
    [ '#N/A', '<c r="A1" t="e"><f t="array" ref="A1">A3+A5</f><v>#N/A</v></c>' ],
    [ 'abc',  '<c r="A1" t="str"><f t="array" ref="A1">A3+A5</f><v>abc</v></c>' ],
    [ 'a<b',  '<c r="A1" t="str"><f t="array" ref="A1">A3+A5</f><v>a&lt;b</v></c>' ],
);

for my $test ( @array_formula_tests ) {
    my ( $value, $expected ) = @$test;

    $caption   = " \tWorksheet: _write_cell() array formula result = '$value'";
    $worksheet = _new_worksheet( \$got );

    $worksheet->_write_cell( 0, 0, [ 'a', 'A3+A5', $format, 'A1', $value ] );

    is( $got, $expected, $caption );
}


###############################################################################
#
# Test the _write_cell() method for dynamic array formula result types.
#
$caption  = " \tWorksheet: _write_cell() dynamic array formula result";
$expected = '<c r="A1" t="str" cm="1"><f t="array" ref="A1">A3+A5</f><v>abc</v></c>';

$worksheet = _new_worksheet( \$got );

$worksheet->_write_cell( 0, 0, [ 'd', 'A3+A5', $format, 'A1', 'abc' ] );

is( $got, $expected, $caption );


__END__


