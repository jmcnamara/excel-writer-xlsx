###############################################################################
#
# Tests for Excel::Writer::XLSX::Chart methods.
#
# Copyright 2000-2026, John McNamara, jmcnamara@cpan.org
#
# SPDX-License-Identifier: Artistic-1.0-Perl OR GPL-1.0-or-later
#

use lib 't/lib';
use TestFunctions qw(_new_object);
use strict;
use warnings;
use Excel::Writer::XLSX::Chart;

use Test::More tests => 14;


###############################################################################
#
# Tests setup.
#
my $tmp = '';
my $chart = _new_object( \$tmp, 'Excel::Writer::XLSX::Chart' );
my $trendline;
my @warnings;

local $SIG{__WARN__} = sub { push @warnings, @_ };


###############################################################################
#
# Test the default polynomial order and moving average period.
#
$trendline = $chart->_get_trendline_properties( { type => 'polynomial' } );
is( $trendline->{order}, 2, " \tChart: trendline default polynomial order" );

$trendline = $chart->_get_trendline_properties( { type => 'moving_average' } );
is( $trendline->{period}, 2,
    " \tChart: trendline default moving average period" );


###############################################################################
#
# Test the polynomial order range.
#
for my $test ( [ 1, 0 ], [ 2, 1 ], [ 6, 1 ], [ 7, 0 ] ) {
    my ( $order, $is_ok ) = @$test;

    @warnings = ();
    $trendline = $chart->_get_trendline_properties(
        { type => 'polynomial', order => $order } );

    my $caption = " \tChart: trendline polynomial order = $order";

    if ( $is_ok ) {
        ok( $trendline && !@warnings, $caption );
    }
    else {
        ok( !$trendline && @warnings == 1, $caption );
    }
}


###############################################################################
#
# Test the moving average period range.
#
for my $test ( [ 1, 0 ], [ 2, 1 ], [ 4, 1 ], [ 255, 1 ], [ 256, 0 ] ) {
    my ( $period, $is_ok ) = @$test;

    @warnings = ();
    $trendline = $chart->_get_trendline_properties(
        { type => 'moving_average', period => $period } );

    my $caption = " \tChart: trendline moving average period = $period";

    if ( $is_ok ) {
        ok( $trendline && !@warnings, $caption );
    }
    else {
        ok( !$trendline && @warnings == 1, $caption );
    }
}


###############################################################################
#
# Test that other trendline types don't get an order or period.
#
@warnings  = ();
$trendline = $chart->_get_trendline_properties( { type => 'linear' } );
ok( $trendline && !@warnings, " \tChart: trendline linear" );
ok( !exists $trendline->{order},  " \tChart: trendline linear no order" );
ok( !exists $trendline->{period}, " \tChart: trendline linear no period" );

__END__
